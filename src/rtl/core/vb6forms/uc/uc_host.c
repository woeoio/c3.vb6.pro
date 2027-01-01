// uc_host.c - vb6forms_uc 拆分片：UserControl 宿主实例状态 + 公开 API
//
// 内容 = 拆分前 vb6forms_uc.c 第 41~298 / 613~629 / 631~739 / 741~753 行，纯搬移零重排无行为改动
// 跨族共享符号见 vb6forms_uc_internal.h

#include "vb6forms_uc_internal.h"
#include <commctrl.h>   /* 账 §11.299: 设计面 ListView (SysListView32 / LVS_*) */
#include <winhttp.h>    /* b983: UserControl.AsyncRead (动态 LoadLibrary winhttp.dll) */

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// UserControl 宿主描述 (生成代码为每个 .ctl 提供)
// ============================================================

/* vb6_UserControlDesc 定义见 vb6forms.h (生成代码与 RTL 共用同一份) */

const vb6_UserControlDesc* vb6_ucDescs[VB6_UC_MAX_DESC];
int32_t vb6_ucDescCount = 0;

vb6_UCRec vb6_ucRecs[VB6_UC_MAX_INST];
int32_t vb6_ucRecCount = 0;
// Fix 112: 可选生命周期日志；每行立即关闭文件，异常退出也保留最后阶段。
void vb6_uc_trace(const char* phase, const char* type, void* me) {
    const char* path = getenv("C3_UC_TRACE");
    if (!path || !*path) return;
    FILE* f = fopen(path, "a");
    if (!f) return;
    fprintf(f, "%lu %s %s me=%p\n", (unsigned long)GetTickCount(), phase, type ? type : "?", me);
    fclose(f);
}

// 账 #257 第十八层后: 堆损坏相位探针 (C3_HEAP_PROBE=1 才动)。越界写在进程堆上、大跨度,
// 页堆/VEH/CRT 调试堆都抓不到现场 ⇒ 改用 HeapValidate 在每次宿主回调**之后**验一遍所有
// 进程堆: 第一个 CORRUPT 行就把越界定位到"哪个回调之后"。写文件 (无缓冲关句柄), 崩溃也留痕。
static int vb6_heap_probe_all_ok(void) {
    HANDLE heaps[128];
    DWORD n = GetProcessHeaps(0, NULL);
    if (n > 128) n = 128;
    DWORD got = GetProcessHeaps(n, heaps);
    for (DWORD i = 0; i < got; i++)
        if (!HeapValidate(heaps[i], 0, NULL)) return 0;
    return 1;
}
static void vb6_heap_probe(const char* where, const char* type) {
    if (!getenv("C3_HEAP_PROBE")) return;
    int ok = vb6_heap_probe_all_ok();
    FILE* f = fopen("c3_heap_probe.log", "a");
    if (f) {
        fprintf(f, "[%s] %s type=%s\n", ok ? "HEAP_OK" : "HEAP_CORRUPT", where,
                type ? type : "?");
        fclose(f);
    }
}

vb6_UCRec* vb6_ucCurrent = NULL;   // 最近一次进入的实例 (供 Refresh/PropertyChange)

// Fix 119: 待应用的实例字体。VB6 里每个控件实例有独立的 Font 对象(.frm 的
// BeginProperty Font 块), 且控件会在 InitProperties 里以 UserControl.Font 为
// 默认字体基准 (如 m_TitleFont.Size = UserControl.Font.Size + 8)。因此字体必须在
// 实例初始化**之前**就位 —— cgen 在 vb6_UC_HostCreate 之前调用
// vb6_UC_SetPendingFont(), HostCreate 把它装进 r->font, push 时既成为
// vb6_UserControl_Font 也成为 Ambient.Font。
vb6_ComIface_Font* vb6_ucPendingFont = NULL;

void vb6_UC_SetPendingFont(void* f) {
    vb6_ucPendingFont = (vb6_ComIface_Font*)f;
}

// Fix <vbeclipse> 2026-10-12 (账 #257 第十二层): 加载路径不得跑 UserControl_InitProperties。
//
// VB6 语义: InitProperties 只在"新实例被放到窗体上(无持久化数据)"时触发; 从 .frm
// **加载**已存在的控件实例时只调 ReadProperties —— 作者正是按这个前提写 ReadProperties
// 的 (每一项都带 `.ReadProperty("X", <默认值>)` 兜底)。
// 而 C3 两条路都走: HostCreate 里先跑 InitProperties(按硬编码默认值把派生状态建起来),
// 之后窗体创建代码再把 bag 交给 ReadProperties —— 此时 ReadProperties 只写**私有字段**,
// 那些"由公开 Property Let 维护的派生结构"就永远停在 InitProperties 的默认尺寸上:
//   VBFlexGrid.ctl:2482 InitProperties 末尾 `Call CreateVBFlexGrid` → InitFlexGridCells
//   按 PropRows/PropCols = 2 建 `VBFlexGridCells.Rows(0 To 1) As TCOLS` 并置
//   VBFlexGridCellsInit = True; ReadProperties 里 `PropRows = .ReadProperty("Rows", 2)`
//   = 150 只改字段, 末尾的 `Call CreateVBFlexGrid` 因 `VBFlexGridHandle <> NULL_PTR`
//   直接 Exit Sub ⇒ 数组仍是 2 行而 PropRows = 150 ⇒ SetCellText 读 Rows(2) 错误 9。
// (此前不显形是因为 cgen 还会把 .frm 的设计期属性直接发给公开 Property Let, `Rows = 150`
//  走 Property Let Rows 的 ReDim Preserve 把数组补上了; 第九层掐掉这条旁路后就露出来了。)
//
// 用法: 窗体创建方(带 bag 的顶层 UC)在 vb6_UC_HostCreate 之前置位; ucHostInit 入口
// **消费**(读后清零)该标志, 于是本实例跳过 InitProperties, 而它在里面创建的设计子控件
// (更靠后的 HostCreate) 看到的已清零 ⇒ 仍按原行为跑自己的 InitProperties (Fix 112d 依赖)。
static int vb6_uc_skipInitProps = 0;
static int vb6_uc_deferActivate = 0;   // 加载路径的 Show/Resize 推迟标记 (见 uc_host_create.inc)
void vb6_UC_SetSkipInitProps(int v) {
    vb6_uc_skipInitProps = v;
    vb6_uc_deferActivate = v;   // 同一次置位也把"推迟激活"挂上 —— 见 uc_host_create.inc
}
int  vb6_UC_SkipInitPropsConsume(void) {
    int v = vb6_uc_skipInitProps;
    vb6_uc_skipInitProps = 0;
    return v;
}

/* Fix 122 的 UC 专用 z 序修正 (先声明者在上) 已并入通用的 vb6_DeclZOrderNote:
   .frm 的普通控件与 UC 宿主混排时也按同一父窗的声明顺序处理 (b934). */

// ============================================================
// 宿主对象登记表: hwnd → VB6 名 / 类型名
// ============================================================

vb6_HostObjRec vb6_ucHo[VB6_UC_MAX_OBJ];
int32_t vb6_ucHoCount = 0;

// 合成对象: Controls 集合

// 合成对象: Font (stdole.StdFont 的最小形态)

vb6_UCFontRec* vb6_ucFonts;
extern vb6_ComIface_Font vb6_UserControl_FontObj;

// Fix 112c: 前置声明 (定义在宿主分派节, Collection 实现会用到)

// 安全解引用守卫: 控件/窗体对象以 HWND 形式传入, 而 HWND 是内核句柄而非用户指针;
// 直接按 tag 结构解引用会触发 0xC0000005. 解引用 tag 前先校验目标地址可读.
int32_t vb6_uc_ptrReadable(const void* p, size_t n) {
    if (!p) return 0;
#ifdef _WIN32
    MEMORY_BASIC_INFORMATION mbi;
    if (VirtualQuery(p, &mbi, sizeof(mbi)) == 0) return 0;
    if (mbi.State != MEM_COMMIT) return 0;
    if (mbi.Protect & (PAGE_NOACCESS | PAGE_GUARD)) return 0;
    return ((const char*)mbi.BaseAddress + mbi.RegionSize) >= ((const char*)p + n);
#else
    (void)n;
    return 1;
#endif
}

int32_t vb6_uc_isControls(const void* p) {
    return vb6_uc_ptrReadable(p, sizeof(int32_t)) &&
           ((const vb6_UCControls*)p)->tag == VB6_UC_CONTROLS_TAG;
}
int32_t vb6_uc_isFont(const void* p) {
    // Fix 112e: 先按身份识别裸字体；不可将 Name 字段当 IDispatch vtable。
    if (!p) return 0;
    if (p == &vb6_UserControl_FontObj) return 1;
    for (vb6_UCFontRec* f = vb6_ucFonts; f; f = f->next)
        if (p == f->font || p == f) return 1;
    return 0;
}

vb6_HostObjRec* vb6_ho_find(const void* hwnd) {
    for (int32_t i = 0; i < vb6_ucHoCount; i++) {
        if (vb6_ucHo[i].hwnd == hwnd) return &vb6_ucHo[i];
    }
    return NULL;
}

// b944: 身份表代际。任何会改变「指针是不是宿主/UC/包装器/字体」答案的登记、
// 回收或字段补写都要递增它, 否则按指针缓存会把旧答案留给复用地址的新对象。
uint32_t vb6_ucIdentityRev = 1;
void vb6_ucIdentityBump(void) { vb6_ucIdentityRev++; }

/* 账 #305 第二百八十二刀: 按**实例**找登记记录 —— 第二百五十八刀那种无窗宿主
   (InvisibleAtRuntime) 的 `hwnd` 就是 NULL, vb6_ho_find 那一把钥匙永远开不了它的门。
   刻意另开一位主人而**不给 ho_find 加第二条钥匙**: 实例指针与 HWND 住在同一地址空间,
   一枚 UC 实例的数值完全可能等于另一枚控件的 HWND (uc_host.c::vb6_UC_HwndOf 上面那段
   「已经就是 HWND 就别再查表」写的就是这个坑), 一把钥匙开两扇门会把真实窗口认成实例。 */
vb6_HostObjRec* vb6_ho_findInstance(const void* inst) {
    if (!inst) return NULL;
    for (int32_t i = 0; i < vb6_ucHoCount; i++) {
        if (!vb6_ucHo[i].hwnd && vb6_ucHo[i].instance == inst) return &vb6_ucHo[i];
    }
    return NULL;
}

vb6_UCRec* vb6_uc_findByHwnd(const void* hwnd) {
    if (!hwnd) return NULL;   // 账 #305 258: 无窗宿主 (InvisibleAtRuntime) 的 hwnd 就是 NULL
    for (int32_t i = 0; i < vb6_ucRecCount; i++) {
        if ((void*)vb6_ucRecs[i].hwnd == hwnd) return &vb6_ucRecs[i];
    }
    return NULL;
}

vb6_UCRec* vb6_uc_findByInstance(const void* inst) {
    for (int32_t i = 0; i < vb6_ucRecCount; i++) {
        if (vb6_ucRecs[i].me == inst) return &vb6_ucRecs[i];
    }
    return NULL;
}

// ============================================================
// 宿主状态换入/换出 (进程级 vb6_UserControl_* 全局)
// ============================================================

static void vb6_uc_defaultFont(void) {
    // vb6_UserControl_Font / vb6_Ambient_Font 为空时补一个默认字体对象
    if (!vb6_UserControl_Font) {
        vb6_UserControl_Font = (vb6_ComIface_Font*)vb6_UC_NewFont();
        vb6_Ambient_Font = vb6_UserControl_Font;
    }
    if (vb6_UserControl_Font && !vb6_UserControl_Font->Name)
        vb6_UserControl_Font->Name = vb6_BSTR_FromStr(L"MS Sans Serif");
    if (!vb6_Ambient_Font) vb6_Ambient_Font = vb6_UserControl_Font;
}

/* 账 #257 续(诊断期): 兼容全局 vb6_UserControl_ParentControls 的同步点。 */
static void vb6_uc_syncParentControls(void) {
    extern void* vb6_UC_ParentControls(void);
    extern void* vb6_UserControl_ParentControls;
    vb6_UserControl_ParentControls = vb6_UC_ParentControls();
}

void vb6_uc_push(vb6_UCRec* r, vb6_UCSaved* saved) {
    saved->scaleWidth = vb6_UserControl_ScaleWidth;
    saved->scaleHeight = vb6_UserControl_ScaleHeight;
    saved->scaleMode = vb6_UserControl_ScaleMode;
    saved->hDC = vb6_UserControl_hDC;
    saved->containerHwnd = vb6_UserControl_ContainerHwnd;
    saved->enabled = vb6_UserControl_Enabled;
    saved->font = vb6_UserControl_Font;
    saved->ambientFont = vb6_Ambient_Font;
    saved->userWidth = vb6_UserControl_Width;
    saved->userHeight = vb6_UserControl_Height;
    saved->drawWidth = vb6_UserControl_DrawWidth;
    /* Fix 296 / 3b: Extender 那 15 枚全局**刻意不**存取。发码侧全部走实例通道
       (vb6_UC_GetExtenderMemberNum/Str/Obj + vb6_UC_SetExtenderMember, 内部统一经
       vb6_UC_ExtenderField 落到当前实例记录 vb6_UCRec.ext*), 生成码里已经**一处**都
       不再读/写这些全局 —— 这套存取是纯开销, 而且它正是「控件之间互相污染」的来源。
       剩下的唯一读者是 vb6_UC_ExtenderField 的全局兜底段(uc_controls.c), 只在没有
       当前记录时才走, 属刻意保留的退路 —— 别把它连同这里一起"清理"掉。 */
    saved->hWnd = vb6_UserControl_hWnd;
    saved->autoRedraw = vb6_UserControl_AutoRedraw;
    saved->ext = vb6_UserControl_Extender;
    saved->fontBold = vb6_UserControl_FontBold;
    saved->fontUnderline = vb6_UserControl_FontUnderline;
    saved->current = vb6_ucCurrent;
    saved->foreColor = vb6_UserControl_ForeColor;
    saved->displayName = (void*)vb6_Ambient_DisplayName;

    vb6_uc_defaultFont();
    /* Fix <vbeclipse> rev18 → 账 #175: UserControl.ScaleWidth/ScaleHeight 按
       **.ctl 声明的 ScaleMode** 交出去 (r->scaleWidth/height 一律存设备像素)。
       rev18 当时按"desc->scaleMode 声明的是 1 (缇)"写了无条件 像素→缇, 那个前提
       是错的: 语料里 9 份 .ctl 有 8 份声明 3=Pixel (第 9 份没写、VB6 默认值也是
       1... 实测见 ai 账 #175), 于是像素型控件的 ScaleWidth 比绘图 DC 大 15 倍,
       Charts 2020 的饼/柱/面积/矩形全画在画布外 (空白)。
       缇那一档 (ucPerspective/ucFolder 那条链) 仍走 vb6_ScalePxToUser 的 mode==1
       分支, 与 rev18 逐字节等价。 */
    int32_t ucMode175 = r->desc ? r->desc->scaleMode : 1;
    vb6_UserControl_ScaleWidth = (int32_t)vb6_ScalePxToUser((double)r->scaleWidth, ucMode175, 0);
    vb6_UserControl_ScaleHeight = (int32_t)vb6_ScalePxToUser((double)r->scaleHeight, ucMode175, 1);
    vb6_UserControl_ScaleMode = ucMode175;
    /* 账 #305 第二百九十二刀: 非 WM_PAINT 期间的 UserControl.hDC = AutoRedraw 持久表面
       (VB6 语义). 没写过 .AutoRedraw = True 的控件仍旧是 NULL, 老行为不变。*/
    /* 账 #305 第五百刀: 创建期 .ctl AutoRedraw 建面时窗口常还是 0 尺寸 ⇒ adEnsure 早退, 
       adSurf.memDC 为空。这里 adOn 为真就按需 ensure (窗口已定尺寸)，否则 hDC 会是 NULL，
       RefreshPrivate 里的渐变/边框/Print 全部丢弃。 */
    /* b946: 非 AutoRedraw UC 在 WM_PAINT 之外也有有效 hDC —— VB6 的 UserControl.hDC
       是控件客户区 DC (ReadProperties/Load/Refresh 里 CreateDrawPlane/CreateFont 都依赖)。
       以前这里给 NULL, 于是 CreateCompatibleBitmap(NULL,...) 失败、m_hDCBack 留 1x1 单色位图,
       GetDeviceCaps(NULL, LOGPIXELSY) 得 0 令字体高/ItemHeight 为 0: 列表整块画不出来。
       只在没有 paint DC / AutoRedraw 表面时按需缓存窗口 DC，WM_DESTROY 释放。 */
    if (!r->hdc && !r->adOn && !r->adSurf.memDC && r->hwnd && IsWindow((HWND)r->hwnd) && !r->hdcIdle)
        r->hdcIdle = GetDC((HWND)r->hwnd);
    vb6_UserControl_hDC = r->hdc ? r->hdc
                        : (r->adOn || r->adSurf.memDC ? vb6_uc_autoRedrawDC(r) : r->hdcIdle);
    vb6_UserControl_ContainerHwnd = r->parent;   // 账 #180: 不再折成 int32_t
    vb6_UserControl_Enabled = r->enabled;
    if (r->font) {
        vb6_UserControl_Font = (vb6_ComIface_Font*)r->font;
        vb6_Ambient_Font = (vb6_ComIface_Font*)r->font;
    }
    /* Fix 296 / 3b: 这里曾把 r->ext* 回灌进那 15 枚 vb6_Extender_* 全局。**已删除** ——
       发码侧不再读它们, 唯一读者是 vb6_UC_ExtenderField 的兜底段, 而它只在没有当前记录
       时才走; 继续回灌只会让"全局是活状态"这个误会一直留着。Extender 的权威值是当前
       实例记录 vb6_UCRec.ext*, 经通道取, 不经全局。
       下面两行是 **UserControl** 那一族(vb6_UserControl_*), 与 Extender 无关, 保留。 */
    vb6_UserControl_Width = r->extWidth;
    vb6_UserControl_Height = r->extHeight;
    vb6_UserControl_hWnd = r->hwnd;                 // Fix 133u
    vb6_UserControl_AutoRedraw = 1;                 // Fix 133u: 事件驱动重绘
    vb6_UserControl_Extender.Visible = -1;          // Fix 133u: 默认可见
    vb6_UserControl_Extender.Height = r->scaleHeight; // Fix 133u
    /* ucTreeView: `UserControl.Extender.<成员>` 的设计期位置/名字/容器, 每实例一份。
       ucScrollbar.ctl 的 Parent/Top/Left/Name 属性直接读写这几枚字段。
       ZOrder 是方法形态 (`vb6_UserControl_Extender.ZOrder(LonValue, 1)`), 函数指针
       固定指向实现; 结构体初值也置了同一枚 (vb6rtl_com.c), 这里再兜一次。 */
    vb6_UserControl_Extender.Parent = r->parent;
    vb6_UserControl_Extender.Top = r->extTop;
    vb6_UserControl_Extender.Left = r->extLeft;
    vb6_UserControl_Extender.Name = r->displayNameBstr;
    vb6_UserControl_Extender.ZOrder = vb6_UC_ExtenderZOrder;
    vb6_UserControl_Extender.Index = r->index;      // §56: 控件数组下标 (-1=非数组)
    vb6_UserControl_FontBold = r->fontBold;
    vb6_UserControl_FontUnderline = r->fontUnderline;
    vb6_UserControl_ForeColor = r->foreColor;
    vb6_ucCurrent = r;

    // Fix 116: Ambient.DisplayName = 控件实例名 (VB6 语义)。
    // 控件内常见用法: m_Title = .ReadProperty("Title", Ambient.DisplayName)
    // → 此前恒为 NULL, 于是 ucChartArea1 / ucPieChart1 / ucTreeMaps1 等标题全空。
    // 名字在实例创建时写入 r->ctrlName, 这里惰性缓存成 BSTR 复用, 避免每次
    // push 都分配 (push 在每次绘制/事件都会发生)。
    if (!r->displayNameBstr && r->ctrlName[0])
        r->displayNameBstr = SysAllocString(r->ctrlName);
    vb6_Ambient_DisplayName = r->displayNameBstr;
    vb6_uc_syncParentControls();
}

void vb6_uc_pop(const vb6_UCSaved* saved) {
    vb6_UserControl_ScaleWidth = saved->scaleWidth;
    vb6_UserControl_ScaleHeight = saved->scaleHeight;
    vb6_UserControl_ScaleMode = saved->scaleMode;
    vb6_UserControl_hDC = saved->hDC;
    vb6_UserControl_ContainerHwnd = saved->containerHwnd;
    vb6_UserControl_Enabled = saved->enabled;
    vb6_UserControl_Font = (vb6_ComIface_Font*)saved->font;
    vb6_Ambient_Font = (vb6_ComIface_Font*)saved->ambientFont;
    /* Fix 296 / 3b: 这里曾把那 15 枚 vb6_Extender_* 全局从 saved 还原。**已删除** ——
       生成码一处都不再读它们(push 也不再存/publish), Extender 的权威值是当前实例记录
       vb6_UCRec.ext*, 经 vb6_UC_ExtenderField 取。下一行是 **UserControl** 那一族,
       与 Extender 无关, 保留。 */
    vb6_UserControl_Width = saved->userWidth;        // Fix 162
    vb6_UserControl_Height = saved->userHeight;      // Fix 162
    vb6_UserControl_DrawWidth = saved->drawWidth;    // ucSlider
    vb6_UserControl_hWnd = saved->hWnd;              // Fix 133u
    vb6_UserControl_AutoRedraw = saved->autoRedraw;  // Fix 133u
    vb6_UserControl_Extender = saved->ext;           // Fix 133u
    vb6_UserControl_FontBold = saved->fontBold;
    vb6_UserControl_FontUnderline = saved->fontUnderline;
    vb6_UserControl_ForeColor = saved->foreColor;
    vb6_ucCurrent = saved->current;
    vb6_Ambient_DisplayName = (BSTR)saved->displayName;   // Fix 116
    vb6_uc_syncParentControls();
}

// 仅换入不换出 — 供「窗体代码直接调用控件公开方法」路径使用
// (vb6_ucChartBar_AddSerie(...) 内部会读 ScaleWidth / 调 UserControl.Refresh)。
void vb6_UC_Enter(void* hwnd) {
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    // b918: 无窗宿主 (InvisibleAtRuntime) 的实例槽里装的是 r->me 而非 HWND
    // (见 HostCreate 末尾 return (void*)r->me)，这里要跟着认一次实例，否则
    // cgen 的 vb6_UC_Enter(vb6_hwnd_vkSysTray1) 静默早退，ReadProperties 里
    // UserControl.HWnd / ContainerHwnd 全是旧的 0。
    if (!r && hwnd) r = vb6_uc_findByInstance(hwnd);
    if (!r) return;
    vb6_UCSaved saved;
    vb6_uc_push(r, &saved);   // 有意不弹栈: "当前实例"语义 = 最近进入者
}

// ============================================================
// 账 #179: **成对**的换入/换出 —— 控件代码不管被谁调都跑在自己的宿主上下文里
//
// 上面那个 vb6_UC_Enter 只在"窗体创建控件"之后换入一次且不弹栈, 于是进程级全局
// (vb6_UserControl_ScaleMode / .hWnd / .hDC / .Font / .Enabled / Extender.* /
//  .BackColor ...) 停在"最近创建的那枚控件"上。实测 (tests/ve_units): 缇型那一枚
// 控件在自己 Initialize 里读 ScaleMode=1, 被容器调同一个方法时读到 3 —— 那是另一枚
// 像素型控件留下的值。同一个坑 #178 用"按实例取"的出口治了 ScaleWidth/TextWidth 两条,
// 但那是逐个成员抄一遍; 这一对是**一处口径**: 发码在每个 .ctl 实例方法的体首
// Push、统一出口尾 Pop, 于是整批成员一次性归位。
// 能这么做的前提: Exit Function/Property 已经走 vb6_proc_exit 统一出口尾
// (cgen_decl_func.cpp / _proc.cpp / _prop.cpp 的"Fix <vbeclipse>: 统一出口"),
// 所以提前返回不会漏弹。
//
// 栈是 RTL 自己的 (生成码只见到两个 void 函数, 不需要 vb6_UCSaved 的定义)。
// 溢出/查不到实例时压一个"原样快照", Pop 时等值还原 ⇒ 与不换入等价, 且配平不破。
// ============================================================
#define VB6_UC_CTX_DEPTH 64
static vb6_UCSaved g_uc_ctxStack[VB6_UC_CTX_DEPTH];
static uint8_t g_uc_ctxReal[VB6_UC_CTX_DEPTH];   // 1 = 真换入过, 需要还原
static int32_t g_uc_ctxDepth = 0;

static void vb6_uc_snapshot(vb6_UCSaved* s) {
    // 把当前全局原样抄一份 (不改变任何值): Pop 时等值还原
    vb6_UCRec* cur = vb6_ucCurrent;
    if (cur) { vb6_uc_push(cur, s); return; }     // 已知实例: 重推一次即可自洽
    s->scaleWidth = vb6_UserControl_ScaleWidth;
    s->scaleHeight = vb6_UserControl_ScaleHeight;
    s->scaleMode = vb6_UserControl_ScaleMode;
    s->hDC = vb6_UserControl_hDC;
    s->containerHwnd = vb6_UserControl_ContainerHwnd;
    s->enabled = vb6_UserControl_Enabled;
    s->font = vb6_UserControl_Font;
    s->ambientFont = vb6_Ambient_Font;
    s->userWidth = vb6_UserControl_Width;
    s->userHeight = vb6_UserControl_Height;
    /* Fix 296 / 3b: 这里曾把 15 枚 vb6_Extender_* 全局拷进 s。**已删除**, 两个理由:
       1) vb6_UCSaved 里那 15 个字段跟着一起删了(Clean Slate), 留着这半截编不过;
       2) 更根本 —— 这条分支把 g_uc_ctxReal[slot] 置 0, 而 g_uc_ctxStack[slot] 全仓
          **只被** vb6_uc_pop 读一次(uc_host.c:391), 且那句被 if (g_uc_ctxReal[slot])
          挡着 ⇒ 走 snapshot 这条路时整个 saved 结构**写了从来没人读**。它压根不是
          什么退路, 只是一次没人消费的全局快照。
       Extender 真正的兜底在 vb6_UC_ExtenderField 的全局兜底段(uc_controls.c) —— 那个
       保留, 它是**读通道成员**时才走的路, 与这里不是一回事。 */
    s->hWnd = vb6_UserControl_hWnd;
    s->autoRedraw = vb6_UserControl_AutoRedraw;
    s->ext = vb6_UserControl_Extender;
    s->current = vb6_ucCurrent;
    s->displayName = (void*)vb6_Ambient_DisplayName;
}

void vb6_UC_PushInstance(void* inst) {
    if (g_uc_ctxDepth >= VB6_UC_CTX_DEPTH) return;   // 溢出: 整对空转
    vb6_UCRec* r = inst ? vb6_uc_findByInstance(inst) : NULL;
    int32_t slot = g_uc_ctxDepth++;
    if (r) { vb6_uc_push(r, &g_uc_ctxStack[slot]); g_uc_ctxReal[slot] = 1; }
    else   { vb6_uc_snapshot(&g_uc_ctxStack[slot]); g_uc_ctxReal[slot] = 0; }
}

void vb6_UC_PopInstance(void) {
    if (g_uc_ctxDepth <= 0) return;
    int32_t slot = --g_uc_ctxDepth;
    if (g_uc_ctxReal[slot]) vb6_uc_pop(&g_uc_ctxStack[slot]);
}

// `UserControl.Width/Height` 是**实例对象**的尺寸 (单位=容器的 ScaleMode), 不是一枚只读快照。
// 改前发码只写全局量、窗口不动 ⇒ ucGIF 的 AutoSize 算对了 1815 twips 却停在 495 (33px),
// 121x96 的 GIF 被裁在 33x33。
// 顺序很重要: 先把 r->extWidth 写好, 再改窗口 —— WM_SIZE 里会被 `vb6_uc_push` 拿去做
// `UserControl_Width`, 而 UserControl_Resize 的
// `bdrSize = Width/15 - ScaleWidth` 就是靠这两枚**同一时刻同一口径**才收敛 (否则自我喂养)。
void vb6_UserControl_SetWidth(int32_t twips) {
    vb6_UCRec* r = vb6_ucCurrent;
    vb6_UserControl_Width = twips;
    if (!r || !r->hwnd) return;
    r->extWidth = twips;
    /* .ctl 里 `UserControl.Width` 与 `(vWindow.Width + bdrSize) * TwipsPerPixelX` 同尺 ⇒
       缇。容器 ScaleMode 这枚在本工程不可靠地报 3, 所以按 .ctl 自己的口径除 ——
       与 UserControl_Resize 的算式逐字一致。 */
    int32_t tpx = vb6_Screen_TwipsPerPixelX(); if (tpx <= 0) tpx = 15;
    int32_t px = (int32_t)((double)twips / (double)tpx);
    if (px <= 0) return;
    RECT rc; GetWindowRect((HWND)r->hwnd, &rc);
    if ((rc.right - rc.left) == px) return;   /* 已到位: 不惊动窗口 */
    SetWindowPos((HWND)r->hwnd, NULL, 0, 0, (int)px, rc.bottom - rc.top,
                 SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
}

void vb6_UserControl_SetHeight(int32_t twips) {
    vb6_UCRec* r = vb6_ucCurrent;
    vb6_UserControl_Height = twips;
    if (!r || !r->hwnd) return;
    r->extHeight = twips;
    int32_t tpy = vb6_Screen_TwipsPerPixelY(); if (tpy <= 0) tpy = 15;
    int32_t px = (int32_t)((double)twips / (double)tpy);
    if (px <= 0) return;
    RECT rc; GetWindowRect((HWND)r->hwnd, &rc);
    if ((rc.bottom - rc.top) == px) return;
    SetWindowPos((HWND)r->hwnd, NULL, 0, 0, rc.right - rc.left, (int)px,
                 SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
}

void vb6_UC_RefreshCurrent(void) {
    // czUI fix: WM_PAINT 内**不能** invalidate+update — UserControl_Paint/RedrawControl
    // 末尾的 `If AutoRedraw Then UserControl.Refresh` 会在 WM_PAINT 里强制同步重绘,
    // 形成 PAINT→Refresh→PAINT 无限循环 (czFormDemo 顶部 ~110fps 闪烁)。
    // 但反过来"什么都不做"也不对 (缺陷 3): .ctl 的自定义属性 Let (ItemVisible 等)
    // 只调 Refresh, 没有别处 invalidate ⇒ 属性改了窗口却不失效, 实测点击后 22.7s
    // 内一次重绘都没有 (参考 VB6 同操作 140ms 首帧 / 340ms 稳定)。所以这里:
    //   绘制中(depth>0) → 短路 (保留上面那条防环); 否则 → 失效 + 同步重绘,
    //   与 VB6 Refresh 的"立即上屏"语义一致。
    if (vb6_UC_PaintDepth() > 0) return;
    vb6_UCRec* r = vb6_ucCurrent;
    if (!r || !r->hwnd) return;
    InvalidateRect(r->hwnd, NULL, FALSE);
    UpdateWindow(r->hwnd);
}

// Fix 133u: UserControl.Cls — 清空控件的客户区背景, 下一轮 WM_PAINT 重绘.
// .ctl 里控件重绘是事件驱动 (InvalidateRect → UserControl_Paint → GDI+ 绘制),
// 此处置位背景即可, 具体清空效果由绘制路径自然覆盖.
void vb6_UserControl_Cls(void) {
    // czUI fix: 不能用 InvalidateRect 实现 — 控件在 RedrawControl 开头调用 Cls,
    // 而 RedrawControl 又由 WM_PAINT 驱动, invalidate 会造成
    // "PAINT→Cls→invalidate→PAINT" 无限重绘循环 (czFormDemo ~90fps 闪烁)。
    // RTL 的 WM_PAINT 每次 BeginPaint 后都是全新表面, 且控件随后会完整重绘,
    // 因此 Cls 在本架构下等价于空操作。
    // 账 #305 第二百九十二刀: 例外是 AutoRedraw 控件 —— 它的表面是常驻的, Cls 必须
    // 真的把它清成 ambient 底色 (FrameW 的 DrawFrame 就以 Cls 开头)。
    vb6_UCRec* r = vb6_ucCurrent;
    if (!r) return;
    /* 账 #305 第五百刀: VB6 的 UserControl.hDC 在 WM_PAINT 之外也有效 —— 控件在属性过程
       里 `bNotOk=False: UserControl_Paint: bNotOk=True` 手工调绘制、并用 Cls 开头时，
       绘制落在常驻表面上，下一次 WM_PAINT 由宿主贴回 (vkTextBox 的图例渐变/边框/旋转字
       整块缺失)。以前非 AutoRedraw 控件 hDC=NULL ⇒ Cls 空转、之后所有 GDI 调用丢弃。
       这里在 WM_PAINT 之外的 Cls 按需建表面并交回 hDC；透明控件保持原路径。 */
    if (!r->adSurf.memDC && !r->hdc && r->hwnd &&
        !(r->desc && r->desc->transparent)) {
        HDC adc = vb6_uc_autoRedrawDC(r);
        if (adc) { vb6_UserControl_hDC = adc; return; }
    }
    if (r->adSurf.memDC) {
        vb6_uc_autoRedrawCls(r);
        if (!r->hdc) vb6_UserControl_hDC = vb6_uc_autoRedrawDC(r);
    }
}
// 账 #305 第二百九十二刀: 代码生成侧的 `UserControl.AutoRedraw = v` 落到这里
// (判据同 Extender 那条通道: 写侧出口在 cgen 里只此一处, RTL 只留这一个入口)。
void vb6_UC_SetAutoRedraw(void* value) {
    int32_t on = (int32_t)(intptr_t)value;
    vb6_UserControl_AutoRedraw = (int16_t)on;
    vb6_UCRec* r = vb6_ucCurrent;
    if (!r) return;
    vb6_uc_autoRedrawSet(r, on);
    vb6_UserControl_hDC = on ? vb6_uc_autoRedrawDC(r) : NULL;
}

// 账 #305 第二百九十二刀: TabStrip 的页控件是**并列的兄弟窗口** (ComCtlsDemo 的
// Picture3 装着第二页整个 FrameW), 在 VB6 里 TabStrip 永远沉在它们下面 —— 实测参考
// 版 z 序: 27 个兄弟里 TabStrip 排第 28 = 最底, Picture3/Animation 都在它上面。
// C3 按创建顺序排 ⇒ TabStrip 压在 Picture3 上, 一整页控件全被它的白底盖掉。
// 只在窗体画第一帧前沉一次 (之后用户可以自己改 z 序, 不再抢)。
void vb6_UC_SetControlContainer(void* hwnd) {
    if (hwnd) SetPropW((HWND)hwnd, L"VB6_ControlContainer", (HANDLE)1);
}

void vb6_UC_SinkTabBackdrops(void* parentHwnd) {
    HWND parent = (HWND)parentHwnd;
    if (!parent || GetPropW(parent, L"VB6_TabBackdropsSunk")) return;
    SetPropW(parent, L"VB6_TabBackdropsSunk", (HANDLE)1);
    for (int32_t i = 0; i < vb6_ucRecCount; i++) {
        vb6_UCRec* r = &vb6_ucRecs[i];
        if (!r->hwnd || r->parent != parent || !r->desc || !r->desc->typeName) continue;
        const char* p = strrchr(r->desc->typeName, '.');
        if (!p) p = r->desc->typeName; else p++;
        /* 账 #305 第二百九十二刀: TabStrip 永远在页控件下面；工程内
           UserControl 头里写了 ControlContainer = -1 的同理 (ctlTabs 在
           frmOption 里被它盖住第一页内容)。 */
        if (_stricmp(p, "TabStrip") != 0
            && !GetPropW(r->hwnd, L"VB6_ControlContainer")) continue;
        SetWindowPos(r->hwnd, HWND_BOTTOM, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    }
}

// Fix 133u: UserControl.Parent (容器窗体对象).
//   czUI.ctl 用它做全屏/恢复: Parent.hWnd / Parent.Icon.Handle 读取窗体,
//   Parent.Move 移动窗体, With Parent 内 .Left/.Top/.Width/.Height 走宿主模型的
//   属性分派 (vb6_Host_GetProp/SetProp → vb6forms_ctrl.c 那四对进出口, 账 #247).
//   这里以控件的容器窗口为起点, GetAncestor(GA_ROOT) 找到顶层窗体窗口.
static HWND vb6_uc_ParentHwndRaw(void) {
    if (!vb6_ucCurrent) return NULL;
    HWND ctrl = vb6_ucCurrent->hwnd ? vb6_ucCurrent->hwnd
               : (HWND)(intptr_t)vb6_ucCurrent->parent;
    if (!ctrl) return NULL;
    HWND root = GetAncestor(ctrl, GA_ROOT);
    HWND parent = vb6_ucCurrent->parent;
    if (parent && root && parent != root)
        return root;              // 顶层窗体窗口
    return parent ? parent : root;
}

void* vb6_UC_ParentObject(void)     { return (void*)vb6_uc_ParentHwndRaw(); }
void* vb6_UC_ParentHwnd(void)       { return (void*)vb6_uc_ParentHwndRaw(); }

void* vb6_UC_ParentIconHandle(void) {
    HWND fw = vb6_uc_ParentHwndRaw();
    if (!fw) return NULL;
    HANDLE icon = (HANDLE)SendMessageW(fw, WM_GETICON, ICON_BIG, 0);
    if (!icon)
        icon = (HANDLE)(LONG_PTR)GetClassLongPtrW(fw, GCLP_HICON);
    return (void*)icon;
}

void vb6_UC_ParentMove(int32_t left, int32_t top, int32_t width, int32_t height) {
    HWND fw = vb6_uc_ParentHwndRaw();
    if (!fw) return;
    /* 账 #251: 这四个数是 VB 侧的量纲 (缇 —— 宿主模型读出的 Parent.Left/.Width 就是它，
       czUI 的全屏那一支存的也是它)，而 MoveWindow 要的是像素。此前这里原样交出去 ⇒
       607 缇落在 607 像素上 (差 15 倍那一族 #175/#247 的老形状，只是这次住在 call 那一路)。
       摆位只有一个收口: vb6_ControlMove (它管单位换算、坐标空间、#230 那张 VB 侧几何
       缓存、以及尺寸真变时的 Resize)。本单元不 include vb6forms_prop.h —— 与
       vb6_ControlMove 自己 extern vb6_InvokeFormResize 同一条纪律 (三头混一个 TU 会撞)。*/
    extern void vb6_ControlMove(void* hwnd, double l, double t, double w, double h, int mask);
    vb6_ControlMove((void*)fw, (double)left, (double)top, (double)width, (double)height, 15);
}

/* ================= 账 #305 第二百八十五刀: 单选组的容器侧 =================
   「同一组里只能选一个」这一条**不在控件代码里，也不在 OS 里**：
   实测靶工程那两枚 `OptionButtonW` 的内层钮 `style & BS_TYPEMASK = 0x4` =
   `BS_RADIOBUTTON`（**不是** BS_AUTORADIOBUTTON ⇒ OS 不代管互斥）、两枚 `GetDlgCtrlID`
   都是 0、而且**父窗是两个不同的宿主窗口**（OS 的单选组要求同父）⇒ 谁来撤别人?
   答案写在控件自己代码里：`Value` 的 Property Let 每一次改值都发
   `UserControl.PropertyChanged "Value"`（`OptionButtonW.ctl:1284`；2321 那一发旁边还留着
   注释「…so that option groups behave correctly」）⇒ 是**容器**收到通知后撤兄弟。
   而 C3 这一发是空壳（`vb6rtl_com.c` 把 propName 一扔）⇒ 两台能同时勾上。
   组的口径按「同一容器 + 同一 UC 类型 + 两边都带单选样式」收：
   样式这一问不可省 —— 同工程里 `CheckBoxW1/2` 的 Let 同样发 `PropertyChanged`，
   只看「同型 + Value 答真」就会把复选框也强制成互斥（那是把一条修好、把另一条修坏）。
   ⚠ 只认 `BS_RADIOBUTTON` / `BS_AUTORADIOBUTTON` 两档；`BS_OWNERDRAW` 那档（.ctl 在
   Graphical/OwnerDraw 下把样式整个换成 OWNERDRAW，1655~1658）今天仍然没有主人 —— 那是
   收窄不是回归（改之前那档也是谁都不撤）。vb6forms.c 那位 `vb6_tabIsRadio` 只认
   AUTORADIO（它问的是「OS 会不会自己换勾」，与本刀这一问不同形，故意不合）。 */
static BOOL CALLBACK vb6_ucRadioEnumProc(HWND h, LPARAM l) {
    wchar_t cls[16];
    int* hit = (int*)l;
    if (GetClassNameW(h, cls, 15) > 0 && wcscmp(cls, L"Button") == 0) {
        uint32_t kind = (uint32_t)(GetWindowLongW(h, GWL_STYLE) & BS_TYPEMASK);
        if (kind == BS_RADIOBUTTON || kind == BS_AUTORADIOBUTTON) *hit = 1;
    }
    return 1;
}

static int vb6_ucHasRadioStyle(vb6_UCRec* r) {
    int hit = 0;
    if (!r || !r->hwnd || !IsWindow((HWND)r->hwnd)) return 0;
    EnumChildWindows((HWND)r->hwnd, vb6_ucRadioEnumProc, (LPARAM)&hit);
    return hit;
}

/* 「这一枚 Value 现在算不算真」不自己列表回答 —— 走 `vb6_VariantToBool` 那一位既有的
   口径主人 (Empty/0/False 为假)，与第二百四十四刀 `vb6_ComResultToBool` 同一取舍:
   手写一张按档的表就等于给「谁答这一档」再开一张家。 */
void vb6_UC_ValueGroupNotify(const wchar_t* propName) {
    vb6_UCRec* self = vb6_ucCurrent;
    if (!self || !self->me || !self->desc) return;
    if (!propName || _wcsicmp(propName, L"Value") != 0) return;
    if (!vb6_ucHasRadioStyle(self)) return;
    vb6_VARIANT mine;
    memset(&mine, 0, sizeof(mine));
    if (!vb6_UC_OwnPropGet(self->me, L"Value", &mine)) return;
    int isTrue = vb6_VariantToBool(mine) != 0;
    vb6_VariantClear(&mine);
    /* 撤勾那一发也会走到这里（Let 无条件通知）：自己已经不算真就别再动兄弟,
       否则兄弟的 Let 又发一声 ⇒ 互相反咬。 */
    if (!isTrue) return;
    vb6_VARIANT off;
    memset(&off, 0, sizeof(off));
    off.vt = VT_BOOL;
    off.boolVal = 0;   /* VARIANT_FALSE */
    for (int32_t i = 0; i < vb6_ucRecCount; i++) {
        vb6_UCRec* r2 = &vb6_ucRecs[i];
        if (r2 == self || !r2->me || r2->desc != self->desc) continue;
        if (r2->parent != self->parent) continue;
        if (!vb6_ucHasRadioStyle(r2)) continue;
        vb6_UC_OwnPropSet(r2->me, L"Value", &off);
    }
}

void vb6_UC_Register(const vb6_UserControlDesc* desc) {
    if (!desc || !desc->typeName) return;
    for (int32_t i = 0; i < vb6_ucDescCount; i++) {
        if (_stricmp(vb6_ucDescs[i]->typeName, desc->typeName) == 0) return;  // 已注册
    }
    if (vb6_ucDescCount < VB6_UC_MAX_DESC) vb6_ucDescs[vb6_ucDescCount++] = desc;
}

static const vb6_UserControlDesc* vb6_uc_findDesc(const char* typeName) {
    if (!typeName) return NULL;
    const char* dot = strrchr(typeName, '.');
    if (dot) typeName = dot + 1;   // 接受 "Proyecto1.ucChartBar"
    for (int32_t i = 0; i < vb6_ucDescCount; i++) {
        if (_stricmp(vb6_ucDescs[i]->typeName, typeName) == 0) return vb6_ucDescs[i];
    }
    return NULL;
}

// Fix <vbeclipse> 2026-10-12 (账 #257 第十二层): "加载路径推迟激活"的两个内部件 ——
// 见 uc_host_create.inc 的 vb6_uc_activate 与本文件 vb6_UC_SetSkipInitProps 的说明。
// (vb6_uc_deferActivate 的定义在文件前部, 紧邻 vb6_UC_SetSkipInitProps。)
static int vb6_uc_deferActivateTake(void) {
    int v = vb6_uc_deferActivate;
    vb6_uc_deferActivate = 0;   // 一次性: HostCreate 最前面取走, 设计子控件看不到它
    return v;
}

// Show/Resize 补发段 (Fix 112 原在内联在 HostCreate 末尾; 第十二层把它抽出来, 以便
// 加载路径推迟到 ReadProperties 之后再调用 —— 见 uc_host_create.inc)。
static void vb6_uc_activate(vb6_UCRec* r) {
    if (!r) return;
    HWND hwnd = r->hwnd;
    const vb6_UserControlDesc* desc = r->desc;
    if (desc->resize) {
        RECT rc; GetClientRect(hwnd, &rc);
        r->scaleWidth = rc.right;
        r->scaleHeight = rc.bottom;
        vb6_UCSaved saved;
        vb6_uc_push(r, &saved);
        vb6_uc_trace("resize.begin", desc->typeName, r->me);
        desc->resize(r->me);
        vb6_uc_trace("resize.end", desc->typeName, r->me);
        vb6_uc_pop(&saved);
        vb6_heap_probe("after-resize", desc->typeName);
    }
    if (desc->show) {
        // VB6 的 UserControl_Show 是"控件**变可见**"事件: 建窗阶段父窗体还没 Show,
        // 此刻触发等于在 Form_Load 之前跑 (实测 Form4: Update 面对空树 → 整窗空白)。
        // 父窗已可见(运行期动态加控件)才立即发; 否则挂起到 vb6_ShowForm 派发完
        // 延迟 Form_Load 之后统一补发 (vb6_UC_FirePendingShows)。
        if (!IsWindowVisible(hwnd)) {
            r->pendingShow = 1;
            vb6_uc_trace("show.defer", desc->typeName, r->me);
        } else {
            vb6_UCSaved saved;
            vb6_uc_push(r, &saved);
            vb6_uc_trace("show.begin", desc->typeName, r->me);
            desc->show(r->me);
            vb6_uc_trace("show.end", desc->typeName, r->me);
            vb6_uc_pop(&saved);
            vb6_heap_probe("after-show", desc->typeName);
        }
    }
    vb6_uc_trace("create.end", desc ? desc->typeName : "?", r->me);
    InvalidateRect(hwnd, NULL, FALSE);
}

// 补发挂起的 UserControl_Show: 由 vb6_ShowForm 在延迟 Form_Load 派发完、
// ShowWindow 之前调用 —— 与 VB6 的 "Form_Load → 控件变可见 → UserControl_Show" 对齐。
static BOOL CALLBACK vb6_uc_fireShowCb(HWND h, LPARAM lp) {
    (void)lp;
    vb6_UCRec* r = vb6_uc_findByHwnd((void*)h);
    if (r && r->pendingShow && r->ready && r->desc && r->desc->show) {
        r->pendingShow = 0;
        vb6_UCSaved saved;
        vb6_uc_push(r, &saved);
        vb6_uc_trace("show.begin", r->desc->typeName, r->me);
        r->desc->show(r->me);
        vb6_uc_trace("show.end", r->desc->typeName, r->me);
        vb6_uc_pop(&saved);
        vb6_heap_probe("after-show", r->desc->typeName);
    }
    return TRUE;
}

void vb6_UC_FirePendingShows(void* parentHwnd) {
    if (!parentHwnd) return;
    EnumChildWindows((HWND)parentHwnd, vb6_uc_fireShowCb, 0);
}

void vb6_UC_ActivateHost(void* hwnd) {
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    if (!r || !r->pendingActivate) return;
    r->pendingActivate = 0;
    vb6_uc_activate(r);
}

// 账 #305 第二百五十八刀: `UserControl.InvisibleAtRuntime = -1` 的 UC 在 VB6 里**根本
// 不建窗口**（隐藏 ≠ 不建窗 —— 参考里 vis=0 的 UC 窗口照样在枚举里）。cgen 按 .ctl 头里
// 那一行在创建前后置位本标志: 置位时宿主记录照建（实例 / 属性 / 成员调用都要能用），
// 只跳过 CreateWindowEx / z 序 / Show / Resize 那几件必须有窗口的事。
// 它**不**由 ucHostInit 消费（与 skipInitProps 不同）—— 无窗 UC 的设计期子控件也都不该建窗，
// 嵌套的 HostCreate 读到同一个 1 是对的；cgen 在每次创建后清 0。
static int vb6_uc_windowless = 0;
void vb6_UC_SetWindowless(int v) { vb6_uc_windowless = v; }

// VB6 语义的 UserControl.hWnd：.ctl 头部声明 Windowless = -1 时，windowless 模式
// 下该属性返回 0（容器把控件强制转成 windowed 时才给非零句柄）；C3 实现上 UC 恒有
// 宿主子窗，所以源码表达式经这里按 desc->windowless 换算。RTL 内部仍直接读全局。
void* vb6_UC_VisibleHwnd(void) {
    if (vb6_ucCurrent && vb6_ucCurrent->desc && vb6_ucCurrent->desc->windowless)
        return NULL;
    return vb6_UserControl_hWnd;
}

void* vb6_UC_HostCreate(const char* typeName, int32_t left, int32_t top,
                        int32_t width, int32_t height, void* hParent, void* hInstance,
                        const char* ctrlName, int32_t index) {
#include "uc_host_create.inc"

}

void* vb6_UC_InstanceOf(void* hwnd) {
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    // 账 #305 第二百五十八刀: 无窗宿主 (InvisibleAtRuntime) 交回来的槽里装的是**实例**而不是
    // 句柄 (见 uc_host_create.inc 末尾), 所以这里按实例再兜一次 —— 否则那三枚 ImageList 的
    // 成员访问 (ListImages 一族) 全部落空。
    if (!r && hwnd) r = vb6_uc_findByInstance(hwnd);
    return r ? r->me : NULL;
}

void* vb6_UC_HwndOf(void* instance) {
    if (!instance) return NULL;
    // 已经就是 HWND 就别再查表 —— vb6_uc_findByInstance 只比指针, 地址空间
    // 碰撞时会把一个真实窗口 HWND 认成某个 UC 实例, 换出那个 rec 里未初始化
    // 的 hwnd 垃圾值, 后续 IsWindow/ShowWindow 全部作用在无效句柄上
    // (实测 frmView* 窗体 Visible=True 静默失效, 停靠面板 0x0)。
    if (IsWindow((HWND)instance)) return instance;
    vb6_UCRec* r = vb6_uc_findByInstance(instance);
    if (r && IsWindow((HWND)r->hwnd)) return (void*)r->hwnd;
    return NULL;
}

int32_t vb6_UC_IsHostHwnd(void* hwnd) {
    return vb6_uc_findByHwnd(hwnd) != NULL;
}

/* 账 (ucSwitch_2022 / ucSwitch8): 设计期 `Enabled = 0` 由 cgen 发成
 * `vb6_SetControlEnabled` —— 那一枚只做 EnableWindow, 而 `UserControl.Enabled`
 * 读的是**本实例记录** r->enabled (vb6_uc_push: vb6_UserControl_Enabled = r->enabled),
 * 那一位从来没人写过, 恒 -1。于是绘制里 `If UserControl.Enabled = False Then
 * BkColor = &HD6D6D6` 永远不成立: 开关确实点不动 (窗口禁了), off 却画成默认红
 * (m_TrackColorOff = vbRed) 而不是禁用灰。
 * 窗口 Enabled 与 UserControl.Enabled 必须由同一位主人一起改。 */
void vb6_UC_SetHostEnabled(void* hwnd, int enabled) {
    if (!hwnd) return;
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    /* 无窗宿主 (Windowless=-1) 交回的是实例指针而不是 HWND; 只有**不是窗口**
     * 时才按实例回查, 免得某个真实 HWND 的数值碰巧等于别的实例的指针。 */
    if (!r && !IsWindow((HWND)hwnd)) r = vb6_uc_findByInstance(hwnd);
    if (r) r->enabled = enabled ? -1 : 0;
}

// Fix <vbeclipse> rev18: UserControl **自有 Property 的按名桥** (晚绑定访问用)。
// 见 vb6forms_controls.h 里 vb6_UcPropDesc 的说明。obj 可以是 UC 实例指针, 也可以是
// 宿主 HWND (两种形态的调用点都有); thunk 一律拿**实例**调用 (desc->props[i].get/set 的
// 第一个形参是 `vb6_cls_X*`)。
static const vb6_UcPropDesc* vb6_uc_ownPropLookup(void* obj, const wchar_t* name, void** outInst) {
    vb6_UCRec* r;
    if (!obj || !name) return NULL;
    r = vb6_uc_findByInstance(obj);
    if (!r) r = vb6_uc_findByHwnd(obj);
    if (!r || !r->desc || !r->desc->props || r->desc->propCount <= 0) return NULL;
    for (int32_t i = 0; i < r->desc->propCount; i++) {
        const vb6_UcPropDesc* pd = &r->desc->props[i];
        if (pd->name && _wcsicmp(pd->name, name) == 0) {
            if (outInst) *outInst = r->me;
            return pd;
        }
    }
    return NULL;
}

int32_t vb6_UC_OwnPropGet(void* obj, const wchar_t* name, void* outV) {
    void* inst = NULL;
    const vb6_UcPropDesc* pd = vb6_uc_ownPropLookup(obj, name, &inst);
    if (!pd || !pd->get || !inst) return 0;
    /* 账 #178: 容器→控件的每一次进入都要先把该控件的宿主上下文换进来 (见
       vb6_UC_OwnMethodCall 里那条口径的完整说明)。 */
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    vb6_UCSaved saved;
    if (r) vb6_uc_push(r, &saved);
    pd->get(inst, outV);
    if (r) vb6_uc_pop(&saved);
    return 1;
}

int32_t vb6_UC_OwnPropSet(void* obj, const wchar_t* name, const void* inV) {
    void* inst = NULL;
    int32_t ok;
    const vb6_UcPropDesc* pd = vb6_uc_ownPropLookup(obj, name, &inst);
    if (!pd || !pd->set || !inst) return 0;
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    vb6_UCSaved saved;
    if (r) vb6_uc_push(r, &saved);
    ok = pd->set(inst, inV) ? 1 : 0;
    if (r) vb6_uc_pop(&saved);
    return ok;
}

// PROPERTYPUTREF 入口 (`Set x.P = v` / `x.P = Nothing`)。属性若没声明 Property Set,
// 退化到 put 槽 —— 与改动前的行为一致, 不新造错误 (oracle 只证明了两条入口各自
// 存在, 没证明缺一侧时 VB6 会报什么)。
int32_t vb6_UC_OwnPropSetRef(void* obj, const wchar_t* name, const void* inV) {
    void* inst = NULL;
    int32_t ok;
    const vb6_UcPropDesc* pd = vb6_uc_ownPropLookup(obj, name, &inst);
    if (!pd || !inst) return 0;
    if (!pd->setref) return pd->set ? vb6_UC_OwnPropSet(obj, name, inV) : 0;
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    vb6_UCSaved saved;
    if (r) vb6_uc_push(r, &saved);
    ok = pd->setref(inst, inV) ? 1 : 0;
    if (r) vb6_uc_pop(&saved);
    return ok;
}

// Fix <vbeclipse> rev21: UserControl **自有 Public Sub 的按名桥**。见
// vb6forms_controls.h 里 vb6_UcMethodDesc 的说明 (为什么缺了它视图窗体停在 0x0)。
// 与 props 桥同一套定位: 先按实例找 rec, 找不到再按宿主 HWND 找 —— 两种形态的
// 调用点都有 (原生 vb6_cls_X* 与被 VB6 包一层的 Variant)。
// ⚠ 形参实参是 **vb6_VARIANT** 数组, 而 cgen 发的 thunk 按 VB6 声明类型拆箱;
//   引擎只负责"按名 + 按实例"路由与**实参个数核对** (Optional 缺省要能对上)。
int32_t vb6_UC_OwnMethodCall(void* obj, const wchar_t* name, int32_t argc,
                             const void* argv[], void* outRet) {
    void* inst = NULL;
    if (!obj || !name) return 0;
    vb6_UCRec* r = vb6_uc_findByInstance(obj);
    if (!r) r = vb6_uc_findByHwnd(obj);
    if (!r || !r->desc || !r->desc->methods || r->desc->methodCount <= 0) return 0;
    for (int32_t i = 0; i < r->desc->methodCount; i++) {
        const vb6_UcMethodDesc* md = &r->desc->methods[i];
        if (!md->name || !md->fn || _wcsicmp(md->name, name) != 0) continue;
        /* 第 12 层留档 (探针已跑完并撤除; **下面三段是已被实测排除的假设, 别再走回头路**):
         *
         *   症状: frmViewProperties / frmViewTasks 停在 0x0。
         *   硬数据: 经本方法桥(`vb6_ComCall` 晚绑定)的 ShowView 恰好 5 次, id 依次
         *   **空 / Views / Help / Diagnose / Events**; frmMain.frm:404-434 配的
         *   ActiveViewId 是 Perspectives / Help / Tasks / ToolBox —— 只有 Help 对上。
         *
         *   ❌ 已排除① `List.cls` 的 Add/Count 口径: 把**原版** List.cls / Folder.cls /
         *      Rectangle.cls 拷进夹具跑 C3, `Contains=True` / `Item(0..2)=Events/Tasks/
         *      Diagnose` / `ActiveViewId` 读回 `Tasks` —— **全对**(夹具在
         *      C:\Users\Administrator\vbework\redim_probe\)。
         *   ❌ 已排除② `ReDim Preserve` 缩小语义: 微软官方文档明说「把数组做得比原本更小,
         *      被删除的元素中的数据将会丢失」⇒ **真缩小**, 我们
         *      `vb6_SafeArrayReDimPreserve1D_T` 的无条件缩小**本来就是对的**。
         *      (曾误以为是"恒等", 别再改。)
         *   ❌ 已排除③ COM 装箱往返: `vb6_ComObject_FromInstance` / `GetInstance`
         *      同一实例(C3_IV_TRACE 下 REJECT=0), 存回取回 ActiveViewId 一致。
         *
         *   ⇒ 剩下的唯一事实: `vb6_Folder_prop_get_ActiveViewId(Folder)` 在
         *   `CreateFolder`(`ucPerspective.ctl:1776`)被调时, 返回的不是配置里写的值。
         *   而该getter 只有两条路能换值: `Views.Contains` 不中 → 清空 → 回落
         *   `Views.Item(0)`。既然 ① 已证明 List/Folder 逻辑本身正确, 那就只剩一种可能:
         *   **传进去的 `Folder` 指针不是 frmMain 配的那个实例** ——
         *   即 `CreateFolder(ByRef Folder As Folder)` 的实参绑定错了。
         *   下一步探针: 在 `vb6_ucPerspective_CreateFolder` 入口打 `*Folder`
         *   (指针 + `m_FolderId` + `m_ActiveViewId`), 与 `Perspective.m_Folders`
         *   里各 Folder 的同一组值对照, 即可定位是"哪个实例被换掉了"。*/
        /* 账 (UC 方法桥 Optional 缺省刀): 晚绑定调用点拿不到形参表 ——
           PD 冒烟的 `For Each eControl In Form.Controls: eControl.UpdateAgainstCurrentTheme
           hostFormhWnd` 只发 1 个实参, 而 pdCanvas.ctl 声明的是
             `UpdateAgainstCurrentTheme(Optional ByVal hostFormhWnd As Long = 0,
                                        Optional ByVal forceRefresh As Boolean = False)`
           (md->argc=2); `cmdFile(i).AssignTooltip "…"` 同理对 pdButton.ctl 的三参声明
           (两个 Optional) 只发 1~2 个。VB6 允许省略尾部 Optional; cgen 的早期绑定
           调用点会补默认值 + `_has_`=0, 而这一站以前按 `md->argc == argc` 硬比 ⇒
           一律不命中 ⇒ 438 (FormMain_Load 被吞)。
           这里替晚绑定补同一件事: 缺的尾部位置填 Empty Variant 交给 thunk,
           **argc 保持原值** —— thunk 用 `(argc > i)` 生成 `_has_` 标记, 被省略的位
           在原生函数体里落回声明缺省值 (cgen_decl_proc.cpp 的
           `if (!_has_X) X = <default>;`)。实参比声明多仍不猜, 交回调用方。 */
        if (argc > md->argc) return 0;
        const void* argvCall[8];
        vb6_VARIANT  padVals[8];
        if (argc < md->argc) {
            if (md->argc > 8) return 0;
            for (int32_t pi = 0; pi < md->argc; pi++) {
                if (pi < argc && argv) {
                    argvCall[pi] = argv[pi];
                } else {
                    vb6_ho_setVariantEmpty(&padVals[pi]);
                    argvCall[pi] = &padVals[pi];
                }
            }
            argv = argvCall;
        }
        /* 账 #178: **容器→控件的每一次进入都必须先把该控件的宿主上下文换进来。**
         * VB6 里控件代码不知道自己是被谁调的: UserControl.ScaleMode / .ScaleWidth /
         * .hDC / .Font / TextWidth 这些宿主成员读的是"当前控件"的状态。本文件里
         * 换入的时机原先只有四类 (窗口消息 paint/mouse/show/size、HostCreate 的
         * init/props、Refresh、composite dump) —— 从容器里直接调控件的公共成员/属性
         * 走的是下面这两个桥, 谁都没换 ⇒ 控件代码读到的是进程级残值。
         * 实测 (tests/ve_units, 两枚同尺寸 UC 只差 ScaleMode):
         *   控件自己的 Initialize 里  I-MODE=1 I-TW=600   (缇, 对)
         *   容器里调 uTw.TW("MMMM")   tw=40               (像素, 因为 ScaleMode 残值 0)
         * 同一段代码两个答案 ⇒ 口径必须收在这里, 而不是让每个控件自己按实例取
         * (rev20 给 ScaleWidth 补的 vb6_UC_ScaleWidthOf(me) 就是被这个坑逼出来的
         * 点状绕法; 换入之后那条路仍然有效, 两者读的是同一个 rec)。*/
        vb6_UCSaved saved178;
        vb6_uc_push(r, &saved178);
        int32_t hit178 = md->fn(r->me, argc, argv, outRet) ? 1 : 0;
        vb6_uc_pop(&saved178);
        return hit178;
    }
    return 0;
}

// ---- 设计器子控件: .ctl 设计面上的 TextBox → 每实例一个真实 EDIT 子窗口 ----
static void vb6_UC_ApplyDesignEditFontAndOwner(HWND edit, HWND parent) {
    vb6_UC_ApplyFontToWindow(edit, NULL);
    vb6_GeomOwnerStamp(edit, parent);
}

void* vb6_UC_CreateDesignEditEx(int32_t left, int32_t top, int32_t width, int32_t height,
                                int32_t multiline, int32_t scrollbars, int32_t borderStyle,
                                int32_t alignment, int32_t locked, int32_t enabled) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    /* VB6 TextBox 设计期风格: MultiLine / ScrollBars / BorderStyle / Alignment 都是
       建窗时就要带的 EDIT 风格位 —— 事后改不了 ES_MULTILINE。此前一律单行无边框，
       vkTextBox 的多行正文因此只显示首行并被右边界裁掉。 */
    DWORD st = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
    if (borderStyle != 0) st |= WS_BORDER;
    if (multiline) {
        st |= ES_MULTILINE | ES_WANTRETURN;
        if (scrollbars == 1) {            /* vbHorizontal */
            st |= WS_HSCROLL | ES_AUTOHSCROLL;
        } else if (scrollbars == 2) {     /* vbVertical: 自动换行 */
            st |= WS_VSCROLL | ES_AUTOVSCROLL;
        } else if (scrollbars == 3) {     /* vbBoth */
            st |= WS_VSCROLL | WS_HSCROLL | ES_AUTOVSCROLL | ES_AUTOHSCROLL;
        } else {
            st |= ES_AUTOVSCROLL;
        }
    } else {
        st |= ES_AUTOHSCROLL;
    }
    if (locked) st |= ES_READONLY;
    if (alignment == 1) st |= ES_RIGHT;
    else if (alignment == 2) st |= ES_CENTER;
    HWND edit = CreateWindowExW(0, L"EDIT", L"", st,
                                vb6_TwipToX(left), vb6_TwipToY(top),
                                vb6_TwipToX(width), vb6_TwipToY(height),
                                parent, NULL, hInst, NULL);
    if (edit) {
        vb6_DeclZOrderNote((void*)edit);
        vb6_UC_ApplyDesignEditFontAndOwner(edit, parent);
        if (!enabled) EnableWindow(edit, FALSE);
    }
    return edit;
}

void* vb6_UC_CreateDesignEdit(int32_t left, int32_t top, int32_t width, int32_t height) {
    return vb6_UC_CreateDesignEditEx(left, top, width, height, 0, 0, 1, 0, 0, 1);
}

// ---- Fix <vbeclipse>: 设计器子控件 VB.PictureBox → 每实例一个 STATIC 子窗口 ----
// ucFolder 的 ViewArea 就是一个 PictureBox：视图窗体靠 `SetParent view.hWnd,
// ViewArea.hWnd` 挂到它里面。旧设计子控件循环只建 TextBox/Timer，ViewArea 恒 NULL
// → 视图无处可挂 → 停靠面板全空。WS_CLIPCHILDREN 让子窗体不被容器重绘覆盖。
void* vb6_UC_CreateDesignPicture(int32_t left, int32_t top, int32_t width, int32_t height) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND pic = CreateWindowExW(0, L"STATIC", L"",
                               WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS | SS_NOTIFY,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (pic) vb6_DeclZOrderNote((void*)pic);
    vb6_GeomOwnerStamp(pic, parent);        /* 账 #305 299 */
    { extern void vb6_InstallImageSubclass(void* hwnd); vb6_InstallImageSubclass(pic); }
    return pic;
}

// ---- Fix <vbeclipse> rev32: 设计器子控件里的 VB.Label / VB.Image ----
// ucTab.ctl 的设计面只有 imgIcon(VB.Image) + lblCaption(VB.Label), 而 ucHostInit
// 的发射循环只覆盖 TextBox/Timer/PictureBox/限定名 UC ⇒ 两个槽恒 NULL
// (实测: ucCaption/ucTabStrip/ucFolder 各有 1~3 个 CreateDesign*, ucTab = 0)
// ⇒ `ucTab.ToolTip` setter 里 `lblCaption.ToolTipText = …` 对 NULL 写属性
// ⇒ 0xC0000005, 崩在 ucTabStrip.Add 的 `.ToolTip = ToolTipText`。
// Label 走 SS_LEFT 静态文本; Image 走 SS_NOTIFY(与 Picture 同族, 便于子类化收鼠标)。
void* vb6_UC_CreateDesignLabel(int32_t left, int32_t top, int32_t width, int32_t height) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND lbl = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_LEFT,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (lbl) vb6_DeclZOrderNote((void*)lbl);
    vb6_GeomOwnerStamp(lbl, parent);        /* 账 #305 299 */
    return lbl;
}
void* vb6_UC_CreateDesignImage(int32_t left, int32_t top, int32_t width, int32_t height) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND img = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_NOTIFY,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (img) vb6_DeclZOrderNote((void*)img);
    vb6_GeomOwnerStamp(img, parent);        /* 账 #305 299 */
    return img;
}

// ---- 账 #305 第385刀: 设计器子控件 VB.ListBox → 每实例一个 LISTBOX 子窗口 ----
// ucHostInit 发射循环此前只覆盖 TextBox/Timer/PictureBox/Label/Image/ListView/工程内 UC, 没有
// ListBox 分支 ⇒ CheckBoxCombo.ctl 设计面上的 lstListCheckBox 槽恒 NULL, UC 宿主成空壳
// (CheckBoxCombo1/2 在 demo 里不显示)。形状与 .frm 那一路同口径 (vb6_CreateControl 建 LISTBOX),
// 只把 parent 换成当前 UC 宿主窗。WS_VISIBLE: VB6 ListBox 默认可见 (设计器没写 Visible=0 时)。
//
// 账 #305 第390刀: style/hidden 两个设计期属性。
//   style=1 (Checkbox) —— VB6 的"勾选"就是 LISTBOX 的 per-item selection (`Selected(i)`),
//     所以必须带 `LBS_MULTIPLESEL`, 否则 LB_SETSEL 只认一项, 多选状态根本存不住;
//   hidden=1 且 style=1 —— 这一枚注定被第389刀的下拉弹窗 SetParent 到弹窗宿主去当列表,
//     额外给 `LBS_OWNERDRAWFIXED|LBS_HASSTRINGS` 让宿主能画"勾选框 + 文本";
//     设计期可见的那种**不**加 owner-draw (UC 宿主收到 WM_DRAWITEM 没主人画 ⇒ 整块空白)。
// 条目高度由弹窗在显示时 LB_SETITEMHEIGHT 定 (owner-draw 的 WM_MEASUREITEM 早在建窗时
// 就发给 UC 宿主了, 那时没人管)。
void* vb6_UC_CreateDesignListBox(int32_t left, int32_t top, int32_t width, int32_t height,
                                 int32_t style, int32_t hidden) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    DWORD dwStyle = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_BORDER | WS_VSCROLL | LBS_NOTIFY;
    if (!parent) return NULL;
    if (style == 1) {
        dwStyle |= LBS_MULTIPLESEL;
        if (hidden) dwStyle |= LBS_OWNERDRAWFIXED | LBS_HASSTRINGS;
    }
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND lst = CreateWindowExW(0, L"LISTBOX", L"",
                               dwStyle,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (lst) {
        vb6_DeclZOrderNote((void*)lst);
        vb6_UC_ApplyFontToWindow(lst, NULL);   /* 与 Edit 同: 字体问宿主, 别自造 SimSun */
        vb6_GeomOwnerStamp(lst, parent);        /* 账 #305 299 */
    }
    return lst;
}

// ---- 账 §11.299: 设计器子控件 MSComctlLib.ListView → 每实例一个 SysListView32 ----
// 病根: `ucHostInit` 的发射循环只覆盖 TextBox/Timer/PictureBox/Label/Image/工程内 UC,
// **ListView 一类压根没有分支** ⇒ `.ctl` 设计面上 authored 的 `lv`/`lvFilter` 恒 NULL,
// 而 UC 代码把它们当已存在的控件用 (SetColumnHeaders → ColumnHeaders.Add、AddItem →
// ListItems.Add)。实测 filterList: 表格区一片空白, 数据一条不显示。
// 形状与 `.frm` 那一路 (`vb6_CreateControl` 建窗 + `vb6_ListView_Init` 灌设计期属性)
// 同口径, 只把 parent 换成当前 UC 宿主窗。
extern void vb6_ListView_Init(void* hwnd, int32_t view, int32_t gridLines, int32_t fullRowSelect,
                              int32_t multiSelect, int32_t checkBoxes, int32_t hideHeaders,
                              int32_t allowColReorder, int32_t labelEdit);
void* vb6_UC_CreateDesignListView(int32_t left, int32_t top, int32_t width, int32_t height,
                                 int32_t view, int32_t gridLines, int32_t fullRowSelect,
                                 int32_t multiSelect, int32_t checkBoxes, int32_t hideHeaders,
                                 int32_t allowColReorder, int32_t labelEdit) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    // View: 0=Icon 1=SmallIcon 2=List 3=Report (与 .frm 的 View 属性同号)。
    DWORD style = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | LVS_SHOWSELALWAYS;
    if (view == 1)      style |= LVS_SMALLICON;
    else if (view == 2) style |= LVS_LIST;
    else if (view == 3) style |= LVS_REPORT;
    else                style |= LVS_ICON;
    HWND lv = CreateWindowExW(WS_EX_CLIENTEDGE, L"SysListView32", L"", style,
                              vb6_TwipToX(left), vb6_TwipToY(top),
                              vb6_TwipToX(width), vb6_TwipToY(height),
                              parent, NULL, hInst, NULL);
    if (!lv) return NULL;
    vb6_DeclZOrderNote((void*)lv);
    vb6_GeomOwnerStamp(lv, parent);         /* 账 #305 299 */
    vb6_UC_ApplyFontToWindow(lv, NULL);     /* 与设计面 EDIT 同一处字体主人 */
    vb6_ListView_Init((void*)lv, view, gridLines, fullRowSelect, multiSelect,
                      checkBoxes, hideHeaders, allowColReorder, labelEdit);
    return lv;
}

// ---- Fix <vbeclipse>: 设计器子控件里"工程内 UserControl" → 每实例一个宿主子窗口 ----
// ucFolder 的 ViewTabs(ucTabStrip)/ViewCaption(ucCaption) 是**另一个 UserControl**。
// 复用 Controls.Add 走的 vb6_UC_HostCreate (它自带 push/pop 宿主上下文, 可安全递归)。
// typeName 不是已登记 UC (如第三方 OCX 子控件) 时 findDesc 返回 NULL → 本函数返回
// NULL, 与"从没建"一致, 不会更糟。parent = 当前 UC 的宿主窗口。
// 与 frmMain 里的工程 UC 子控件同一口径: HostCreate 后必须 ActivateHost，否则
// pendingActivate 永不清、r->ready 恒 false —— 子 UC 的鼠标消息全部被 uc_host_window
// 的鼠标分支 (`if (!r->ready) break`) 丢掉（SnowCalcBox 里 cmdDrop 点不开计算器）。
void vb6_UC_ActivateHost(void* hwnd);
void* vb6_UC_CreateDesignUserControl(const char* typeName, const char* ctrlName,
                                     int32_t left, int32_t top, int32_t width, int32_t height) {
    HWND parent = (HWND)vb6_UserControl_hWnd;
    if (!parent || !typeName) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    void* hw = vb6_UC_HostCreate(typeName, left, top, width, height, parent, hInst, ctrlName, -1);
    /* 账 #305 第299刀: HostCreate 里那一戳按 `.frm` 口径跳过了 UC 宿主层, 而**这一路**是
       `.ctl` 设计面 (ucFolder 的 ViewTabs = ucTabStrip authored 在 ucFolder 自己身上),
       authored 容器就是 parent ⇒ 按精确容器覆盖回来。后写的那一戳赢。 */
    vb6_GeomOwnerStamp(hw, parent);
    if (hw) vb6_UC_ActivateHost(hw);
    return hw;
}

// 账 (PD 冒烟 2026-12-08, run 47927301050): **容器子控件内再嵌的工程 UC**。
// `pdNavigator.pnlAnimation`(pdContainer) 里的 btnPlay/sldFrame、`pdCanvas.pnlNoImages`
// 里的 lblTitle/cmdStart/… 都是孙辈设计子控件 —— 它们归属的是**容器**，不是当前
// UserControl 宿主窗。父窗因此不能再用 vb6_UserControl_hWnd，必须显式传入容器槽
// (cgen 从 ucHostInit 的递归里带上)。其余语义与 vb6_UC_CreateDesignUserControl 一致。
// 缺这一条时句柄槽恒 NULL: `pdNavigator.ctl:436 sldFrame.UpdateAgainstCurrentTheme`
// → vb6_UC_InstanceOf(NULL) → 方法体读 NULL+0x9c，0xC0000005。
void* vb6_UC_CreateDesignUserControlIn(const char* typeName, const char* ctrlName,
                                       int32_t left, int32_t top, int32_t width, int32_t height,
                                       void* parentHwnd) {
    HWND parent = (HWND)parentHwnd;
    if (!parent || !typeName) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    void* hw = vb6_UC_HostCreate(typeName, left, top, width, height, parent, hInst, ctrlName, -1);
    vb6_GeomOwnerStamp(hw, parent);
    if (hw) vb6_UC_ActivateHost(hw);
    return hw;
}

// 控件数组版 (btnPlay/lblTitle/cmdStart 这类 Index 0..n 的孙辈):
// .frm 路把名字拼成 "<name>_<idx>" 并带 index 交给 HostCreate，这里同口径。
void* vb6_UC_CreateDesignUserControlInIdx(const char* typeName, const char* ctrlName,
                                          int32_t left, int32_t top, int32_t width, int32_t height,
                                          void* parentHwnd, int32_t index) {
    HWND parent = (HWND)parentHwnd;
    if (!parent || !typeName) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    void* hw = vb6_UC_HostCreate(typeName, left, top, width, height, parent, hInst, ctrlName, index);
    vb6_GeomOwnerStamp(hw, parent);
    if (hw) vb6_UC_ActivateHost(hw);
    return hw;
}
// 容器子控件 (PictureBox/Frame 等) 内再嵌的标准子控件: 父窗由调用方给, 坐标仍是
// 相对父容器的缇 (与 .ctl 设计器一致的坐标系)。
void* vb6_UC_CreateDesignEditIn(int32_t left, int32_t top, int32_t width, int32_t height,
                                void* parentHwnd, int32_t multiline, int32_t locked) {
    HWND parent = parentHwnd ? (HWND)parentHwnd : (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    /* 多行编辑框不能带 ES_AUTOHSCROLL: 带它 Windows 会关闭自动换行并改成
     * 横向滚动 (995 字的长段只显示首行前 22 字, 其余被裁到窗口外)。 */
    DWORD st = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
    if (multiline) st |= ES_MULTILINE | ES_AUTOVSCROLL | ES_WANTRETURN;
    else st |= ES_AUTOHSCROLL;
    if (locked) st |= ES_READONLY;
    HWND edit = CreateWindowExW(0, L"EDIT", L"", st,
                                vb6_TwipToX(left), vb6_TwipToY(top),
                                vb6_TwipToX(width), vb6_TwipToY(height),
                                parent, NULL, hInst, NULL);
    if (edit) {
        vb6_DeclZOrderNote((void*)edit);
        vb6_UC_ApplyDesignEditFontAndOwner(edit, parent);
    }
    return edit;
}

void* vb6_UC_CreateDesignPictureIn(int32_t left, int32_t top, int32_t width, int32_t height,
                                   void* parentHwnd) {
    HWND parent = parentHwnd ? (HWND)parentHwnd : (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND pic = CreateWindowExW(0, L"STATIC", L"",
                               WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN | WS_CLIPSIBLINGS | SS_NOTIFY,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (pic) vb6_DeclZOrderNote((void*)pic);
    vb6_GeomOwnerStamp(pic, parent);
    /* PictureBox 也是 STATIC 窗口类, 同时是容器: 必须装 Image 子类, 否则
     * 子 Label/只读 Edit 的 WM_CTLCOLOR* 落到 DefWindowProc, 标签不绘制 /
     * 只读编辑框变灰底。 */
    { extern void vb6_InstallImageSubclass(void* hwnd); vb6_InstallImageSubclass(pic); }
    return pic;
}

void* vb6_UC_CreateDesignLabelIn(int32_t left, int32_t top, int32_t width, int32_t height,
                                 void* parentHwnd, int32_t alignment, int32_t autosize) {
    HWND parent = parentHwnd ? (HWND)parentHwnd : (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    DWORD st = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
    if (alignment == 2) st |= SS_CENTER;
    else if (alignment == 1) st |= SS_RIGHT;
    else st |= SS_LEFT;
    HWND lbl = CreateWindowExW(0, L"STATIC", L"", st,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (lbl) vb6_DeclZOrderNote((void*)lbl);
    vb6_GeomOwnerStamp(lbl, parent);
    vb6_UC_ApplyFontToWindow(lbl, NULL);
    if (autosize) SetPropW(lbl, L"VB6_AutoSize", (HANDLE)1);
    return lbl;
}

void* vb6_UC_CreateDesignImageIn(int32_t left, int32_t top, int32_t width, int32_t height,
                                 void* parentHwnd) {
    HWND parent = parentHwnd ? (HWND)parentHwnd : (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    HWND img = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | SS_NOTIFY,
                               vb6_TwipToX(left), vb6_TwipToY(top),
                               vb6_TwipToX(width), vb6_TwipToY(height),
                               parent, NULL, hInst, NULL);
    if (img) vb6_DeclZOrderNote((void*)img);
    vb6_GeomOwnerStamp(img, parent);
    return img;
}

void* vb6_UC_CreateDesignComboIn(int32_t left, int32_t top, int32_t width, int32_t height,
                                 void* parentHwnd, int32_t style) {
    HWND parent = parentHwnd ? (HWND)parentHwnd : (HWND)vb6_UserControl_hWnd;
    if (!parent) return NULL;
    HINSTANCE hInst = (HINSTANCE)GetWindowLongPtrW(parent, GWLP_HINSTANCE);
    DWORD st = WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS | WS_TABSTOP | WS_VSCROLL;
    if (style == 2) st |= CBS_DROPDOWNLIST;
    else if (style == 1) st |= CBS_SIMPLE;
    else st |= CBS_DROPDOWN;
    HWND cb = CreateWindowExW(0, L"COMBOBOX", L"", st,
                              vb6_TwipToX(left), vb6_TwipToY(top),
                              vb6_TwipToX(width), vb6_TwipToY(height),
                              parent, NULL, hInst, NULL);
    if (cb) {
        vb6_DeclZOrderNote((void*)cb);
        vb6_UC_ApplyFontToWindow(cb, NULL);
        vb6_GeomOwnerStamp(cb, parent);
    }
    return cb;
}

// 隐藏窗口 + 真实 SetTimer; WM_TIMER 时按 VB6_TimerEnabled/Interval 属性决定
// 是否回调 (vb6_SetTimerEnabled/Interval 已把这些值写进窗口属性)。
// 这让 czUI 的 toggle 滑动动画 / 全屏自动隐藏标题栏真正运转起来。
int vb6_uc_timersStarted = 0;  // czUI fix: 消息循环启动后设计器 Timer 才触发

static LRESULT CALLBACK vb6_uc_timerProc(HWND h, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WM_TIMER) {
        void (*cb)(void*) = (void (*)(void*))GetPropW(h, L"VB6_TimerCb");
        void* ctx = GetPropW(h, L"VB6_TimerCtx");
        if (!cb) return 0;
        if (!vb6_uc_timersStarted) return 0;
        if (getenv("C3_NO_TIMER_CB")) return 0;  /* bisect */
        if (!vb6_GetTimerEnabled(h)) return 0;
        // Interval 属性变化时重设 SetTimer 周期
        INT_PTR want = (INT_PTR)vb6_GetTimerInterval(h);
        INT_PTR cur = (INT_PTR)GetPropW(h, L"VB6_TimerCur");
        if (want > 0 && want != cur) {
            SetTimer(h, 1, (UINT)want, NULL);
            SetPropW(h, L"VB6_TimerCur", (HANDLE)want);
        }
        // czUI fix: 回调前换入归属实例的宿主上下文 (tmrTrack_Timer 读
        // ScaleWidth/hWnd 等按当前实例; 全局句柄已被最后创建的实例覆盖)
        vb6_UCRec* rec = NULL;
        for (int i = 0; i < vb6_ucRecCount; i++) {
            if (vb6_ucRecs[i].me == ctx) { rec = &vb6_ucRecs[i]; break; }
        }
        if (rec && !rec->ready) return 0;
        if (rec) {
            vb6_UCSaved saved;
            vb6_uc_push(rec, &saved);
            // czUI fix: 非 WM_PAINT 路径没有 DC, RedrawControl 的
            // GdipCreateFromHDC(NULL) 会静默失败 (开关动画不动的根因) —
            // push 已把 rec->hdc 拷进全局 vb6_UserControl_hDC, 这里直接
            // 用 GetDC 覆盖全局, pop 时恢复旧值
            vb6_UserControl_hDC = NULL;
            cb(ctx);
            vb6_uc_pop(&saved);
            InvalidateRect(rec->hwnd, NULL, FALSE);
            UpdateWindow(rec->hwnd);
        } else {
            cb(ctx);
        }
        return 0;
    }
    return DefWindowProcW(h, msg, wp, lp);
}

// czUI fix: 设计器子控件槽位 — 按当前 UC 上下文存取, 替代被多实例共享的
// 全局句柄变量 (11 个实例只有最后一个的 timer/textbox 生效的根因)。
// 用法: cgen 把设计器子控件句柄变量 emit 成
//   #define vb6_hwnd_txtEmbed (*vb6_UC_DesignSlotOf(me, "txtEmbed"))
// 无上下文时指向孤儿槽 (NULL), 行为与旧全局一致。
//
// Fix VbEclipse: 原签名只吃 name, 依赖全局 vb6_ucCurrent。但 cgen 生成的
// UC 实例方法 (vb6_ucFolder_AddView 等) 绝大多数是**直接 C 调用**, 由外部
// 模块 (ucPerspective.CreateFolder) 在任意上下文里发起 —— 此时 vb6_ucCurrent
// 已被 pop 成 NULL ⇒ 槽位退化成共享 orphan 槽 (实测恒为 NULL) ⇒
// SetParent(view, NULL) 落空, 视图窗体留在桌面顶层, 停靠面板一片空白。
// 拆成两个入口: Of(inst) 按实例定位 (方法体内有 me, 可靠), 无 inst 的
// 旧入口保留给事件回调等确实只有 hwnd 上下文的场景。
static void** vb6_uc_designSlotIn(vb6_UCRec* r, const char* name) {
    for (int i = 0; i < r->designCount; i++) {
        if (strcmp(r->design[i].name, name) == 0)
            return &r->design[i].value;
    }
    if (r->designCount < VB6_UC_DESIGN_SLOTS) {
        Vb6UcDesignSlot* sl = &r->design[r->designCount++];
        snprintf(sl->name, sizeof(sl->name), "%s", name);
        sl->value = NULL;
        return &sl->value;
    }
    return NULL;   // 槽位耗尽
}

void** vb6_UC_DesignSlotOf(void* inst, const char* name) {
    static void* orphan = NULL;
    vb6_UCRec* r = inst ? vb6_uc_findByInstance(inst) : NULL;
    // 回退到窗口上下文: 事件回调/设计期路径只拿得到 hwnd, 或 inst 尚未登记
    // (HostCreate 里 desc->init(r->me) 之前 rec->me 才刚赋值, 见 uc_host_create.inc)。
    if (!r) r = vb6_ucCurrent;
    if (!r) return &orphan;
    void** slot = vb6_uc_designSlotIn(r, name);
    /* 账 §56.67e 诊断: 槽名→值→值那枚宿主记录的类型, 只在 C3_UC_SLOT_TRACE 开着时写,
     * 且只盯 "lblMessages" 这一类点名 (量小, 不拖慢启动)。用于「lblMessages 的槽里
     * 为什么是一枚 pdScrollBar」这类问题取证。 */
    if (name && strcmp(name, "lblMessages") == 0 && getenv("C3_UC_SLOT_TRACE")) {
        void* v = slot ? *slot : NULL;
        vb6_UCRec* vr = v ? vb6_uc_findByHwnd(v) : NULL;
        FILE* f = fopen(getenv("C3_UC_SLOT_TRACE"), "a");
        if (f) {
            fprintf(f, "%lu slotof name=%s rec=%s recme=%p value=%p owner=%s ownerme=%p\n",
                    (unsigned long)GetTickCount(), name,
                    r->desc && r->desc->typeName ? r->desc->typeName : "?",
                    r->me, v,
                    (vr && vr->desc && vr->desc->typeName) ? vr->desc->typeName : "-",
                    vr ? vr->me : NULL);
            fclose(f);
        }
    }
    return slot ? slot : &orphan;
}

/* 逐实例 UC 设计面子控件数组 (cgen 把 .ctl 内的 `vb6_arr_<name>` 宏定义为
   `(*vb6_UC_CtrlArrOf(me, "<name>"))`) — 无上下文时退到共享 orphan，与旧全局等价。 */
vb6_CtrlArr* vb6_UC_CtrlArrOf(void* inst, const char* name) {
    static vb6_CtrlArr orphan;
    static int orphanReady = 0;
    if (!orphanReady) { vb6_CtrlArr_Init(&orphan); orphanReady = 1; }
    if (!inst || !name) return &orphan;
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    if (!r) r = vb6_ucCurrent;
    if (!r) return &orphan;
    for (int32_t i = 0; i < r->ctrlArrCount; i++) {
        if (strcmp(r->ctrlArrs[i].name, name) == 0 && r->ctrlArrs[i].arr)
            return r->ctrlArrs[i].arr;
    }
    if (r->ctrlArrCount < VB6_UC_CTRLARRS) {
        vb6_CtrlArr* a = (vb6_CtrlArr*)calloc(1, sizeof(vb6_CtrlArr));
        if (!a) return &orphan;
        vb6_CtrlArr_Init(a);
        Vb6UcCtrlArrSlot* s = &r->ctrlArrs[r->ctrlArrCount++];
        snprintf(s->name, sizeof(s->name), "%s", name);
        s->arr = a;
        return a;
    }
    return &orphan;
}

// Fix <vbeclipse> rev22: 给定一个**设计期子控件窗口**, 反查它属于哪个 UC 实例 +
// 它在设计期槽位里的名字。vb6_ControlMove 改完尺寸后用它决定要不要触发
// `<Ctrl>_Resize` 事件 (VB6 语义: 该控件尺寸变化 ⇒ 其 Resize 事件跑一次)。
// 线性扫 rec 表 —— UC 实例数个位数, 且只在 Move 之后调用, 不在热路径。
// ⚠ 必须要求槽位里的窗口**就是** hwnd: 同一 UC 里可能有多个 HWND, 而 VB6 的事件
//   只认"那个被改了尺寸的控件", 不能凭"同属一个 UC"就全体触发。
int32_t vb6_UC_DesignCtrlOwner(const void* hwnd, void** outInst, const char** outName) {
    if (!hwnd) return 0;
    for (int32_t i = 0; i < vb6_ucRecCount; i++) {
        vb6_UCRec* r = &vb6_ucRecs[i];
        for (int j = 0; j < r->designCount; j++) {
            if (r->design[j].value == (void*)hwnd) {
                if (outInst) *outInst = r->me;
                if (outName) *outName = r->design[j].name;
                return 1;
            }
        }
    }
    return 0;
}

/* 账 #305 第299刀: 「这枚窗口 authored 在哪一层容器」在**创建期**就戳在窗口上。
   第297刀把「哪一窗算容器」收成一位主人, 但那位主人只能凭运行时现问 (名册 / GetParent)。
   第298刀的混合尺 (411 raw : 19 conv) 证明「档」随 authored 的那一层容器走, 而两族的
   authored 容器不同:
     - .frm 的孩子 authored 在**窗体**, 运行期却被 UC 内部搬进 band (CoolBar.ctl:3632
       `SetParent .hWndChild, UserControl.hWnd`) => 现问 GetParent 交出的是那枚 UC 宿主
       => 窗体那一档的缇被当像素摆 (296 那发的 3672x324);
     - .ctl 设计面的孩子 authored 在**那枚 UC** => 必须答 UC 自己声明的像素档。
   这句话创建期**本来就知道** (形参 hParent / 那四枚 CreateDesign* 里的 parent), 所以把它
   留住: 一处戳、一处问, 两族各有自己的答案, 也不靠名册那张 8 格的表 (语料实测 41 份 .ctl
   的顶层设计孩子 > 8 => 名册本身就装不下, 溢出那几枚静默落回现问)。
   [2026-12-08 补] UC 设计槽位表已按 PD 实测抬到 64 格 (见 vb6forms_uc_internal.h);
   这张 8 格表是另一件事 (容器归属名册), 仍按原样保留。
   只答「哪一窗算容器」, 不改「按哪种档」: 那一问仍在 vb6_ContainerScaleMode 里。
   顶层窗口 (窗体自己) 没有 authored 容器 => 不戳, 交回 297 那三条档。 */
void vb6_GeomOwnerStamp(void* hwndChild, void* hwndOwner) {
    if (!hwndChild || !hwndOwner) return;
    /* 值 = 裸 HWND。owner 为空时不写: SetPropW(…, 0) 等于删属性 (账 #107)。 */
    SetPropW((HWND)hwndChild, L"VB6_AuthoredOwner", (HANDLE)(INT_PTR)hwndOwner);
}

/* 账 #305 第299刀: `.frm` 那一路创建期的 hParent **不总是** authored 容器 —— 嵌进
   OCX 实例 Begin 块的孩子 (MainForm.frm:33 ImageCombo1 / :44 Command4 / :51 CheckBoxW1
   都在 `Begin ComCtlsDemo.CoolBar CoolBar1` 里面) 创建期拿到的父窗是那枚 UC 的宿主窗口,
   而它们的单位容器按 298 读④ 是**那扇窗体**: CoolBar.ctl 声明 `ScaleMode = 3 像素`,
   可它自己代码里 `ScaleX(.Left, vbPixels, vbTwips)` 之后才交给 band 排版, 参考那台
   每枚 band 实测 29 像素高 (孩子 20~24) ⇒ 孩子交回的 `.Height` 是缇。⇒ 戳之前先跳过
   UC 宿主那几层, 停在第一个**非 UC 宿主**的祖先上 (Frame/PictureBox/窗体都算停)。
   `.ctl` 设计面那一路不走这里: 那四枚 CreateDesign* 与 CreateDesignUserControl 按
   精确容器戳, 因为它们的孩子 authored 在那枚 UC 自己身上 (298 读⑤: Charts/Animation
   体内孩子必须拿像素档)。 */
void* vb6_GeomAuthoredOwner(void* hwndParent) {
    HWND h = (HWND)hwndParent;
    while (h) {
        vb6_UCRec* r = vb6_uc_findByHwnd(h);
        if (!r) break;                                  /* 不是 UC 宿主 ⇒ 就是 authored 那一层 */
        HWND up = (r->parent && IsWindow(r->parent)) ? (HWND)r->parent : GetParent(h);
        if (!up || up == h) break;                      /* 保险丝: 答不出上一层就停在本层 */
        h = up;
    }
    return (void*)h;
}


/* 账 #305 第二百九十七刀: 「这枚窗口的几何该按谁的 ScaleMode 折」收成一位主人。
   第296刀的读数 (C3_K296 埋点, 台账那一行有全表): 靶工程 15 秒 38 发摆位里,
   **同一枚窗口、同一发四档数**拿到过两种单位答案 —— ImageCombo1 的宿主一发 `cm=3`
   (父窗=CoolBar 的宿主, 它 .ctl 声明 ScaleMode=3 像素) 摆成 **3672x324**, 另一发 `cm=1`
   (父窗已是 ReBarWindow32 ⇒ 落回窗体档) 摆成 306x27。漂的不是换算, 是**父窗本身**:
   `CoolBar.ctl:3632` 自己就 `SetParent .hWndChild, UserControl.hWnd`, 而 band 落位后 OS 的
   rebar 又把它塞进 ReBarWindow32 ⇒ 同一份代码问「我是谁的容器」得到两扇窗。
   这一问收成一位主人, 三条档:
     · UC 实例的宿主窗口 ⇒ 交创建时记录的 `r->parent` (不随 SetParent 漂);
     · UC 的设计期子控件 ⇒ 交那位 UC 自己的宿主窗口 (`vb6_UC_DesignCtrlOwner` 那一张名册);
     · 剩下的 (窗体上的普通控件 / 顶层) ⇒ 维持 GetParent, 与改前逐字节等价。
   ⚠ 本刀只改「哪一窗」, 没改「哪种档」: 改前那发答 3 的照旧答 3 ⇒ 靶工程终态 69 行窗口
   没动 (改前/改后两台跑出的结构 CSV 逐字节同一份)。那条"同一份"经不起换编译器二进制:
   本刀之后只改注释重编一台, 就多出 6 格 ±1 像素的抖 (§B97 那一族) ⇒ 结构尺这一问的
   稳定读数是**筛掉 1 像素后那 10 格**, 改前/改后同一批同值。变化全在瞬态 —— band 里的
   控件多了一段 3672x324 的摆位, 收得住是因为 OS 的 rebar 自己按 band 矩形搬 hWndChild。
   瞬态行数 8→16 记在册。
   ⚠ 一条**没结案**的读数记下: 同一份 .ctl 那两发 Move 先把像素**显式折到缇**
   (`ScaleX(NMRBCS.RCChild.Left, vbPixels, vbTwips)`, CoolBar.ctl:3606 与 3749) 才交给 `.Move`,
   而 CoolBar 声明的是像素档 ⇒ 「Object/Extender 那一族的几何跟容器声明档走、还是恒缇」
   今天没有实测答案。这一问问的是「档」, 不在这一刀里改。
   ⚠ 这一位只答**单位**; 摆位的坐标空间 (ScreenToClient 那一头) 仍是现父窗, 不在这一问里。 */
void* vb6_UC_ContainerWindowOf(const void* hwnd) {
    if (!hwnd) return NULL;
    /* 账 #305 第299刀: 第一问 = 创建期戳下的那一枚 authored 容器 (那扇窗已销毁才落回现问)。
       这一问在先, 是因为名册那一条只覆盖 .ctl 设计面的孩子 (且只有 8 格), 而 .frm 的孩子被
       SetParent 搬进 band 之后 GetParent 会漂 —— 戳不会漂, 它记的就是 authored 那一句。 */
    {
        HWND ho = (HWND)(INT_PTR)GetPropW((HWND)hwnd, L"VB6_AuthoredOwner");
        if (ho && IsWindow(ho)) { return (void*)ho; }
    }
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    if (r) {
        if (r->parent && IsWindow(r->parent)) { return (void*)r->parent; }
        { HWND gp = (HWND)GetParent((HWND)hwnd); return (void*)gp; }
    }
    {
        void* inst = NULL;
        if (vb6_UC_DesignCtrlOwner(hwnd, &inst, NULL) && inst) {
            vb6_UCRec* o = vb6_uc_findByInstance(inst);
            if (o && o->hwnd && IsWindow(o->hwnd)) { return (void*)o->hwnd; }
        }
    }
    { HWND gp = (HWND)GetParent((HWND)hwnd); return (void*)gp; }
}

// Fix <vbeclipse> rev22: 在**正确**的宿主上下文里跑一次设计期子控件的 Resize 事件。
// 单独开这个口 (而不是让 vb6_forms_ctrl.c 自己 push/pop) 的原因: push/pop 要
// vb6_UCSaved 完整类型, 而把 vb6forms_uc_internal.h include 进 vb6forms_ctrl.c
// 会连带 vb6rtl.h, 三头在同一 TU 里对同一批宿主伪属性的可见性不同 ⇒ 实测直接
// segfault (0xC0000005)。saved 在本单元栈上分配, 天然满足"事件体里 Move 别的
// 控件会再进一层, 共享一块 saved 会被内层 pop 掉外层值"的隔离要求。
// 返回 1 = 事件跑了; 0 = 没跑 (无宿主上下文 / 不是设计期子控件 / 未 ready)。
//
// ⚠ 调用方 (vb6_ControlMove) 必须**已经**判过"不在 UC 上下文里" (vb6_ucCurrent
//   为空), 否则这里 push 会与外层 push 打架: 内层 pop 把 vb6_ucCurrent 恢复成
//   外层 push 前的值, 外层继续往下走就踩空。
int32_t vb6_UC_RunDesignResize(const void* hwnd) {
    void* inst = NULL;
    const char* ctrlName = NULL;
    if (!hwnd) return 0;
    if (!vb6_UC_DesignCtrlOwner(hwnd, &inst, &ctrlName)) return 0;
    if (!inst) return 0;                              // HostCreate 早期 me 还没赋值
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    // ready 之前不跑: HostCreate 里槽位是在 ready=1 之前填的 (uc_host_create.inc
    // :30 desc → :102 me → :106 ready), 那段窗口还带着设计期尺寸。
    if (!r || !r->ready || !r->desc || !r->desc->designResize) return 0;
    /* 重入防护靠"**同控件**"而不是"有没有 UC 上下文"。
     * ⚠ 别加 `if (vb6_ucCurrent) return 0` —— 那样等于永不触发:
     *   实测 (play78 --arch x86) WM_SIZE 处理尾部 vb6_ucCurrent 仍**非空**, 因为
     *   WM_SIZE 是 SetWindowPos 触发的同步 SendMessage, 它在 vb6_uc_pop 之前
     *   就跑完了。而 ViewArea_Resize 恰恰需要在这里被调。
     *   换句话说: "已在 UC 上下文里" 正是本调用点的**常态**, 不是异常。
     * 真正的风险是递归 (事件体 Move 别的控件 → 又发 WM_SIZE → 又调事件),
     * 那个由"同控件不重入 + 深度上限"两层挡住。*/
    static int inEvt = 0;
    static const void* inEvtHwnd = NULL;
    if (inEvt && inEvtHwnd == hwnd) return 0;          // 同控件重入 ⇒ 跳过
    if (inEvt >= 8) return 0;                          // 深度硬上限兜底
    vb6_UCSaved saved;
    const void* prevHwnd = inEvtHwnd;
    int prevIn = inEvt;
    inEvt++; inEvtHwnd = hwnd;
    vb6_uc_push(r, &saved);
    r->desc->designResize(inst, ctrlName);
    vb6_uc_pop(&saved);
    inEvt = prevIn; inEvtHwnd = prevHwnd;
    return 1;
}

// Fix <vbeclipse> rev23: 子控件 Resize 事件要**延到本轮布局收尾后**才跑。
//
// 探针实测 (play78 --arch x86): rev22 把触发挂在 WM_SIZE 尾部。ucFolder 收到 10 次
// WM_SIZE、设计期槽位齐全、`RunDesignResize` 在它身上跑了 30 次 —— 事件确实在跑。
// 但 `vb6_GetControlWidth(ViewArea)` 的读数是**三个阶段混在一起**: 同一 hwnd 先读到
// 1515 再读到 8505 (设计期), 另一个读到 6375 → 8505 → 9330。而 ViewArea 的**最终**
// 尺寸 (窗口树里的 583/253/778) 来自 ucFolder.ctl `UserControl_Resize` 内部那句
// `ViewArea.Move 20, 20, ScaleWidth-30, …` —— 它发生在**整串嵌套 Move 的末尾**。
// ⇒ 事件跑的时候 ViewArea 自己还没拿到最终尺寸, 于是 `ViewArea_Resize` 按当时读到的
//   宽度去 Move 视图窗体 (恒为设计期 8505), 视图窗体停0x0 / 超出容器。
//
// 为什么延后一轮能解决: `SetWindowPos`/`MoveWindow` 触发的 WM_SIZE 是**同步**
// SendMessage, 一整串嵌套 Move 全在同一个调用栈里跑完才返回; 延后触发要等**回到
// 消息循环**, 那时 ViewArea 已是最终尺寸。
//
// 实现: `SetTimer` 一轮即触发 (50ms 的定时器粒度在这里足够, 且不引新结构字段 ——
// rec 是**按值数组**不是指针数组, 加字段会让布局式初始化的跨边界契约再踩一次
// rev22 那个错位坑)。timer proc 里再调一次 `RunDesignResize`。
// Fix <vbeclipse> rev24: 按**子控件 HWND** 排队它所属 UC 的设计期 Resize 事件。
// vb6_ControlMove (vb6forms_ctrl.c) 调它 —— 那个单元不能 include 本头, 故走 extern。
//
// 为什么需要这一层 (宿主 WM_SIZE 那条链不够, 见 vb6forms_ctrl.c 的注释):
//   宿主窗口尺寸在启动后就不再变, 而子控件尺寸**一直在变** —— 变的是子控件自己,
//   它发自己的 WM_SIZE, 不会冒泡到宿主。所以触发点必须在"**该子控件**尺寸变了"。
int32_t vb6_UC_QueueDesignResizeForCtrl(const void* hwnd) {
    void* inst = NULL;
    const char* ctrlName = NULL;
    if (!hwnd) return 0;
    if (vb6_UC_DesignCtrlOwner(hwnd, &inst, &ctrlName) && inst)
        return vb6_UC_QueueDesignResize(inst);
    /* ⚠ Fix <vbeclipse> rev24: **宿主窗口自身**的 Move 也必须排队。
     *   停靠布局里 ucFolder 宿主是被 `l_ucFolder.Move 1, 1, ScaleWidth, ScaleHeight`
     *   (ucPerspective.c:2292/2322) 摆到最终尺寸的 —— 那一发走 host 分派 →
     *   vb6_ControlMove(宿主)。但**宿主自己不在任何 rec 的 design[] 里**
     *   (design[] 只装设计期子控件: ViewTabs/ViewArea/ViewCaption), 所以上面
     *   按 hwnd 反查必然落空。
     *   而它才是**第一因**: 宿主尺寸变 → 其 WM_SIZE → UserControl_Resize →
     *   `ViewArea.Move …` 把 ViewArea 摆到最终尺寸。排队的目的正是让
     *   `ViewArea_Resize` 在**这之后**再跑一次, 那时它读到的才是最终宽度。
     *   探针实测 (play78): 反查失败的恰好是 `569x441 → 320x309` / `138x291` /
     *   `101x...` 这些"把 ViewArea 摆到最终尺寸"那一族, 27 次全部 q=0。*/
    {
        vb6_UCRec* hr = vb6_uc_findByHwnd((HWND)hwnd);
        if (hr) return vb6_UC_QueueDesignResize(hr->me);
    }
    return 0;
}

int32_t vb6_UC_QueueDesignResize(const void* inst) {
    if (!inst) return 0;
    vb6_UCRec* r = vb6_uc_findByInstance(inst);
    if (!r || !r->hwnd || !IsWindow(r->hwnd)) return 0;
    /* ⚠ 为什么用 PostMessage 而不是 SetTimer: 宿主窗口过程里**没有 WM_TIMER 分支**
     * (uc_host_window.c 只处理 NCCREATE/SIZE/SHOWWINDOW/鼠标), DefWindowProc 对
     * WM_TIMER 不会替我们做事 —— 实测 drain 一次都没跑。改成 PostMessage 一个自定义
     * WM_APP, 由 vb6_uc_wndproc 里新增的 case 接住 (与 WM_SIZE 同一条链的思路)。
     *
     * 去重靠窗口属性而不是 rec 字段: rec 是**按值数组**, 加字段会再碰一次 rev22
     * 那个"跨边界布局式初始化的字段顺序"坑。窗口属性是 Win32 自带的关联存储。*/
    if (GetPropW(r->hwnd, VB6_UC_DR_PROP)) return 1;    // 已在队列里 ⇒ 不重复排
    if (!SetPropW(r->hwnd, VB6_UC_DR_PROP, (HANDLE)1)) return 0;
    if (!PostMessageW(r->hwnd, VB6_UC_DR_MSG, 0, 0)) {
        RemovePropW(r->hwnd, VB6_UC_DR_PROP);
        return 0;
    }
    return 1;
}

// WM_APP 消息的处理入口 (由 vb6_uc_wndproc 调用): 布局已收尾, 各设计期子控件尺寸已定。
void vb6_UC_DrainDesignResize(void* hwnd) {
    HWND h = (HWND)hwnd;
    if (!h) return;
    RemovePropW(h, VB6_UC_DR_PROP);                // 先清标志, 允许事件体再排新一轮
    vb6_UCRec* r = vb6_uc_findByHwnd(h);
    if (!r) return;
    for (int32_t i = 0; i < r->designCount; i++)
        if (r->design[i].value) vb6_UC_RunDesignResize(r->design[i].value);
}

void** vb6_UC_DesignSlot(const char* name) {
    return vb6_UC_DesignSlotOf(NULL, name);
}

// ============================================================
// Fix <vbeclipse> rev20: UserControl.ScaleWidth/ScaleHeight 按实例解析
// ------------------------------------------------------------
// 这两个属性在 RTL 里是**进程级全局** (vb6_UserControl_ScaleWidth, 由
// vb6_uc_push 写/ vb6_uc_pop 还原), 于是所有 UC 实例共享一份。
//
// 问题不在 push/pop 本身配对没错, 而在**有一整类调用根本不经过 push**:
// cgen 生成的 UC 实例方法之间是**裸 C 调用**, 不走宿主分派, 所以没有
// 谁替它换入上下文。实测 play78: `ucPerspective.c:518` 等 11 处直接
// `vb6_ucFolder_Refresh(l_ucFolder)`, 而 Refresh (ucFolder.ctl:382) 第一句
// 就是 `ViewArea_Resize` + `UserControl_Resize`, 后者全部按
// `ViewArea.Move 20, 20, ScaleWidth - 30, ScaleHeight - 30` 摆子控件 ——
// 读的是**全局**值。加上 `vb6_UC_Enter` 明确"有意不弹栈"(当前实例语义 =
// 最近进入者), 全局值就永久停在**最后进入的那个实例**上。
//
// 数值证据 (play78): ViewArea 收到的 Move 里 `W=8505` 反复出现,
// 8505 = 8535 - 30, 而 8535 tw = 569 px 恰是 **ucPerspective 的设计期
// 宽度**, 不是 ucFolder 的运行期宽度 ⇒ 跨实例串味, 子控件停在设计期尺寸。
//
// 为什么这里能按实例取值: cgen 在 .ctl 模块里为每个实例方法都发射了形参
// `me` (类实例指针), 且 vb6_uc_findByInstance(me) 就是该实例的 rec —— 与
// 同一个文件里 vb6_UC_DesignSlotOf(me, ...) 的做法一致 (那里也是靠 `me`
// 才正确, 修的是同一个"多实例共享"家族问题)。r->scaleWidth/Height 一律
// 存**像素** (HostCreate 的 vb6_TwipToX / WM_SIZE 的 LOWORD(lParam)),
// 对外按 .ctl 声明的 ScaleMode 交出 (账 #175; rev18 曾无条件按缇)。
//
// 回落: inst 为空 / 查不到 rec 时退回进程级全局, 保持单实例与设计期
// 路径 (vb6_UC_HostCreate 里的 InitProperties 等尚无 me 的场景) 的原行为。
int32_t vb6_UC_ScaleWidthOf(void* inst) {
    vb6_UCRec* r = inst ? vb6_uc_findByInstance(inst) : NULL;
    int32_t retSW = r ? (int32_t)vb6_ScalePxToUser((double)r->scaleWidth,
                                                   r->desc ? r->desc->scaleMode : 1, 0)
                      : vb6_UserControl_ScaleWidth;
    if (getenv("C3_UC_FG_TRACE")) {
        static int swN;
        if (r && r->desc && strcmp(r->desc->typeName, "vkFrame") == 0 && retSW < 100 && swN++ < 30)
            fprintf(stderr, "[UC-SW-LOW] type=%s inst=%p r=%p rw=%d mode=%d global=%d ret=%d tppx=%d tppy=%d\n",
                    (r && r->desc) ? r->desc->typeName : "?", inst, (void*)r,
                    r ? (int)r->scaleWidth : -1, (r && r->desc) ? (int)r->desc->scaleMode : -1,
                    (int)vb6_UserControl_ScaleWidth, (int)retSW,
                    (int)vb6_Screen_TwipsPerPixelX(), (int)vb6_Screen_TwipsPerPixelY());
    }
    return retSW;
}

int32_t vb6_UC_ScaleHeightOf(void* inst) {
    vb6_UCRec* r = inst ? vb6_uc_findByInstance(inst) : NULL;
    if (r) return (int32_t)vb6_ScalePxToUser((double)r->scaleHeight,
                                             r->desc ? r->desc->scaleMode : 1, 1);
    return vb6_UserControl_ScaleHeight;
}

// 账 #175: 该 HWND 是 UserControl 宿主 → 它 .ctl 声明的 ScaleMode; 否则 0
// (=不是 UC, 由 vb6_ContainerScaleMode 落回窗体的 ScaleMode)。
int32_t vb6_UC_WindowScaleMode(const void* hwnd) {
    if (!hwnd) return 0;
    vb6_UCRec* r = vb6_uc_findByHwnd(hwnd);
    if (!r || !r->desc) return 0;
    return r->desc->scaleMode;
}

/* 账 #177/#178: UserControl.TextWidth / .TextHeight 的**按实例**出口 —— 量出来的是
   设备像素, 折算用的必须是"这一枚控件"声明的 ScaleMode。
   为什么不能读进程级 vb6_UserControl_ScaleMode: 容器直接调控件的公共成员时
   (实测 tests/ve_units 里 frmUnits 调 uTw.TW("MMMM")) 走的是发码**直调**, 不经过
   本文件任何一个 push 点 ⇒ 全局是残值 0 ⇒ 同一句 UserControl.TextWidth 在控件自己的
   Initialize 里给 600 (缇)、被容器调时给 40 (像素)。rev20 给 ScaleWidth 补
   vb6_UC_ScaleWidthOf(me) 治的就是同一个坑, 这里照同一形状办。
   回落与 ScaleWidthOf 一致: 查不到 rec 时用进程级全局。 */
extern int32_t vb6_UC_MeasureTextPx(BSTR text, int wantWidth);

static int32_t vb6_uc_textMeasureOf(void* inst, BSTR text, int wantWidth) {
    vb6_UCRec* r = inst ? vb6_uc_findByInstance(inst) : NULL;
    int32_t px = vb6_UC_MeasureTextPx(text, wantWidth);
    int32_t mode = (r && r->desc) ? r->desc->scaleMode : vb6_UserControl_ScaleMode;
    return (int32_t)vb6_ScalePxToUser((double)px, mode, wantWidth ? 0 : 1);
}

int32_t vb6_UC_TextWidthOf(void* inst, BSTR text) {
    return vb6_uc_textMeasureOf(inst, text, 1);
}

int32_t vb6_UC_TextHeightOf(void* inst, BSTR text) {
    return vb6_uc_textMeasureOf(inst, text, 0);
}

void* vb6_UC_CreateDesignTimer(void (*cb)(void*), void* ctx) {
    static int clsRegistered = 0;
    if (!clsRegistered) {
        WNDCLASSW wc = {0};
        wc.lpfnWndProc = vb6_uc_timerProc;
        wc.hInstance = GetModuleHandleW(NULL);
        wc.lpszClassName = L"VB6_UC_DesignTimer";
        RegisterClassW(&wc);
        clsRegistered = 1;
    }
    // 消息专用窗口 (不显示), 定时器属性沿用 VB6_TimerEnabled/Interval
    HWND h = CreateWindowExW(0, L"VB6_UC_DesignTimer", L"", WS_OVERLAPPED,
                             0, 0, 0, 0, HWND_MESSAGE, NULL, GetModuleHandleW(NULL), NULL);
    if (!h) return NULL;
    SetPropW(h, L"VB6_TimerCb", (HANDLE)cb);
    SetPropW(h, L"VB6_TimerCtx", (HANDLE)ctx);
    SetTimer(h, 1, 50, NULL);   // 默认 50ms; Interval 属性变化时由 proc 重设
    return h;
}

#ifdef __cplusplus
} // extern "C"
#endif

/* b907: vkUserControlsXP 这类 .ctl 在 UserControl_Initialize 里用
 * CopyMemory(Ptr, ByVal ObjPtr(Me), 4) + vtable[489*4] 读出私有 WindowProc
 * 的函数指针，再在 mAsm 里拼一段原生 x86 thunk 调它自子类化宿主窗口。
 * 真 VB6 的 UserControl vtable[489] 就是该实例的 WindowProc；C3 实例没有
 * 这张表，所以 vb6_vtblStubFor 建桩时通过这里拿到本 desc 的原生
 * WindowProc 指针填进桩槽，thunk 调回来时再由桥接器换回真实 me。 */
void* vb6_UC_GetWindowProcFor(void* owner) {
    /* HostCreate 里 desc->init 跑在 vb6_ucRecCount++ 之前，此期间 findByInstance
     * 还扫不到当前记录 —— 用 vb6_ucCurrent (vb6_uc_push 已换入) 兜底。 */
    vb6_UCRec* r = (vb6_ucCurrent && vb6_ucCurrent->me == owner)
                       ? vb6_ucCurrent
                       : (owner ? vb6_uc_findByInstance(owner) : NULL);
    if (getenv("C3_HOOK_TRACE")) { fprintf(stderr, "[UCWP] owner=%p cur=%p curme=%p r=%p desc=%p wp=%p\n", owner, (void*)vb6_ucCurrent, vb6_ucCurrent?(void*)vb6_ucCurrent->me:NULL, (void*)r, r?(void*)r->desc:NULL, (r&&r->desc)?(void*)r->desc->windowProc:NULL); fflush(stderr); }
    if (r && r->desc && r->desc->windowProc) return (void*)(r->desc->windowProc);
    return NULL;
}

/* TimerProc 桥: 与 WindowProc 同源。Paul Caton 的 zb_AddressOf 在 C3 桩表里
 * 找到桥接器，由它换回真实 me 再调用 UC 的私有 TimerProc。 */
void* vb6_UC_GetTimerProcFor(void* owner) {
    vb6_UCRec* r = (vb6_ucCurrent && vb6_ucCurrent->me == owner)
                       ? vb6_ucCurrent
                       : (owner ? vb6_uc_findByInstance(owner) : NULL);
    if (r && r->desc && r->desc->timerProc) return (void*)(r->desc->timerProc);
    return NULL;
}

// ============================================================
// b983: UserControl.AsyncRead / CancelAsyncRead + AsyncProperty
// ============================================================
// VB6 的 UserControl.AsyncRead 在后台取 URL/本地文件，下载过程中触发
// UserControl_AsyncReadProgress(AsyncProp)，完成后触发 AsyncReadComplete(AsyncProp)。
// AsyncProp 是带 BytesRead/BytesMax/StatusCode/Status/PropertyName/Value/AsyncType
// 的 AsyncProperty 对象。这里用 worker 线程做 WinHTTP / 本地文件读取，完成状态写进
// request 后用 SetTimer(NULL, 0, ...) 排回创建请求的 UI 线程派发事件，避免工作线程碰
// VB 实例。AniGIF 的 RemoteLoadFailure 就是 AsyncReadProgress(StatusCode=0) → 
// CancelAsyncRead + RaiseEvent 这条链；以前 AsyncRead 是 no-op，所以永远不报错。

#define VB6_AR_MAX_BYTES (64 * 1024 * 1024)
#define VB6_AR_DISP_ASYNC_TYPE 1
#define VB6_AR_DISP_BYTES_MAX 2
#define VB6_AR_DISP_BYTES_READ 3
#define VB6_AR_DISP_PROPERTY_NAME 4
#define VB6_AR_DISP_STATUS 5
#define VB6_AR_DISP_STATUS_CODE 6
#define VB6_AR_DISP_VALUE 7

#ifndef WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3
#define WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3 0x00002000
#endif
#ifndef WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY
#define WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY 4
#endif

typedef struct Vb6ArWhApi {
    int inited;
    int ok;
    HMODULE mod;
    HINTERNET (WINAPI *Open)(LPCWSTR, DWORD, LPCWSTR, LPCWSTR, DWORD);
    HINTERNET (WINAPI *Connect)(HINTERNET, LPCWSTR, INTERNET_PORT, DWORD);
    HINTERNET (WINAPI *OpenRequest)(HINTERNET, LPCWSTR, LPCWSTR, LPCWSTR,
                                    LPCWSTR, LPCWSTR*, DWORD);
    BOOL (WINAPI *SendRequest)(HINTERNET, LPCWSTR, DWORD, LPVOID, DWORD, DWORD, DWORD_PTR);
    BOOL (WINAPI *ReceiveResponse)(HINTERNET, LPVOID);
    BOOL (WINAPI *QueryHeaders)(HINTERNET, DWORD, LPCWSTR, LPVOID, LPDWORD, LPDWORD);
    BOOL (WINAPI *QueryDataAvailable)(HINTERNET, LPDWORD);
    BOOL (WINAPI *ReadData)(HINTERNET, LPVOID, DWORD, LPDWORD);
    BOOL (WINAPI *SetOption)(HINTERNET, DWORD, LPVOID, DWORD);
    BOOL (WINAPI *SetTimeouts)(HINTERNET, int, int, int, int);
    BOOL (WINAPI *CloseHandle)(HINTERNET);
    BOOL (WINAPI *CrackUrl)(LPCWSTR, DWORD, DWORD, LPURL_COMPONENTS);
} Vb6ArWhApi;
static Vb6ArWhApi g_vb6ArWh;

static int vb6_ar_load_wh(void) {
    if (g_vb6ArWh.inited) return g_vb6ArWh.ok;
    g_vb6ArWh.inited = 1;
    HMODULE m = LoadLibraryW(L"winhttp.dll");
    if (!m) return 0;
    g_vb6ArWh.mod = m;
#define VB6_AR_WH_SYM(field, name) \
    do { g_vb6ArWh.field = (void*)GetProcAddress(m, name); if (!g_vb6ArWh.field) return 0; } while (0)
    VB6_AR_WH_SYM(Open, "WinHttpOpen");
    VB6_AR_WH_SYM(Connect, "WinHttpConnect");
    VB6_AR_WH_SYM(OpenRequest, "WinHttpOpenRequest");
    VB6_AR_WH_SYM(SendRequest, "WinHttpSendRequest");
    VB6_AR_WH_SYM(ReceiveResponse, "WinHttpReceiveResponse");
    VB6_AR_WH_SYM(QueryHeaders, "WinHttpQueryHeaders");
    VB6_AR_WH_SYM(QueryDataAvailable, "WinHttpQueryDataAvailable");
    VB6_AR_WH_SYM(ReadData, "WinHttpReadData");
    VB6_AR_WH_SYM(SetOption, "WinHttpSetOption");
    VB6_AR_WH_SYM(SetTimeouts, "WinHttpSetTimeouts");
    VB6_AR_WH_SYM(CloseHandle, "WinHttpCloseHandle");
    VB6_AR_WH_SYM(CrackUrl, "WinHttpCrackUrl");
#undef VB6_AR_WH_SYM
    g_vb6ArWh.ok = 1;
    return 1;
}

static wchar_t* vb6_ar_wcsdup(const wchar_t* s) {
    if (!s) s = L"";
    size_t n = wcslen(s) + 1;
    wchar_t* d = (wchar_t*)malloc(n * sizeof(wchar_t));
    if (d) memcpy(d, s, n * sizeof(wchar_t));
    return d;
}

// ---- AsyncProperty raw IDispatch ----
typedef struct Vb6AsyncProp {
    IDispatchVtbl* lpVtbl;
    LONG ref;
    int32_t asyncType;
    int32_t bytesRead;
    int32_t bytesMax;
    int32_t statusCode;
    BSTR propName;
    BSTR status;
    unsigned char* data;
    int32_t dataLen;
} Vb6AsyncProp;

static const IDispatchVtbl g_vb6AsyncPropVtbl;

static void vb6_ar_prop_free(Vb6AsyncProp* p) {
    if (!p) return;
    if (p->propName) SysFreeString(p->propName);
    if (p->status) SysFreeString(p->status);
    free(p->data);
    free(p);
}

static HRESULT STDMETHODCALLTYPE vb6_ar_prop_qi(IDispatch* This, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (!This) return E_NOINTERFACE;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = This;
        This->lpVtbl->AddRef(This);
        return S_OK;
    }
    return E_NOINTERFACE;
}

static ULONG STDMETHODCALLTYPE vb6_ar_prop_addref(IDispatch* This) {
    Vb6AsyncProp* p = (Vb6AsyncProp*)This;
    return p ? (ULONG)InterlockedIncrement(&p->ref) : 0;
}

static ULONG STDMETHODCALLTYPE vb6_ar_prop_release(IDispatch* This) {
    Vb6AsyncProp* p = (Vb6AsyncProp*)This;
    if (!p) return 0;
    LONG n = InterlockedDecrement(&p->ref);
    if (n <= 0) { vb6_ar_prop_free(p); return 0; }
    return (ULONG)n;
}

static HRESULT STDMETHODCALLTYPE vb6_ar_prop_gti_count(IDispatch* This, UINT* pctinfo) {
    (void)This;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE vb6_ar_prop_gti(IDispatch* This, UINT iTInfo,
                                                 LCID lcid, ITypeInfo** ppTInfo) {
    (void)This; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}

static int vb6_ar_prop_dispid(const wchar_t* name) {
    if (!name) return 0;
    if (_wcsicmp(name, L"AsyncType") == 0) return VB6_AR_DISP_ASYNC_TYPE;
    if (_wcsicmp(name, L"BytesMax") == 0) return VB6_AR_DISP_BYTES_MAX;
    if (_wcsicmp(name, L"BytesRead") == 0) return VB6_AR_DISP_BYTES_READ;
    if (_wcsicmp(name, L"PropertyName") == 0) return VB6_AR_DISP_PROPERTY_NAME;
    if (_wcsicmp(name, L"Status") == 0) return VB6_AR_DISP_STATUS;
    if (_wcsicmp(name, L"StatusCode") == 0) return VB6_AR_DISP_STATUS_CODE;
    if (_wcsicmp(name, L"Value") == 0) return VB6_AR_DISP_VALUE;
    return 0;
}

static HRESULT STDMETHODCALLTYPE vb6_ar_prop_getids(IDispatch* This, REFIID riid,
                                                    LPOLESTR* names, UINT cNames,
                                                    LCID lcid, DISPID* ids) {
    (void)This; (void)riid; (void)lcid;
    if (!names || !ids) return E_INVALIDARG;
    for (UINT i = 0; i < cNames; i++) {
        int d = vb6_ar_prop_dispid(names[i]);
        if (!d) return DISP_E_UNKNOWNNAME;
        ids[i] = (DISPID)d;
    }
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE vb6_ar_prop_invoke(IDispatch* This, DISPID id,
                                                    REFIID riid, LCID lcid, WORD flags,
                                                    DISPPARAMS* dp, VARIANT* result,
                                                    EXCEPINFO* excep, UINT* argErr) {
    (void)riid; (void)lcid; (void)flags; (void)dp; (void)excep; (void)argErr;
    Vb6AsyncProp* p = (Vb6AsyncProp*)This;
    if (!p) return E_POINTER;
    if (result) VariantInit(result);
    switch (id) {
        case VB6_AR_DISP_ASYNC_TYPE:
            if (result) { result->vt = VT_I4; result->lVal = p->asyncType; }
            return S_OK;
        case VB6_AR_DISP_BYTES_MAX:
            if (result) { result->vt = VT_I4; result->lVal = p->bytesMax; }
            return S_OK;
        case VB6_AR_DISP_BYTES_READ:
            if (result) { result->vt = VT_I4; result->lVal = p->bytesRead; }
            return S_OK;
        case VB6_AR_DISP_STATUS_CODE:
            if (result) { result->vt = VT_I4; result->lVal = p->statusCode; }
            return S_OK;
        case VB6_AR_DISP_PROPERTY_NAME:
            if (result) { result->vt = VT_BSTR; result->bstrVal = SysAllocString(p->propName ? p->propName : L""); }
            return S_OK;
        case VB6_AR_DISP_STATUS:
            if (result) { result->vt = VT_BSTR; result->bstrVal = SysAllocString(p->status ? p->status : L""); }
            return S_OK;
        case VB6_AR_DISP_VALUE: {
            if (!result) return S_OK;
            if (p->statusCode == 0 || !p->data || p->dataLen <= 0) {
                /* 错误完成的 Value 在 VB6 中访问会出错；这里交 Empty 让 On Error 处理。 */
                result->vt = VT_EMPTY;
                return S_OK;
            }
            SAFEARRAY* psa = SafeArrayCreateVector(VT_UI1, 0, (ULONG)p->dataLen);
            if (!psa) return E_OUTOFMEMORY;
            void* pv = NULL;
            if (SUCCEEDED(SafeArrayAccessData(psa, &pv)) && pv) {
                memcpy(pv, p->data, (size_t)p->dataLen);
                SafeArrayUnaccessData(psa);
            }
            result->vt = (VARTYPE)(VT_ARRAY | VT_UI1);
            result->parray = psa;
            return S_OK;
        }
        default:
            return DISP_E_MEMBERNOTFOUND;
    }
}

static const IDispatchVtbl g_vb6AsyncPropVtbl = {
    vb6_ar_prop_qi,
    vb6_ar_prop_addref,
    vb6_ar_prop_release,
    vb6_ar_prop_gti_count,
    vb6_ar_prop_gti,
    vb6_ar_prop_getids,
    vb6_ar_prop_invoke
};

static Vb6AsyncProp* vb6_ar_prop_new(int32_t asyncType, const wchar_t* propName,
                                     const wchar_t* status, int32_t statusCode,
                                     int32_t bytesRead, int32_t bytesMax,
                                     const unsigned char* data, int32_t dataLen) {
    Vb6AsyncProp* p = (Vb6AsyncProp*)calloc(1, sizeof(Vb6AsyncProp));
    if (!p) return NULL;
    p->lpVtbl = (IDispatchVtbl*)&g_vb6AsyncPropVtbl;
    p->ref = 1;
    p->asyncType = asyncType;
    p->bytesRead = bytesRead;
    p->bytesMax = bytesMax;
    p->statusCode = statusCode;
    p->propName = SysAllocString(propName ? propName : L"");
    p->status = SysAllocString(status ? status : L"");
    if (data && dataLen > 0) {
        p->data = (unsigned char*)malloc((size_t)dataLen);
        if (p->data) { memcpy(p->data, data, (size_t)dataLen); p->dataLen = dataLen; }
    }
    return p;
}

// ---- request queue (UI thread owns list; worker only fills fields then sets done) ----
typedef struct Vb6ArReq {
    struct Vb6ArReq* next;
    LONG ref;
    LONG done;
    volatile LONG canceled;
    void* me;
    const vb6_UserControlDesc* desc;
    BSTR propName;
    wchar_t* url;
    int32_t asyncType;
    int32_t resOk;
    int32_t resStatus;
    int32_t resHttpStatus;
    int32_t resRead;
    int32_t resMax;
    unsigned char* resData;
    int32_t resLen;
    wchar_t* resText;
} Vb6ArReq;

static Vb6ArReq* g_vb6ArHead = NULL;
static UINT_PTR g_vb6ArTimer = 0;
static Vb6ArReq* g_vb6ArDelivering = NULL;
static int g_vb6ArPumping = 0;

static void vb6_ar_req_release(Vb6ArReq* r) {
    if (!r) return;
    if (InterlockedDecrement(&r->ref) > 0) return;
    if (r->propName) SysFreeString(r->propName);
    free(r->url);
    free(r->resData);
    free(r->resText);
    free(r);
}

static void CALLBACK vb6_ar_timer_proc(HWND hwnd, UINT msg, UINT_PTR id, DWORD tick);

// ---- synchronous fetch on worker thread ----
static int vb6_ar_fetch_http(const wchar_t* url, unsigned char** outBuf, int32_t* outLen,
                             int32_t* outHttpStatus, wchar_t** outText,
                             volatile LONG* canceled) {
    *outBuf = NULL; *outLen = 0; *outHttpStatus = 0; *outText = NULL;
    if (!vb6_ar_load_wh()) { *outText = vb6_ar_wcsdup(L"WinHTTP unavailable"); return 0; }
    int ok = 0;
    wchar_t* urlCopy = vb6_ar_wcsdup(url);
    wchar_t* host = NULL;
    wchar_t* path = NULL;
    HINTERNET hs = NULL, hc = NULL, hr = NULL;
    unsigned char* buf = NULL;
    size_t cap = 0;
    size_t len = 0;
    if (!urlCopy) goto done;
    URL_COMPONENTS uc;
    memset(&uc, 0, sizeof(uc));
    uc.dwStructSize = sizeof(uc);
    uc.dwSchemeLength = (DWORD)-1;
    uc.dwHostNameLength = (DWORD)-1;
    uc.dwUrlPathLength = (DWORD)-1;
    uc.dwExtraInfoLength = (DWORD)-1;
    if (!g_vb6ArWh.CrackUrl(urlCopy, 0, 0, &uc)) { *outText = vb6_ar_wcsdup(L"Invalid URL"); goto done; }
    if (uc.nScheme != INTERNET_SCHEME_HTTP && uc.nScheme != INTERNET_SCHEME_HTTPS) {
        *outText = vb6_ar_wcsdup(L"Unsupported URL scheme"); goto done;
    }
    host = (wchar_t*)calloc((size_t)uc.dwHostNameLength + 1, sizeof(wchar_t));
    if (!host || !uc.lpszHostName) { *outText = vb6_ar_wcsdup(L"Invalid URL host"); goto done; }
    memcpy(host, uc.lpszHostName, (size_t)uc.dwHostNameLength * sizeof(wchar_t));
    DWORD pathLen = uc.dwUrlPathLength + uc.dwExtraInfoLength;
    path = (wchar_t*)calloc((size_t)pathLen + 2, sizeof(wchar_t));
    if (!path) goto done;
    if (uc.lpszUrlPath && uc.dwUrlPathLength) {
        memcpy(path, uc.lpszUrlPath, (size_t)uc.dwUrlPathLength * sizeof(wchar_t));
    }
    if (uc.lpszExtraInfo && uc.dwExtraInfoLength) {
        memcpy(path + uc.dwUrlPathLength, uc.lpszExtraInfo, (size_t)uc.dwExtraInfoLength * sizeof(wchar_t));
    }
    if (!path[0]) wcscpy(path, L"/");

    hs = g_vb6ArWh.Open(L"Microsoft VB6 AsyncRead",
                        WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY, NULL, NULL, 0);
    if (!hs) hs = g_vb6ArWh.Open(L"Microsoft VB6 AsyncRead",
                                 WINHTTP_ACCESS_TYPE_DEFAULT_PROXY, NULL, NULL, 0);
    if (!hs) { *outText = vb6_ar_wcsdup(L"WinHttpOpen failed"); goto done; }
    {
        DWORD prot = WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2 | WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_3;
        if (!g_vb6ArWh.SetOption(hs, WINHTTP_OPTION_SECURE_PROTOCOLS, &prot, sizeof(prot))) {
            prot = WINHTTP_FLAG_SECURE_PROTOCOL_TLS1_2;
            g_vb6ArWh.SetOption(hs, WINHTTP_OPTION_SECURE_PROTOCOLS, &prot, sizeof(prot));
        }
    }
    g_vb6ArWh.SetTimeouts(hs, 5000, 5000, 10000, 20000);
    hc = g_vb6ArWh.Connect(hs, host, uc.nPort, 0);
    if (!hc) { *outText = vb6_ar_wcsdup(L"WinHttpConnect failed"); goto done; }
    DWORD flags = (uc.nScheme == INTERNET_SCHEME_HTTPS) ? WINHTTP_FLAG_SECURE : 0;
    hr = g_vb6ArWh.OpenRequest(hc, L"GET", path, NULL, NULL, NULL, flags);
    if (!hr) { *outText = vb6_ar_wcsdup(L"WinHttpOpenRequest failed"); goto done; }
    {
        DWORD policy = WINHTTP_OPTION_REDIRECT_POLICY_ALWAYS;
        g_vb6ArWh.SetOption(hr, WINHTTP_OPTION_REDIRECT_POLICY, &policy, sizeof(policy));
    }
    if (!g_vb6ArWh.SendRequest(hr, NULL, 0, NULL, 0, 0, 0)) {
        *outText = vb6_ar_wcsdup(L"WinHttpSendRequest failed"); goto done;
    }
    if (InterlockedCompareExchange(canceled, 1, 1) == 1) {
        *outText = vb6_ar_wcsdup(L"Canceled"); goto done;
    }
    if (!g_vb6ArWh.ReceiveResponse(hr, NULL)) {
        *outText = vb6_ar_wcsdup(L"WinHttpReceiveResponse failed"); goto done;
    }
    DWORD status = 0, sz = sizeof(status);
    g_vb6ArWh.QueryHeaders(hr, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER,
                           WINHTTP_HEADER_NAME_BY_INDEX, &status, &sz, WINHTTP_NO_HEADER_INDEX);
    *outHttpStatus = (int32_t)status;
    {
        wchar_t stext[256];
        DWORD ssz = sizeof(stext);
        stext[0] = 0;
        g_vb6ArWh.QueryHeaders(hr, WINHTTP_QUERY_STATUS_TEXT, WINHTTP_HEADER_NAME_BY_INDEX,
                               stext, &ssz, WINHTTP_NO_HEADER_INDEX);
        wchar_t tmp[320];
        if (status >= 400) swprintf(tmp, 320, L"HTTP %lu %ls", (unsigned long)status, stext);
        else swprintf(tmp, 320, L"%ls", stext);
        *outText = vb6_ar_wcsdup(tmp);
    }
    if (status < 200 || status >= 400) goto done;  /* HTTP 错误视为异步读失败 */
    for (;;) {
        if (InterlockedCompareExchange(canceled, 1, 1) == 1) {
            *outText = vb6_ar_wcsdup(L"Canceled"); goto done;
        }
        DWORD avail = 0;
        if (!g_vb6ArWh.QueryDataAvailable(hr, &avail)) {
            *outText = vb6_ar_wcsdup(L"WinHttpQueryDataAvailable failed"); goto done;
        }
        if (avail == 0) break;
        if (len + (size_t)avail > VB6_AR_MAX_BYTES) {
            *outText = vb6_ar_wcsdup(L"Response too large"); goto done;
        }
        if (len + (size_t)avail + 1 > cap) {
            size_t ncap = cap ? cap * 2 : 8192;
            while (ncap < len + (size_t)avail + 1) ncap *= 2;
            if (ncap > VB6_AR_MAX_BYTES + 1) ncap = VB6_AR_MAX_BYTES + 1;
            unsigned char* nb = (unsigned char*)realloc(buf, ncap);
            if (!nb) { *outText = vb6_ar_wcsdup(L"Out of memory"); goto done; }
            buf = nb; cap = ncap;
        }
        DWORD got = 0;
        if (!g_vb6ArWh.ReadData(hr, buf + len, avail, &got)) {
            *outText = vb6_ar_wcsdup(L"WinHttpReadData failed"); goto done;
        }
        if (got == 0) break;
        len += got;
    }
    *outBuf = buf; *outLen = (int32_t)len; buf = NULL;
    ok = 1;
done:
    if (hr) g_vb6ArWh.CloseHandle(hr);
    if (hc) g_vb6ArWh.CloseHandle(hc);
    if (hs) g_vb6ArWh.CloseHandle(hs);
    free(buf);
    free(host);
    free(path);
    free(urlCopy);
    return ok;
}

static wchar_t* vb6_ar_file_path(const wchar_t* url) {
    if (_wcsnicmp(url, L"file://", 7) != 0) return vb6_ar_wcsdup(url);
    const wchar_t* p = url + 7;
    wchar_t* out;
    size_t i;
    if (p[0] == L'/') {
        p++;  /* file:///C:/... -> C:/... */
        out = vb6_ar_wcsdup(p);
        if (!out) return NULL;
        for (i = 0; out[i]; i++) if (out[i] == L'/') out[i] = L'\\';
        return out;
    }
    /* file://server/share/... -> \\server\share\... */
    size_t n = wcslen(p) + 3;
    out = (wchar_t*)calloc(n, sizeof(wchar_t));
    if (!out) return NULL;
    out[0] = L'\\'; out[1] = L'\\';
    memcpy(out + 2, p, (wcslen(p) + 1) * sizeof(wchar_t));
    for (i = 2; out[i]; i++) if (out[i] == L'/') out[i] = L'\\';
    return out;
}

static int vb6_ar_fetch_file(const wchar_t* url, unsigned char** outBuf, int32_t* outLen,
                             wchar_t** outText, volatile LONG* canceled) {
    *outBuf = NULL; *outLen = 0; *outText = NULL;
    wchar_t* path = vb6_ar_file_path(url);
    if (!path || !path[0]) { free(path); *outText = vb6_ar_wcsdup(L"Invalid path"); return 0; }
    HANDLE h = CreateFileW(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                           OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, NULL);
    free(path);
    if (h == INVALID_HANDLE_VALUE) { *outText = vb6_ar_wcsdup(L"File not found"); return 0; }
    LARGE_INTEGER li;
    if (!GetFileSizeEx(h, &li) || li.QuadPart < 0 || li.QuadPart > VB6_AR_MAX_BYTES) {
        CloseHandle(h);
        *outText = vb6_ar_wcsdup(L"Invalid file size");
        return 0;
    }
    size_t total = (size_t)li.QuadPart;
    unsigned char* buf = total ? (unsigned char*)malloc(total) : NULL;
    if (total && !buf) { CloseHandle(h); *outText = vb6_ar_wcsdup(L"Out of memory"); return 0; }
    size_t off = 0;
    while (off < total) {
        if (InterlockedCompareExchange(canceled, 1, 1) == 1) {
            CloseHandle(h); free(buf); *outText = vb6_ar_wcsdup(L"Canceled"); return 0;
        }
        DWORD want = (DWORD)((total - off) > 0x100000 ? 0x100000 : (total - off));
        DWORD got = 0;
        if (!ReadFile(h, buf + off, want, &got, NULL) || got == 0) {
            CloseHandle(h); free(buf); *outText = vb6_ar_wcsdup(L"Read failed"); return 0;
        }
        off += got;
    }
    CloseHandle(h);
    *outBuf = buf; *outLen = (int32_t)total;
    return 1;
}

static DWORD WINAPI vb6_ar_worker(LPVOID param) {
    Vb6ArReq* r = (Vb6ArReq*)param;
    unsigned char* data = NULL;
    int32_t len = 0;
    int32_t httpStatus = 0;
    wchar_t* text = NULL;
    int ok;
    if (_wcsnicmp(r->url, L"http://", 7) == 0 || _wcsnicmp(r->url, L"https://", 8) == 0)
        ok = vb6_ar_fetch_http(r->url, &data, &len, &httpStatus, &text, &r->canceled);
    else
        ok = vb6_ar_fetch_file(r->url, &data, &len, &text, &r->canceled);
    r->resOk = ok;
    r->resHttpStatus = httpStatus;
    r->resStatus = ok ? 6 : 0;  /* vbAsyncStatusCodeEndDownloadData / Error */
    r->resRead = ok ? len : 0;
    r->resMax = ok ? len : 0;
    r->resData = data;
    r->resLen = ok ? len : 0;
    if (!text) text = vb6_ar_wcsdup(ok ? L"Download complete" : L"Error");
    r->resText = text;
    InterlockedExchange(&r->done, 1);
    vb6_ar_req_release(r);  /* worker ref */
    return 0;
}

static void vb6_ar_deliver(Vb6ArReq* r) {
    vb6_UCRec* owner = vb6_uc_findByInstance(r->me);
    if (!owner || owner->desc != r->desc || !owner->desc) return;
    const vb6_UserControlDesc* desc = owner->desc;
    g_vb6ArDelivering = r;
    if (desc->asyncReadProgress) {
        Vb6AsyncProp* p = vb6_ar_prop_new(r->asyncType, r->propName, r->resText,
                                          r->resStatus, r->resRead, r->resMax,
                                          r->resOk ? r->resData : NULL,
                                          r->resOk ? r->resLen : 0);
        if (p) {
            void* pv = (void*)p;
            desc->asyncReadProgress(owner->me, &pv);
            vb6_ar_prop_release(p);
        }
    }
    if (InterlockedCompareExchange(&r->canceled, 1, 1) != 1 && desc->asyncReadComplete) {
        Vb6AsyncProp* p = vb6_ar_prop_new(r->asyncType, r->propName, r->resText,
                                          r->resStatus, r->resRead, r->resMax,
                                          r->resOk ? r->resData : NULL,
                                          r->resOk ? r->resLen : 0);
        if (p) {
            void* pv = (void*)p;
            desc->asyncReadComplete(owner->me, &pv);
            vb6_ar_prop_release(p);
        }
    }
    g_vb6ArDelivering = NULL;
}

static void vb6_ar_pump(void) {
    if (g_vb6ArPumping) return;
    g_vb6ArPumping = 1;
    for (;;) {
        Vb6ArReq** pp = &g_vb6ArHead;
        Vb6ArReq* hit = NULL;
        while (*pp) {
            if (InterlockedCompareExchange(&(*pp)->done, 1, 1) == 1) {
                hit = *pp;
                *pp = hit->next;
                hit->next = NULL;
                break;
            }
            pp = &(*pp)->next;
        }
        if (!hit) break;
        vb6_ar_deliver(hit);
        vb6_ar_req_release(hit);  /* UI ref */
    }
    g_vb6ArPumping = 0;
    if (!g_vb6ArHead && g_vb6ArTimer) {
        KillTimer(NULL, g_vb6ArTimer);
        g_vb6ArTimer = 0;
    }
}

static void CALLBACK vb6_ar_timer_proc(HWND hwnd, UINT msg, UINT_PTR id, DWORD tick) {
    (void)hwnd; (void)msg; (void)id; (void)tick;
    vb6_ar_pump();
}

void vb6_UC_AsyncReadStart(const wchar_t* url, int32_t asyncType,
                           const wchar_t* propertyName, int32_t flags) {
    (void)flags;
    if (!url || !url[0]) return;
    vb6_UCRec* cur = vb6_ucCurrent;
    if (!cur || !cur->desc || !cur->me) return;
    Vb6ArReq* r = (Vb6ArReq*)calloc(1, sizeof(Vb6ArReq));
    if (!r) return;
    r->ref = 2;  /* UI list + worker */
    r->me = cur->me;
    r->desc = cur->desc;
    r->propName = SysAllocString(propertyName ? propertyName : L"");
    r->url = vb6_ar_wcsdup(url);
    r->asyncType = asyncType;
    if (!r->url) { vb6_ar_req_release(r); return; }
    Vb6ArReq** tail = &g_vb6ArHead;
    while (*tail) tail = &(*tail)->next;
    *tail = r;
    if (g_vb6ArTimer == 0) g_vb6ArTimer = SetTimer(NULL, 0, 15, vb6_ar_timer_proc);
    HANDLE th = CreateThread(NULL, 0, vb6_ar_worker, r, 0, NULL);
    if (th) {
        CloseHandle(th);
    } else {
        r->resOk = 0; r->resStatus = 0;
        r->resText = vb6_ar_wcsdup(L"CreateThread failed");
        InterlockedExchange(&r->done, 1);
        vb6_ar_req_release(r);  /* worker ref */
    }
}

void vb6_UC_AsyncReadCancel(const wchar_t* propertyName) {
    vb6_UCRec* cur = vb6_ucCurrent;
    if (!cur || !propertyName) return;
    if (g_vb6ArDelivering && g_vb6ArDelivering->me == cur->me &&
        g_vb6ArDelivering->desc == cur->desc && g_vb6ArDelivering->propName &&
        _wcsicmp(g_vb6ArDelivering->propName, propertyName) == 0) {
        InterlockedExchange(&g_vb6ArDelivering->canceled, 1);
    }
    for (Vb6ArReq* r = g_vb6ArHead; r; r = r->next) {
        if (r->me == cur->me && r->desc == cur->desc && r->propName &&
            _wcsicmp(r->propName, propertyName) == 0) {
            InterlockedExchange(&r->canceled, 1);
        }
    }
}