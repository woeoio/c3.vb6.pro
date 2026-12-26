// vb6forms_uc_internal.h - vb6forms_uc 模块内部共享声明（Fix 112 UserControl 宿主）
//
// 2026-09-19 把单文件 vb6forms_uc.c（1546 行）按族拆为 uc/ 下 6 个编译单元 +
// uc/detail/ 下 7 个函数体片段。RTL 各 .c 是独立编译单元（MSVC 分别编译再链接），
// 文件级 static 跨文件不可见 —— 因此把**被多个族使用**的符号集中声明在此。
//
// 搬进本头的三件事：
//   1. 容量上限宏与合成对象 tag；
//   2. 被多族按成员访问的结构体定义（vb6_UCRec / vb6_UCSaved / vb6_HostObjRec /
//      vb6_UCControls / vb6_UCFontRec）—— 定义在头内是必要的，不能只做前置声明，
//      因为各族要解引用其字段；
//   3. 被多族调用的函数与共享状态（原为文件级 static，现提升为外部链接）。
//
// 只被单一族使用的 static 一律随族搬走并保持 static，不进本头。
//
// 注意：RTL 侧 include 一律用 basename（源码树的 uc/ 子目录在解包后的平铺目录里
// 不存在）。本头本身是嵌入资源，各单元用 #include "vb6forms_uc_internal.h"。

#ifndef VB6C3_VB6FORMS_UC_INTERNAL_H
#define VB6C3_VB6FORMS_UC_INTERNAL_H

#include "vb6forms.h"
#include "vb6forms_internal.h"   /* Fix 190: UTF-8 → UTF-16 转码助手 */
#include "vb6rtl.h"

#include <stdint.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <wchar.h>

#ifdef _WIN32
#include <windows.h>
#endif

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// 容量上限（多族共用）
// ============================================================

/* 账 #305 第三百七刀: 32 会**静默装不下**。ComCtlsDemo 的 .vbp 里有 35 个 UserControl
   （Builds\ 下自带的 OCX 源码全部按 UC 编译），每个模块的 init 各注册一枚 hostDesc；
   `vb6_UC_Register` 满了直接 return，`vb6_uc_findDesc` 随后找不到 → `vb6_UC_HostCreate`
   交 NULL → 发码侧 `((cls*)vb6_UC_InstanceOf(hwnd))->events = …` 往 NULL+0x88 写
   ⇒ 点 "VirtualControls Demo" 进程 0xC000041D（PDB 行号钉在 VirtualControlsForm.c 的
   `vb6_hwnd_VListBox1 = vb6_UC_HostCreate(...)` 之后那一发 sink 赋值）。
   注册序 = 模块 init 序（unordered_set，见 §B97）⇒ 哪几枚被丢随编译器二进制漂。
   128 = 一段指针表 1KB，留给更大的语料。 */
#define VB6_UC_MAX_DESC 128
/* 账 #305 第三百七刀同族: 实例表 64 对 PhotoDemon 这类大工程**装不下**。
   2026-12-08 PD 冒烟 (probe 41864029): 启动加载到 toolbar_Layers 时 uc trace 恰好
   `instance.ready` 64 行，第 65 枚 `create.begin pdTitle` 后无 `window.created` ——
   HostCreate 在 `vb6_ucRecCount >= VB6_UC_MAX_INST` 处早退交 NULL，发码侧
   `((vb6_cls_pdTitle*)vb6_UC_InstanceOf(NULL))->events = &_sink_ttlPanel` 写 NULL+0x30
   ⇒ 0xC0000005 (vb6_form_create_toolbar_Layers+0x1bd, 崩在加载第 3 个工具栏时)。
   PD 启动同时存活 = MainWindow(3) + Toolbar_ToolSelect(34) + Toolbar_Layers(8) +
   layerpanel_*(21) ≈ 72，再叠一个按需工具面板最多 +80；语料最大单窗体 84。
   512 (= VB6_UC_MAX_OBJ 档) 给 6 倍余量，一格约 836B ⇒ 静态多约 430KB BSS。 */
#define VB6_UC_MAX_INST 512
/* 账 #252: 这张表现在也存「每枚标准控件的 VB 身份」(名字/类型/下标)，而登记表是**进程级**的
   —— 一份工程里所有窗体的控件都往这里挤。实测语料：VBFlexGridDemo 182 枚、Charts 2020 164 枚
   （单文件最多 73 枚），128 会**静默装不下**（vb6_HostObj_Register 满了直接 return，那几枚
   退回「答不出名字」的旧行为）。提到 512：静态多约 110KB（一格约 292B），
   而 collectChildren 的 kids[] 也跟着从 1KB 变 4KB，两条都远低于栈预算。 */
#define VB6_UC_MAX_OBJ  512
#define VB6_UC_NAME_LEN 64

// 合成对象 tag
#define VB6_UC_CONTROLS_TAG 0x0C70C70C
#define VB6_UC_FONT_TAG     0xF0A7F0A7
#define VB6_UC_COLL_TAG     0xC01C01C0

// ============================================================
// 跨族共享结构体定义
// ============================================================

// UserControl 实例记录（uc_host.c 持有实例表）
/* 账 #305 第 N 刀 (2026-12-08 PD 冒烟): 8 格**装不下** —— 不只是顶层设计孩子，
   `emitNestedUcKids` 把「设计孩子里再 Begin 的孙辈」也按外层 `me` 记进同一张表
   （pdCanvas.ctl 实测 10 顶层 + 9 孙辈 = 19 枚），越界后 vb6_uc_designSlotIn 返回
   NULL、vb6_UC_DesignSlotOf 退到**唯一共享的 orphan 槽**：所有越界名字互相覆盖。
   PD 冒烟 pdCanvas.UpdateAgainstCurrentTheme 里 `CanvasView.UpdateAgainstCurrentTheme`
   就是这么拿到最后写入的 vScroll 句柄、按 pdCanvasView 类强转后
   `ucSupport` 读到 0 ⇒ 0xC0000005。实测语料最大单 .ctl 19 枚（含嵌套），取 64
   （3.4 倍余量，512 实例 ≈ 2.2MB BSS）。 */
#define VB6_UC_DESIGN_SLOTS 64
typedef struct Vb6UcDesignSlot { char name[64]; void* value; } Vb6UcDesignSlot;
/* UC 设计面子控件数组 (如 vkTextBox 的 Text1(0..2)): 必须逐实例一份。
   此前生成码的 `vb6_arr_Text1` 是文件级 static — 同工程两个 vkTextBox 实例共用
   同一张表，后创建者覆盖前者 ⇒ 前者的 Text1(...).Text/Visible/尺寸全写到别人家。 */
#define VB6_UC_CTRLARRS 8
typedef struct Vb6UcCtrlArrSlot { char name[64]; vb6_CtrlArr* arr; } Vb6UcCtrlArrSlot;

// Fix 113h: 离屏 DIB（定义在 uc_debug.c，uc_host_window.c 的 WM_PAINT 调试路径也要用）
typedef struct vb6_UCDib {
    HDC     memDC;
    HBITMAP bmp;
    HBITMAP oldBmp;
    void*   bits;
    int32_t w, h, stride;
} vb6_UCDib;
typedef struct vb6_UCRec {
    const vb6_UserControlDesc* desc;
    void*  me;
    int32_t ready;        // Initialize 完成前禁止窗口消息进入 VB6 实例方法
    HWND   hwnd;
    Vb6UcDesignSlot design[VB6_UC_DESIGN_SLOTS];  // czUI fix: 设计器子控件按实例存取
    int32_t designCount;
    Vb6UcCtrlArrSlot ctrlArrs[VB6_UC_CTRLARRS];
    int32_t ctrlArrCount;
    HWND   parent;
    int32_t scaleWidth;   // ScaleMode 单位
    int32_t scaleHeight;
    HDC    hdc;
    // b946: 非 AutoRedraw UC 在 WM_PAINT 之外也必须有有效的 UserControl.hDC
    // (VB6 语义: ReadProperties/Load/Refresh 里 CreateCompatibleDC/GetDeviceCaps 都吃它)。
    // 在宿主窗口创建后按需 GetDC，WM_DESTROY 释放。
    HDC    hdcIdle;
    int16_t enabled;
    void*  font;          // vb6_ComIface_Font*
    int32_t extLeft;      // Extender.Left/Top (容器坐标, 缇)
    int32_t extTop;
    // Fix 162: Extender/UserControl 的 Width/Height (控件外框, 容器坐标缇)。
    // 创建入口 (uc_host_create.inc) 的 width/height 形参本就是缇 (它用
    // vb6_TwipToX 换成 scaleWidth), 故此处是精确值而非像素近似。
    // 此前 vb6_Extender_Width/Height 在 vb6rtl_com.c 有定义但**从无赋值** →
    // `Extender.Width` 恒为 0; UserControl.Width/Height 则连声明都没有 → C2065。
    int32_t extWidth;
    int32_t extHeight;
    // Fix 294 第二片: Extender 其余成员也搬进记录, 与上面 extLeft/Top/Width/Height
    // 同一个道理 —— 它们本来也是**每控件一份**的状态, 却是裸全局。
    int32_t extAlign;
    int32_t extDragMode;
    int32_t extHelpContextID;
    int32_t extWhatsThisHelpID;
    int16_t extVisible;
    int16_t extVb6Default;
    int16_t extCancel;
    void*   extTag;
    void*   extToolTipText;
    void*   extContainer;
    void*   extDragIcon;
    int32_t index;        // 控件数组下标, -1=非数组
    wchar_t ctrlName[VB6_UC_NAME_LEN];
    BSTR    displayNameBstr;   // Fix 116: Ambient.DisplayName 缓存 (控件实例名)
    // Fix <vbeclipse> 2026-10-12 (账 #257 第十二层): "加载路径"的 Show/Resize 推迟标记。
    // VB6 的顺序是 Initialize → ReadProperties → Show/Resize, 而 C3 的 ReadProps 在
    // HostCreate 之后调用 ⇒ 不推迟就会让 Resize 读到还没恢复的设计期属性
    // (实测 czUI: m_ControlType 未恢复 = 0 = czTitleBar ⇒ 走错分支 ⇒ AV)。
    // 见 uc_host_create.inc 的 vb6_uc_activate 与 vb6_UC_ActivateHost。
    int32_t pendingActivate;
    // VB6 的 UserControl_Show 是"控件变可见"事件: 建窗阶段父窗体还没显示 ⇒ 不发,
    // 挂到 vb6_ShowForm 里延迟 Form_Load 派发完之后补发 (vb6_UC_FirePendingShows)。
    int32_t pendingShow;
    // 账 #305 第二百九十二刀: VB6 `UserControl.AutoRedraw = True` 的持久表面。
    // 之前 hDC 只在 WM_PAINT 期间有效、Cls 恒空转 ⇒ 只在 Resize/Refresh 里画一次的
    // 控件 (ComCtlsDemo 的 FrameW) 永远是白板。adOn = VB 代码写过 .AutoRedraw = True。
    vb6_UCDib adSurf;
    int32_t   adOn;
    // 缺陷 1 (禁用项光标): `UserControl.MousePointer = v` 是**每实例**状态 ——
    // 之前只会写裸全局 vb6_UserControl_MousePointer, 宿主窗口从不读它,
    // 于是 .ctl 里给 Disabled 项设的 vbNoDrop(12) 一直不生效。
    int32_t   mousePointer;
    // ucTreeView: `UserControl.FontBold/FontUnderline` 也是每实例状态 (VB6 里就是
    // UserControl.Font 对象的 Bold/Underline)。生成码只写裸全局, 故 push 时从这里
    // 灌入、SetFontFlag 时同步回这里, 否则下一次 paint 的 push 会把值清回默认。
    int16_t   fontBold;
    int16_t   fontUnderline;
    // Fix ucSlider 2026-11-08: Ambient.BackColor 是**每实例**的容器底色, 不能只留
    // 裸全局 vb6_Ambient_BackColor —— 那只在创建时写一次, 后建的控件 (Picture1 里
    // ambient=#393939) 会把先建控件的后续重绘底色一起改掉 (实测 ucSlider1(4) 的
    // 73 DIP 里整片被刷成 #393939, 参考 VB6 是窗体色 f0f0f0)。创建时定死, 重绘只读本格。
    int32_t   ambientBack;
    // UserControl.ForeColor 每实例一份: 此前只有裸全局, 后创建的控件/属性赋值
    // 会把先前控件重绘时的 DC 文本色一起污染 (实测 cmdList 白字变青绿)。
    int32_t   foreColor;
    // 账 #305 第四百廿九刀: `UserControl.FillColor = v` 选进当前 DC 的那枚 solid brush,
    // 跟踪它以便下次替换时 DeleteObject (McListBox 选中项 Rectangle 填充靠这个 brush)。
    HBRUSH    fillBrush;
    // `UserControl.ForeColor = v` 选进当前 DC 的 solid pen (Line/LineTo 用),
    // 与 fillBrush 同样在替换时删上一枚, 否则经典皮肤 3D 边线的亮/暗线全落黑。
    HPEN      forePen;
} vb6_UCRec;

// 缺陷 3: Refresh 的重入闸门。WM_PAINT/WM_PRINTCLIENT 进出时加减; Refresh 只在
// depth==0 时才 invalidate+update (否则 PAINT→Refresh→PAINT 死循环)。
void vb6_UC_PaintEnter(void);
void vb6_UC_PaintLeave(void);
int32_t vb6_UC_PaintDepth(void);

// UserControl 宿主状态快照（push/pop 用）
typedef struct vb6_UCSaved {
    int32_t scaleWidth, scaleHeight, scaleMode;
    void*   hDC;
    void*   containerHwnd;   // 账 #180: 与 vb6_UserControl_ContainerHwnd 同宽 (HWND)
    int16_t enabled;
    void*   font;
    void*   ambientFont;
    /* Fix 296 / 3b 补: 外框尺寸的存档位。以前 push/pop 是拿 **Extender** 那两枚全局当
       存档位的(pop 里 `vb6_UserControl_Width = saved->extWidth`), 因为 cgen 把
       UserControl.<Member> 和 Extender.<Member> 发成两个不同标识符但同值。3b 把 Extender
       那套存取整个拆掉之后, 这个借位就断了(pop 读到已删除的字段 -> 整个 RTL 编译不过)。
       UserControl.<Member> 自己那两枚发码读了 1450 处, 必须自己存档, 所以单列。 */
    int32_t userWidth, userHeight;
    int32_t drawWidth;            // ucSlider: UserControl.DrawWidth (与 scaleWidth 同族)
    /* Fix 296 / 3b: 这里曾有 15 个 ext* 字段(Left/Top/Width/Height/Align/Visible/
       DragMode/HelpContextID/WhatsThisHelpID/vb6_Default/Cancel/Tag/ToolTipText/
       Container/DragIcon), 用来在 push/pop 之间存取那 15 枚 vb6_Extender_* 全局。
       **已删除**(Clean Slate): 发码侧全走实例通道, 存取那套是纯开销; 留着字段只会让人
       以为它们还承载"可还原的状态"。
       注意下面那个 `struct vb6_UserControl_Extender_Type ext;` **不是**被删的那些 ——
       那是 Fix 133u 的 Extender.Visible/Height 结构体成员, 与 15 枚全局无关, 保留。 */
    void*   hWnd;                 // Fix 133u: UserControl.hWnd
    int16_t autoRedraw;           // Fix 133u: UserControl.AutoRedraw
    struct vb6_UserControl_Extender_Type ext; // Fix 133u: Extender.Visible/Height
    int16_t fontBold;             // ucTreeView: UserControl.FontBold 存档
    int16_t fontUnderline;        // ucTreeView: UserControl.FontUnderline 存档
    vb6_UCRec* current;
    int32_t foreColor;
    void*   displayName;          // Fix 116: Ambient.DisplayName (BSTR)
} vb6_UCSaved;

// 宿主对象登记记录（uc_hostmodel.c 持有登记表）
typedef struct vb6_HostObjRec {
    void*   hwnd;
    wchar_t name[VB6_UC_NAME_LEN];
    wchar_t typeName[VB6_UC_NAME_LEN];
    int32_t isForm;
    // Fix 294 第二片: Extender 其余成员也搬进记录, 与上面 extLeft/Top/Width/Height
    // 同一个道理 —— 它们本来也是**每控件一份**的状态, 却是裸全局。
    int32_t extAlign;
    int32_t extDragMode;
    int32_t extHelpContextID;
    int32_t extWhatsThisHelpID;
    int16_t extVisible;
    int16_t extVb6Default;
    int16_t extCancel;
    void*   extTag;
    void*   extToolTipText;
    void*   extContainer;
    void*   extDragIcon;
    int32_t index;        // 控件数组下标 (-1=非数组)
    void*   instance;     // 工程 UserControl 实例, 否则 NULL
    void*   fontProxy;    // 第一百一十七刀 (§11.99): 晚绑定 `.Font` 交出去的那一枚 (每对象一份)
} vb6_HostObjRec;

// 合成对象: Controls 集合
typedef struct vb6_UCControls {
    int32_t tag;          // VB6_UC_CONTROLS_TAG
    void*   formHwnd;
} vb6_UCControls;

// 合成对象: Font (stdole.StdFont 的最小形态)
typedef struct vb6_UCFontRec {
    int32_t tag;          // VB6_UC_FONT_TAG
    void*  font;          // vb6_ComIface_Font*
    struct vb6_UCFontRec* next;
    /* 第一百一十七刀 (§11.99): 挂着这枚字体的宿主窗口; NULL = 独立字体 (设计期块 /
       PropertyBag 里那枚)。有主人时读写都回落到 vb6_Get/SetControlFont* 那六位既有主人,
       于是 `.Font.Size` 读回控件设计期字号、写回落盘到窗口。 */
    void*  owner;
    /* 第三百五十五刀 (§B164 字体回收): 独立字体 (owner == NULL) 的引用计数。
       New 时 1; `Set b = a` 那一发 `vb6_ComAddRefDispatch` 加、`vb6_ReleaseObject` 减。
       控件代理 (owner != NULL) 不加不减 —— 它的寿命由窗口环管, 与改前一字不差。 */
    int32_t refs;
} vb6_UCFontRec;


// ============================================================
// 跨族共享状态（定义在各族 .c，原为文件级 static）
// ============================================================

// --- 描述表 / 实例表 / 宿主状态（uc_host.c）---
extern const vb6_UserControlDesc* vb6_ucDescs[VB6_UC_MAX_DESC];
extern int32_t vb6_ucDescCount;
extern vb6_UCRec vb6_ucRecs[VB6_UC_MAX_INST];
extern int32_t vb6_ucRecCount;
extern vb6_UCRec* vb6_ucCurrent;                  // 最近进入的实例
extern vb6_ComIface_Font* vb6_ucPendingFont;      // Fix 119: 待应用实例字体

// --- 宿主对象登记表（uc_hostmodel.c）---
extern vb6_HostObjRec vb6_ucHo[VB6_UC_MAX_OBJ];
extern int32_t vb6_ucHoCount;

// --- Font 链表头（uc_controls.c）---
extern vb6_UCFontRec* vb6_ucFonts;

// b944: UI 身份表版本号 —— 宿主对象/UC 实例/包装器/字体登记有增减时递增,
// 供 vb6_Host_IsHostObject / vb6_UC_IsFont 的按指针结果缓存失效。
extern uint32_t vb6_ucIdentityRev;
void vb6_ucIdentityBump(void);

// --- 字体单例（定义在 vb6rtl_com.c，uc_controls.c 依赖其地址做身份判定）---
extern vb6_ComIface_Font vb6_UserControl_FontObj;

// ============================================================
// 跨族共享函数（原为文件级 static，现提升为外部链接）
// ============================================================

// --- uc_host.c ---
void vb6_uc_trace(const char* phase, const char* type, void* me);
vb6_UCRec* vb6_uc_findByHwnd(const void* hwnd);
vb6_UCRec* vb6_uc_findByInstance(const void* inst);
// 宿主窗口销毁时摘掉替身记录 (否则旧记录会挡住地址复用的新实例, 见 §51)
void vb6_uc_releaseHost(void* hwnd);

// Fix <vbeclipse> rev18: UserControl 自有 Property 的按名桥 (晚绑定访问)。
// obj 收 UC 实例指针或宿主 HWND; 命中返回 1。见 vb6forms_controls.h 的 vb6_UcPropDesc。
int32_t vb6_UC_OwnPropGet(void* obj, const wchar_t* name, void* outV);
// PUT: VB6 `x.P = v` → Property Let。PUTREF: `Set x.P = v` / `x.P = Nothing`
// → Property Set。两条入口在 VB6 里从不合并 (oracle 实测), 表里是两个槽。
int32_t vb6_UC_OwnPropSet(void* obj, const wchar_t* name, const void* inV);
int32_t vb6_UC_OwnPropSetRef(void* obj, const wchar_t* name, const void* inV);

// Fix <vbeclipse> rev22: 反查一个设计期子控件窗口属于哪个 UC 实例 + 槽位名。
// vb6_ControlMove 改完尺寸后用它决定要不要触发 `<Ctrl>_Resize` 事件
// (见 vb6forms_controls.h 里 designResize 槽的说明)。要求槽位里的窗口**就是**
// hwnd —— 同一 UC 里可能有多个 HWND, 事件只认被改尺寸的那个。
int32_t vb6_UC_DesignCtrlOwner(const void* hwnd, void** outInst, const char** outName);

// Fix <vbeclipse> rev22: 在正确宿主上下文里跑一次 `<Ctrl>_Resize`。
// 返回 1 = 事件跑了。护栏: 槽位窗口就是 hwnd / rec->me 非空 (HostCreate 早期还没
// 赋值) / rec->ready (创建期不算) / 同控件不重入; push-pop 的 saved 在本函数栈上。
// ⚠ **不要**加"vb6_ucCurrent 非空就跳过"这种判据 —— `ViewArea.Move` 恰恰总在 UC
//   上下文内 (UserControl_Resize 本身就是 WM_SIZE→push→resize 链进来的), 那样
//   等于本条永不触发 (首次实现就踩了, 表现为"事件装上了但尺寸没变")。
// ⚠ vb6_ControlMove (vb6forms_ctrl.c) 调它时**不能** include 本头 (三头混一个
//   TU 会 segfault, 见该文件里的说明), 故它靠一条 extern 原型看见本声明。
int32_t vb6_UC_RunDesignResize(const void* hwnd);

// Fix <vbeclipse> rev23: 把该 UC 的所有设计期子控件 Resize 事件**排到消息循环**
// 里跑 (SetTimer 一轮即触发)。存在的理由: 直接在 WM_SIZE 里跑会拿到**设计期**
// 尺寸 —— 那一整串嵌套 Move 都是同步 SendMessage, 跑完才返回, 而 ViewArea 的最终
// 尺寸是最后那次 `ViewArea.Move` 给的。详见 uc_host.c 里的注释。
int32_t vb6_UC_QueueDesignResize(const void* inst);
// rev24: 按子控件 HWND 排队它所属 UC 的设计期 Resize 事件 (vb6_ControlMove 调)。
// 宿主 WM_SIZE 那条链只覆盖"**宿主自己**变了", 而停靠布局里变的是**子控件**,
// 它的 WM_SIZE 不冒泡 ⇒ 视图窗体停在设计期尺寸 (详见 vb6forms_ctrl.c 的注释)。
int32_t vb6_UC_QueueDesignResizeForCtrl(const void* hwnd);

// Fix <vbeclipse> rev23: 排在消息队列里的那条消息 (WM_APP+0x51) 与它的窗口属性名,
// 以及宿主窗口过程里对应的处理入口。去重用窗口属性而不是 rec 字段 (见uc_host.c 注释)。
#define VB6_UC_DR_MSG  (WM_APP + 0x51)
#define VB6_UC_DR_PROP L"C3_UC_DR_PENDING"
void vb6_UC_DrainDesignResize(void* hwnd);

// Fix <vbeclipse> rev21: UserControl 自有 Public Sub 的按名桥 (晚绑定方法调用)。
// obj 收 UC 实例指针或宿主 HWND; argv 是 vb6_VARIANT* 数组、argc 是实参个数。
// 命中且已执行返回 1; 未命中 / 实参个数对不上返回 0 (交回调用方, 语义同改动前)。
// 见 vb6forms_controls.h 的 vb6_UcMethodDesc —— 缺了它 ucFolder.ShowView 这类
// 自有方法会落进"未知方法一律空实现", 视图窗体永远 Visible=False ⇒ 停在 0x0。
int32_t vb6_UC_OwnMethodCall(void* obj, const wchar_t* name, int32_t argc,
                             const void* argv[], void* outRet);
void vb6_uc_push(vb6_UCRec* r, vb6_UCSaved* saved);
void vb6_uc_pop(const vb6_UCSaved* saved);

// Fix <vbeclipse> rev20: UserControl.ScaleWidth/ScaleHeight 的**按实例**取值口。
// 这两个宿主伪属性在 RTL 里是进程级全局 (vb6_uc_push/pop 维护), 而 cgen 生成的
// UC 实例方法之间是裸 C 调用、不经过 push ⇒ 多实例共享一份值, 跨实例串味。
// cgen 在 .ctl 模块里对实例方法发射形参 `me`, 由它定位 rec 即为正解。
// 查不到 rec 时回落全局 (保持单实例/设计期路径原行为)。定义见 uc_host.c。
int32_t vb6_UC_ScaleWidthOf(void* inst);
int32_t vb6_UC_ScaleHeightOf(void* inst);

// --- uc_host_window.c ---
// wndproc 内的每个 WM_PAINT/事件分支都要 push/pop 宿主状态，dumpFormComposite
// 与 HostCreate 也复用同一对函数，故这两个窗口族符号同样要外部链接。
void vb6_uc_gdiplusInit(void);
void vb6_uc_registerClass(HINSTANCE hInst);

// --- uc_hostmodel.c ---
vb6_HostObjRec* vb6_ho_find(const void* hwnd);
vb6_HostObjRec* vb6_ho_findInstance(const void* inst);   /* 账 #305 282: 只认无窗宿主那一档 */
// czUI fix: 宿主对象 IDispatch 包装器（定义在 uc_hostmodel.c；
// WrapHostObject 由生成代码调用，UnwrapHost 供 GetProp/SetProp/Call 透明解包）
void* vb6_UC_WrapHostObject(void* obj);
void* vb6_UC_UnwrapHost(void* obj);

// --- 判定辅助（uc_controls.c / uc_collection.c 提供）---
int32_t vb6_uc_ptrReadable(const void* p, size_t n);
int32_t vb6_uc_isControls(const void* p);
int32_t vb6_uc_isFont(const void* p);
int32_t vb6_UC_IsFont(const void* p);   /* b944: 带代际缓存的字体身份判定 */
int32_t vb6_uc_isColl(const void* p);

// --- 查表 / 构造辅助 ---
vb6_ComIface_Font* vb6_uc_fontOf(void* p);       // uc_controls.c
vb6_UCControls* vb6_uc_newControls(void* formHwnd);  // uc_controls.c
// --- Fix <vbeclipse> rev14: Controls 集合 (Add/Item/Remove/Count) ---
// 单例 + 归属窗口 + 对象形态查找 + 动态增删, 定义见 uc_controls.c
void* vb6_UC_Controls(void);
// 账 #305 第373刀: `SomeUC.ContainedControls` 的接收者绑定版本 (self = UC 实例或宿主 HWND)。
// 发码侧见 CCodeGen::hostPseudoRtlSymbol; 归属窗口按 self 求, 给不出才回落 vb6_ucCurrent。
void* vb6_UC_ContainedControls(void* self);
// 账 #257: UserControl.ParentControls —— VB6 语义是**容器**(父)的控件集合, 不是本 UC 自己
// 的子控件。单例的 formHwnd 每次取用时现算成 GetParent(当前 UC 宿主窗口)。
void* vb6_UC_ParentControls(void);
void* vb6_UC_ControlsOwnHwnd(void* coll);
void* vb6_UC_ControlsItemObj(void* coll, int32_t index);
void* vb6_UC_ControlsItemObjByName(void* coll, const wchar_t* name);
void* vb6_UC_ControlsAdd(void* coll, const wchar_t* progId, const wchar_t* name);

/* 账 #305 第388刀 (VB.ComboBox 自绘下拉镜像): 给 Controls.Add("VB.ComboBox",...)
 * 建出来的原生 combo 装一条 comctl32 subclass, 拦 native combo 的
 * WM_CTLCOLORLISTBOX → 藏 native ComboLBox → 在同 UC parent 下找一枚有 items 的
 * LISTBOX sibling (VB6 CheckBoxCombo 类 UC 的设计意图) → SetParent 到桌面 +
 * SetWindowPos HWND_TOPMOST 弹在 combo 下方 + SetFocus, 焦点丢失 SW_HIDE。
 * 独立文件 uc_combo_mirror388.c (避开 check_com_latebind_guard R17 关于 uc_controls.c
 * 的 vb6_ControlMove 唯一收口约束, 本刀动的是原生 ComboLBox 与 top-level 弹窗)。 */
void vb6_UC_AttachComboMirror388(void* comboHwnd, void* ucHost);
/* 账 #305 第390刀: owner-draw 勾选框。LBS_OWNERDRAWFIXED 的 WM_DRAWITEM 仍落在 UC 宿主,
 * 这条入口让宿主先问一句"是不是下拉弹窗那枚列表", 是就转给弹窗宿主画 (返回 1 = 已认领)。 */
int vb6_UC_ComboPopupOwnerDraw390(void* ucHost, unsigned msg, void* lparam);
/* 账 #305 第391刀: combo 自然 undrop 的 CBN_CLOSEUP 收起下拉镜像 (UC 宿主 WM_COMMAND 里调)。 */
int vb6_UC_ComboPopupCloseUp391(void* ucHost, unsigned msg, unsigned wparam, void* lparam);
int32_t vb6_UC_ControlsRemove(void* coll, void* obj, const wchar_t* name);

// --- 变体工具（uc_hostmodel.c 定义，uc_collection.c 依赖 setVariantEmpty）---
void vb6_ho_setVariantEmpty(vb6_VARIANT* out);
void vb6_ho_setVariantLong(vb6_VARIANT* out, int32_t v);
/* 第三百六十四刀: Boolean 档（字体四个成员与 vb6com_invoke.c 那一路同答）。 */
void vb6_ho_setVariantBool(vb6_VARIANT* out, int32_t v);
void vb6_ho_setVariantBstr(vb6_VARIANT* out, BSTR s);
void vb6_ho_setVariantDouble(vb6_VARIANT* out, double v);
/* b733 (第三十二刀): Single 档 —— 晚绑定读 CurrentX / CurrentY 时与**强类型**那一路
   同型 (vb6_GetCurrentX / vb6_GetCurrentY 的 RTL 出口是 float ⇒ 强类型侧是 Single),
   免得同一个事实有两个答复 (强类型 Single / 晚绑定 Long)。 */
void vb6_ho_setVariantSingle(vb6_VARIANT* out, float v);
void vb6_ho_setVariantDispatch(vb6_VARIANT* out, void* p);
// Fix <vbeclipse> rev14: 真 VT_DISPATCH 版本 (Controls.Item/Add 返回工程内 UC 用)
void vb6_ho_setVariantObject(vb6_VARIANT* out, void* p);
int32_t vb6_ho_variantToLong(const vb6_VARIANT* v);
double vb6_ho_variantToDouble(const vb6_VARIANT* v);
BSTR vb6_ho_variantToBstr(const vb6_VARIANT* v);

// --- Fix 148: OCX 真宿主辅助 (vb6forms_axcontainer.c 调用；实现分散在各 uc 族) ---
// 按 VB6 名查找控件: Controls("txtDoc(0)") 语义, 供容器/控件对象模型 SetParent 重新父化
void* vb6_UC_ControlsItemByName(void* coll, const wchar_t* name, int32_t tabIdx);  // uc_controls.c
// 宿主对象登记表只读访问器 (uc_hostmodel.c)
int32_t vb6_HostObj_GetIndex(void* hwnd);
const wchar_t* vb6_HostObj_GetTypeName(void* hwnd);
const wchar_t* vb6_HostObj_GetName(void* hwnd);
int32_t vb6_HostObj_Count(void);
void* vb6_HostObj_At(int32_t i);

// --- Fix 113h/Fix 123 调试辅助（uc_debug.c 定义，uc_host_window.c 的 WM_PAINT 依赖）---
// 离屏 DIB 工具 + 整窗合成 dump；未设环境变量 C3_UC_DUMPDIR 时不会被调用。
// 账 #305 第二百九十二刀: AutoRedraw 持久表面 (uc_host_window.c 定义)
HDC  vb6_uc_autoRedrawDC(vb6_UCRec* r);
void vb6_uc_autoRedrawSet(vb6_UCRec* r, int32_t on);
void vb6_uc_autoRedrawCls(vb6_UCRec* r);
void vb6_uc_dibCreate(vb6_UCDib* d, HDC refDC, int32_t w, int32_t h);
void vb6_uc_dibSaveBmp(const vb6_UCDib* d, const char* path);
void vb6_uc_dibDestroy(vb6_UCDib* d);
void vb6_uc_dumpFormComposite(HWND root, const char* dumpDir);
extern int32_t vb6_ucDumpSeq;   // dump 文件序号

// --- 账 #173 census: 内建 Collection 的成员面（uc_collection.c 定义）---
// 以前这一族**没有集中声明** —— `uc_hostmodel_call.inc` / `uc_hostmodel_getprop.inc`
// 直接调它们，MSVC 只给 C4013「未定义；假设外部返回 int」就放过。今天这些函数
// 返回 void/int32_t，按 int 假设**恰好**不出错；但同一族的 `vb6_VariantToDouble`
// （返回 double）在 x86 上因此把 x87 栈漏成溢出 —— 症状出现在完全不相干的算术里
// （见 vb6com_internal.h 那条注释）。所以这里按**真实签名**登记，不留给编译器猜。
void    vb6_Collection_Add(void* coll, const void* winVar);
void    vb6_Collection_AddKeyed(void* coll, const void* winVar, const wchar_t* key);
void    vb6_Collection_AddAt(void* coll, const void* winVar, int32_t pos1);
void    vb6_Collection_AddKeyedAt(void* coll, const void* winVar, const wchar_t* key, int32_t pos1);
void    vb6_Collection_Remove(void* coll, int32_t idx1);
void    vb6_Collection_RemoveByKey(void* coll, const wchar_t* key);
void    vb6_Collection_Item(void* coll, int32_t idx1, void* outV);
int32_t vb6_Collection_ItemByKey(void* coll, const wchar_t* key, void* outV);
int32_t vb6_Collection_Count(void* coll);

// --- 窗体 AutoRedraw 持久表面上的 PaintPicture/Image/Picture (vb6forms_picture_prop.c) ---
// VB6: 窗体的 PaintPicture 画进 AutoRedraw 记忆位图; Image 把该位图当 StdPicture 交出;
// Picture 设背景图 (AutoRedraw 时同样落进记忆位图, 0,0 原尺寸)。
void vb6_FormSetAutoRedraw(void* hwnd, int32_t val);
void vb6_FormPaintPictureAt(void* hwnd, int argc, void** argv);
void vb6_FormSetPictureProp(void* hwnd, const void* variant);
void vb6_FormSetIconProp(void* hwnd, const void* variant);        /* 账 b750: Form.Icon 写 (Nothing→清) */
void vb6_FormSetMouseIconProp(void* hwnd, const void* variant);   /* 账 b750: Form.MouseIcon 写 (Nothing→清) */
void* vb6_FormGetImagePicture(void* hwnd);

#ifdef __cplusplus
} // extern "C"
#endif

#endif // VB6C3_VB6FORMS_UC_INTERNAL_H
