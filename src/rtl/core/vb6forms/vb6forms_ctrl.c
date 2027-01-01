// vb6forms_ctrl.c - vb6forms 模块拆分: 控件通用属性 + 字体 + 颜色
// 由 vb6forms.c 按控件/窗体功能家族拆分而来 (纯搬移, 零行为改动)

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <shellapi.h>
#include <commctrl.h>
#endif

#include "vb6forms.h"
#include "vb6forms_internal.h"
#include <stdio.h>
#include <stdarg.h>

#include <stdlib.h>   /* malloc, free */
#include <oleauto.h>  /* SysAllocString, BSTR */
#include <olectl.h>   /* IPicture, OleLoadPicture, OLE_HANDLE */


// ============================================================
// 控件属性读写 (P7.5)
// ============================================================

/* 账 (Outlook2013 主区 Report 盖住 Calendar): VB6 的 Visible / Enabled / 几何 /
   Move 是**容器 Extender**的账, 落的都是控件自己那个窗口。原生控件这里拿到的
   就是 HWND; OCX 控件拿到的是控件对象 (IDispatch*, 即生成码里的 vb6_hwnd_<name>)
   —— IsWindow() 判假, 从前下面每个出口都静默不动作。这一位把它换回窗口。 */
static void* vb6_CtlWin(void* h) {
    if (!h) return NULL;
    if (IsWindow((HWND)h)) return h;
    return vb6_OcxHost_WindowOf(h);
}

/* 临时追踪 (C3_GEOM_TRACE=1): 定位 frmPaneCalendar 的宽度换算 */
static int vb6_geomTrace(void) {
    static int t = -1;
    if (t < 0) t = GetEnvironmentVariableW(L"C3_GEOM_TRACE", NULL, 0) > 0;
    return t;
}
static void vb6_geomLog(const char* what, void* ctl, void* win, int a, int b, int c) {
    if (!vb6_geomTrace()) return;
    fprintf(stderr, "[C3_GEOM] %s ctl=%p win=%p a=%d b=%d c=%d\n", what, ctl, win, a, b, c);
    fflush(stderr);
}

wchar_t* vb6_GetControlText(void* hwnd) {
    if (!hwnd) return NULL;
    HWND h = (HWND)hwnd;
    int len = GetWindowTextLengthW(h);
    if (len <= 0) {
        // 返回空BSTR
        WCHAR empty[] = {0};
        return SysAllocString(empty);
    }
    WCHAR* buf = (WCHAR*)malloc((len + 1) * sizeof(WCHAR));
    if (!buf) return NULL;
    GetWindowTextW(h, buf, len + 1);
    BSTR bstr = SysAllocString(buf);
    free(buf);
    return (void*)bstr;
}

void vb6_SetControlText(void* hwnd, void* bstr) {
    if (!hwnd) return;
    // 支持BSTR和char*两种输入
    if (bstr) {
        // 尝试作为BSTR处理 (VB6字符串)
        BSTR bs = (BSTR)bstr;
        SetWindowTextW((HWND)hwnd, bs);
        /* Transparent Label (BackStyle=0): the static control draws text without
         * erasing its background.  When the caption changes (e.g. FrmBandwidth
         * traffic numbers), old glyphs stay visible unless the parent repaints
         * the label's rect first. */
        if (GetPropW((HWND)hwnd, L"VB6_BackStyle0")) {
            HWND parT = GetParent((HWND)hwnd);
            if (parT) {
                RECT rcLbl;
                if (GetWindowRect((HWND)hwnd, &rcLbl)) {
                    POINT pts[2] = {{rcLbl.left, rcLbl.top}, {rcLbl.right, rcLbl.bottom}};
                    MapWindowPoints(NULL, parT, pts, 2);
                    RECT rcPar = {pts[0].x, pts[0].y, pts[1].x, pts[1].y};
                    InvalidateRect(parT, &rcPar, TRUE);
                }
            }
            InvalidateRect((HWND)hwnd, NULL, TRUE);
        }
        extern void vb6_MDI_UpdateFrameCaption(void* child);
        vb6_MDI_UpdateFrameCaption(hwnd);   /* MDI 子窗 Caption → 合并到 MDI 框架标题 */
        // Label AutoSize=-1: 按新标题实际宽度调整静态框宽度 (否则 .ctl 里
        // 只给了 90 缇宽度的 lblTitle 会把 "关于软件" 裁得只剩 1 个像素)。
        if (GetPropW((HWND)hwnd, L"VB6_AutoSize")) {
            HDC dc = GetDC((HWND)hwnd);
            if (dc) {
                HFONT f = vb6_ControlFont((HWND)hwnd);
                HGDIOBJ old = f ? SelectObject(dc, f) : NULL;
                RECT rc = {0, 0, 0, 0};
                int n = bs ? (int)wcslen(bs) : 0;
                DrawTextW(dc, bs, n, &rc, DT_CALCRECT | DT_SINGLELINE | DT_NOPREFIX);
                if (old) SelectObject(dc, old);
                ReleaseDC((HWND)hwnd, dc);
                int w = rc.right - rc.left + 2;
                if (w < 2) w = 2;
                /* 只改宽度: 必须保留当前窗口高度, 传 0 会把标签压成 0 高不可见 */
                RECT cur = {0, 0, 0, 0};
                GetWindowRect((HWND)hwnd, &cur);
                int hh = cur.bottom - cur.top;
                SetWindowPos((HWND)hwnd, NULL, 0, 0, w, hh,
                             SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
            }
        }
    }
}

// 账 (C3 事件语义): 「正在建控件」的闸（声明见 vb6forms_prop.h）。
// 生成码在 CreateControls 起/止各发一次；这里只认**根窗**（控件在 Frame 里也查得到窗体）。
static const wchar_t* kFormLoadingProp = L"VB6_Form_Loading";

void vb6_Form_SetLoading(void* hwndForm, int loading) {
    if (!hwndForm) return;
    SetPropW((HWND)hwndForm, kFormLoadingProp, (HANDLE)(INT_PTR)(loading ? 2 : 1));
}

int vb6_Form_IsLoading(void* hwndAny) {
    HWND w = (HWND)hwndAny;
    HANDLE h;
    if (!w || !IsWindow(w)) return 0;
    w = GetAncestor(w, GA_ROOT);
    if (!w) return 0;
    h = GetPropW(w, kFormLoadingProp);
    if (!h) return 0;                 /* 没标记 = 运行期 */
    return (INT_PTR)h == 2;
}

int vb6_GetCheckValue(void* hwnd) {
    if (!hwnd) return 0;
    LRESULT state = SendMessageW((HWND)hwnd, BM_GETCHECK, 0, 0);
    return (int)state;  // BST_UNCHECKED=0, BST_CHECKED=1, BST_INDETERMINATE=2
}

void vb6_SetCheckValue(void* hwnd, int value) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    int oldState = (int)SendMessageW(hw, BM_GETCHECK, 0, 0);
    SendMessageW(hw, BM_SETCHECK, (WPARAM)value, 0);
    /* 实测（.temp/evprobe，真 VB6）：CheckBox 的 Click 只在 Value **真变化**时发
       （0→1、1→2 都发），同值赋值静默；设计期灌值也不发（vb6_Form_IsLoading 闸）。
       通知走原生通道：给父窗发 WM_COMMAND/BN_CLICKED，id 取创建时的 hMenu。 */
    if (oldState != value && !vb6_Form_IsLoading(hw)) {
        HWND parent = GetParent(hw);
        if (parent)
            SendMessageW(parent, WM_COMMAND,
                         MAKEWPARAM((WORD)GetDlgCtrlID(hw), BN_CLICKED), (LPARAM)hw);
    }
}

// 账 #128-b: OptionButton 的 Value 在 VB6 是 **Boolean**，而 CheckBox 的是 **三态 Integer**
// (0/1/2) —— 两边原先共用上面那一对。共用不能翻类型：把 getter 改成答 -1 会把 CheckBox 的
// 2(灰) 那档吃掉，把 setter 改成"非 0 就 -1"更糟 —— **BM_SETCHECK 只认 0/1/2**，
// 递 -1 进去按钮状态直接坏掉。所以这里单开一对：读把 BST_CHECKED 映射成 VB6 的 True(-1)，
// 写把任意非 0 折回 BST_CHECKED(1)。
int vb6_GetOptionValue(void* hwnd) {
    if (!hwnd) return 0;
    return (SendMessageW((HWND)hwnd, BM_GETCHECK, 0, 0) == BST_CHECKED) ? -1 : 0;
}

void vb6_SetOptionValue(void* hwnd, int value) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    int oldOn = (SendMessageW(hw, BM_GETCHECK, 0, 0) == BST_CHECKED) ? 1 : 0;
    int newOn = value ? 1 : 0;
    SendMessageW(hw, BM_SETCHECK, (WPARAM)(newOn ? BST_CHECKED : BST_UNCHECKED), 0);
    /* 实测（.temp/evprobe，真 VB6）：OptionButton 只在 False→True 这一跳发 Click；
       True→True 与 True→False 都不发（与 CheckBox「任何真变化都发」不同）。 */
    if (newOn && !oldOn && !vb6_Form_IsLoading(hw)) {
        HWND parent = GetParent(hw);
        if (parent)
            SendMessageW(parent, WM_COMMAND,
                         MAKEWPARAM((WORD)GetDlgCtrlID(hw), BN_CLICKED), (LPARAM)hw);
    }
}

// CommandButton.Value 在 VB6 是 Boolean：默认属性/控件值是 Value（不是 Caption）。
// 读：按下态返回 True(-1)；写：非 0 等价于触发一次 Click（发 BN_CLICKED，事件链与
// 鼠标点击/BM_CLICK 相同，由窗体 WndProc 统一派发给 _Click 处理器）。
int vb6_GetCommandValue(void* hwnd) {
    if (!hwnd) return 0;
    return (SendMessageW((HWND)hwnd, BM_GETSTATE, 0, 0) & BST_PUSHED) ? -1 : 0;
}

void vb6_SetCommandValue(void* hwnd, int value) {
    if (!hwnd || !value) return;
    HWND hw = (HWND)hwnd;
    if (vb6_Form_IsLoading(hw)) return;
    HWND parent = GetParent(hw);
    if (parent) {
        SendMessageW(parent, WM_COMMAND,
                     MAKEWPARAM((WORD)GetDlgCtrlID(hw), BN_CLICKED), (LPARAM)hw);
    }
}

int vb6_GetControlVisible(void* hwnd) {
    void* ctlObj = hwnd;
    int32_t vis = 0;
    if (vb6_OcxHost_GetVisible(ctlObj, &vis))
        return vis ? -1 : 0;   /* OCX 控件: 站点标记 / 控件窗口可见性 */
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return 0;
    return IsWindowVisible((HWND)hwnd) ? -1 : 0;  // VB6: True=-1
}

extern int vb6_UC_RepaintChildBackdrop(void* childHwnd);

void vb6_SetControlVisible(void* hwnd, int visible) {
    void* ctlObj = hwnd;
    if (vb6_OcxHost_SetVisible(ctlObj, visible ? 1 : 0))
        return;   /* OCX 控件: 有窗口 ShowWindow, windowless 只改站点标记 */
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return;
    if (visible) {
        /* b979 (AnimatedChart lblInfo): UC 宿主 (WS_CLIPCHILDREN) 里的透明 Label
           (BackStyle=0) 不能在 Show 时同步贴底色/UpdateWindow —— DrawChart 会在
           画完之前先 `lblInfo.Visible = True`，此刻宿主 AutoRedraw 表面刚 Cls 成
           空白，同步落一帧就会把白色底盒直接糊到屏幕上（hover 时闪白，等下一次
           宿主 WM_PAINT 才消失）。这里只显示窗口并让宿主失效排队重绘；底色与文字
           统一由宿主 WM_PAINT 末尾的 vb6_uc_syncTransparentLabels 按最终表面补齐。
           普通控件/普通窗体维持原路径。 */
        HWND h = (HWND)hwnd;
        HWND par = GetParent(h);
        wchar_t pc[64] = {0};
        if (par && GetPropW(h, L"VB6_BackStyle0")) GetClassNameW(par, pc, 64);
        if (par && _wcsicmp(pc, L"VB6_UserControlHost") == 0) {
            ShowWindow(h, SW_SHOW);
            InvalidateRect(par, NULL, FALSE);
        } else {
            ShowWindow(h, SW_SHOW);
            InvalidateRect(h, NULL, TRUE);
            UpdateWindow(h);
        }
    } else {
        ShowWindow((HWND)hwnd, SW_HIDE);
    }
}

int vb6_GetControlEnabled(void* hwnd) {
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return 0;
    return IsWindowEnabled((HWND)hwnd) ? -1 : 0;  // VB6: True=-1
}

/* UserControl 宿主: 窗口 Enabled 之外还要同步 r->enabled, 否则
 * `UserControl.Enabled` (绘制里判禁用配色那一句) 读到的还是 -1。
 * 见 uc_host.c::vb6_UC_SetHostEnabled。 */
extern void vb6_UC_SetHostEnabled(void* hwnd, int enabled);

void vb6_SetControlEnabled(void* hwnd, int enabled) {
    if (!hwnd) return;
    void* ctlWin = vb6_CtlWin(hwnd);
    if (ctlWin) EnableWindow((HWND)ctlWin, enabled ? TRUE : FALSE);
    /* 用**原始**参数: 无窗 UC 的槽里装的是实例指针, vb6_CtlWin 会答 NULL,
     * 但那一枚实例记录照样要同步。 */
    vb6_UC_SetHostEnabled(hwnd, enabled);
}

// C29-SL-l（账 #143）：VB6 的 `控件.SetFocus`。原生就一句 SetFocus(hwnd) —— 它动的是**本线程
// 输入队列里的焦点**，与窗口可见/激活无关，所以无头跑里照样有效（C29-SL-g 的 SimStdEvent
// kind=4 走的就是这一句，实测会发出 WM_SETFOCUS 并点亮控件自己的 _GotFocus）。
// 拿不到焦点的那几种（控件被禁用、窗口不属于本线程）原生就是回 NULL 什么都不做，
// 本项目**不伪造、不重试** —— 真 VB6 在那里是 raise 一个错误号，而我们还没有运行期错误面。
void vb6_SetControlFocus(void* hwnd) {
    if (!hwnd) return;
    SetFocus((HWND)hwnd);
}

// 窗体裸名 `ZOrder`（= `Me.ZOrder`，见 vb6forms_prop.h 的声明注释）：只动 z 序。
// HWND_TOP / HWND_BOTTOM 分别在"同属非置顶"的一档里插到最前/最后；SWP_NOACTIVATE 保证
// 不提窗体的激活态 —— VB6 的 Form.ZOrder 也不改变焦点。
void vb6_FormZOrder(void* hwnd, int position) {
    if (!hwnd) return;
    SetWindowPos((HWND)hwnd, position == 1 ? HWND_BOTTOM : HWND_TOP,
                 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
}

// 控件/窗体语言级方法 `obj.ZOrder [position]`（0=置顶，缺省；1=置底）。
// 与 vb6_FormZOrder 同一口径：只动 z 序，不激活、不移动、不改尺寸。
// 入参可能是 **OCX 控件对象**（生成码里的 `vb6_hwnd_<name>` 对 OCX 是 IDispatch*，
// IsWindow 判假）—— 与 vb6_ControlMove 一样先换回代表窗，再按兄弟窗排序。
// 账 (GUISample 滚动条刀)：`ScrollBarVertical.ZOrder 0` / `ScrollBarHorizontal.ZOrder 0`
// 此前落通用晚绑定（vb6_ComGetObjectProp(hwnd, L"ZOrder") 在 HWND/Extender 上都取不到
// 对象 → vb6_ComCallObject(NULL, …) 静默不动作），于是两枚 Codejock ScrollBar 一直被
// SyntaxEdit 整块盖住（实测像素：编辑器底 #F6F6F6 铺满本应是滚动条的 x=1600..1667 列）。
void vb6_ControlZOrder(void* hwnd, int position) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) {
        /* windowless OCX: 站点没有独立窗口可抬 —— 交给站点账本（真 VB6 这里靠
           IDeferredCommand/z 序属性，本项目暂无 windowless 的 z 序需求，交回不打补丁） */
        (void)ctlObj;
        return;
    }
    SetWindowPos((HWND)hwnd, position == 1 ? HWND_BOTTOM : HWND_TOP,
                 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
}

/* 账 #171（C29-FS-h）：单选钮的 `Click` 只在「这一枚真被选中」时才算数。见 vb6forms_prop.h 的注释。
   非单选钮一律放行 —— 这一处是那条口径的**唯一**落点，发码侧只对 OptionButton 的 arm 调它。 */
int vb6_RadioClickCounts(void* hwndFrom) {
    HWND h = (HWND)hwndFrom;
    if (!h || !IsWindow(h)) return 1;
    if ((GetWindowLongW(h, GWL_STYLE) & BS_TYPEMASK) != BS_AUTORADIOBUTTON) return 1;
    return (SendMessageW(h, BM_GETCHECK, 0, 0) == BST_CHECKED) ? 1 : 0;
}
/* 账 #175: 位置/尺寸属性的单位 = **所在容器的 ScaleMode** (VB6 语义), 不是恒为缇。
   此前这八个点位 + vb6_ControlMove 全按缇, 而 .ctl 一律声明 3=Pixel ⇒ 像素型
   UserControl 里"读来的数"和"写回去的数"彼此自洽, 却与 ScaleWidth/绘图 DC 差 15 倍。
   容器是窗体时 vb6_ContainerScaleMode 给 1 (缇), 与改动前逐字节等价。 */

// 容器 ScaleMode 的唯一取法: UserControl 宿主窗口 → 它 .ctl 声明的 ScaleMode;
// 窗体 → 窗体的 VB6_ScaleMode 属性 (缺省 1=缇); 非窗口 (NULL) → 1。
// 账 #305 第297刀: 「**哪一窗算容器**」不再由调用方拿 GetParent 现答, 改问
// vb6_UC_ContainerWindowOf (实测漂过: band 里的控件父窗有两种答案 ⇒ 同一发四档数
// 一会按像素折、一会按缇折)。第299刀起那位主人第一问**创建期戳下的 authored 容器**,
// 不再凭运行时的名册或现父窗猜; 读数与那条未结的「档」问一起在 uc_host.c 那位主人头上)。
int32_t vb6_ContainerScaleMode(void* hwndParent) {
    int32_t m = vb6_UC_WindowScaleMode(hwndParent);
    if (m) return m;
    return vb6_GetScaleMode(hwndParent);
}

// 账 #175: 窗口**自身**的 ScaleMode (ScaleWidth/ScaleHeight/CurrentX 那一族读法的单位)。
int32_t vb6_WindowScaleModeSelf(void* hwnd) {
    int32_t m = vb6_UC_WindowScaleMode(hwnd);
    if (m) return m;
    return vb6_GetScaleMode(hwnd);
}

/* 账 #230: 控件几何的 **VB 侧读数**。
   VB6 的 Left/Top/Width/Height 是属性值，不是窗口位置的投影：写 1007 就读回 1007，
   哪怕窗口只能落在 67 像素（= 1005 缇）上。此前这四个 getter 一律现问 GetWindowRect
   再折算 ⇒ 每一次读写都掉一个 1/15 的量化坑（写 5000 读回 4995），而且 .frm 里的设计值
   也一样被重算 —— 语料实测 **238 处**设计几何值不是 15 的倍数（NewTab-test 86 处、
   ctrlslider 22 处、btnfocus 15 处…，多半是在 120 DPI 上排出来的），今天没有一处读得回
   当初写进去的那个数。
   存的是 (数, 写它时容器的 ScaleMode)。两道闸决定用它还是退回投影：
     · 容器的 ScaleMode 换过 ⇒ 那个数已经不代表同一件事了 ⇒ 投影
       （VB6 在切换 ScaleMode 之后交回新单位的数 —— 探针 G10/G11 钉住这一头）；
     · 按存着的数换算出来的像素 ≠ 窗口现在的像素 ⇒ **别人**挪过这枚窗口
       （ComboBox 建窗时自己补下拉高度、PictureBox AutoSize、SSTab 翻页排版…，
        这类点位不列清单，靠这一问自愈）⇒ 投影。
   窗口属性名各一档（账 #185 那一课：一层一个名字，别拿同名槽位互相挤掉）。
   值存 2v+1：它恒为奇数 ⇒ 永远不会是 0，而 SetPropW(…,0) 等于删属性（账 #107）。 */
static const wchar_t* vb6_GeomSlotName(int slot) {
    switch (slot) {
        case VB6_GEOM_LEFT:  return L"VB6_GeomL";
        case VB6_GEOM_TOP:   return L"VB6_GeomT";
        case VB6_GEOM_WIDTH: return L"VB6_GeomW";
        default:             return L"VB6_GeomH";
    }
}

void vb6_GeomCacheWrite(void* hwnd, int slot, int value, int32_t mode) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_GeomMode", (HANDLE)(INT_PTR)(mode + 1));
    SetPropW((HWND)hwnd, vb6_GeomSlotName(slot), (HANDLE)(INT_PTR)((INT_PTR)value * 2 + 1));
}

double vb6_GeomCacheRead(void* hwnd, int slot, int actualPx, int32_t mode, double fallback) {
    if (!hwnd) return fallback;
    HANDLE hm = GetPropW((HWND)hwnd, L"VB6_GeomMode");
    if (!hm) return fallback;
    if ((int32_t)(INT_PTR)hm - 1 != mode) return fallback;
    HANDLE hv = GetPropW((HWND)hwnd, vb6_GeomSlotName(slot));
    if (!hv) return fallback;
    int v = (int)(((INT_PTR)hv - 1) / 2);
    /* b956: 控件窗口被原生 SetWindowPos/ShowWindow 收成 0x0 时（ComBoxGrid
       HideDropDown 末尾 `SetWindowPos(..., 0,0,0,0, SWP_HIDEWINDOW)` 就会），
       VB 侧属性 Width/Height/Top/Left 仍保持上次赋值，不该把 0 像素投影当成
       "别人挪过" 而回落成 0 —— 否则再次打开用 `Width/12` 算出 0 尺寸的下拉框。
       仅 0 像素这一档保留缓存值；非零尺寸仍按投影口径自愈。 */
    if (actualPx == 0) return (double)v;
    /* slot & 1 = 竖直那一轴（TOP/HEIGHT 都是奇数档），与下面各 getter 传 vert 的口径一致 */
    if (vb6_ScaleUserToPx((double)v, mode, slot & 1) != actualPx) return fallback;
    return (double)v;
}

double vb6_GetControlLeft(void* hwnd) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return vb6_OcxHost_GetUserCoord(ctlObj, VB6_GEOM_LEFT);   /* windowless: 站点账本 */
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    POINT pt = { rc.left, rc.top };
    ScreenToClient(GetParent((HWND)hwnd), &pt);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    double r0 = vb6_GeomCacheRead(hwnd, VB6_GEOM_LEFT, pt.x, cm,
                             vb6_ScalePxToUser((double)pt.x, cm, 0));
    vb6_geomLog("GetLeft", ctlObj, hwnd, pt.x, cm, (int)r0);
    return r0;
}

void vb6_SetControlLeft(void* hwnd, double left) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) {
        int32_t r[4]; void* form = NULL;
        if (vb6_OcxHost_GetRect(ctlObj, r, &form))
            vb6_OcxHost_SetRect(ctlObj, (int32_t)vb6_ScaleUserToPx((double)left,
                               vb6_ContainerScaleMode(form), 0), 0, 0, 0, 1);
        return;
    }
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    POINT pt = { rc.left, rc.top };
    ScreenToClient(GetParent((HWND)hwnd), &pt);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    SetWindowPos((HWND)hwnd, NULL, vb6_ScaleUserToPx((double)left, cm, 0),
                 pt.y, 0, 0, SWP_NOSIZE | SWP_NOZORDER);
    vb6_OcxHost_SyncRects(ctlObj);
    vb6_GeomCacheWrite(hwnd, VB6_GEOM_LEFT, (int)left, cm);
}

double vb6_GetControlTop(void* hwnd) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return vb6_OcxHost_GetUserCoord(ctlObj, VB6_GEOM_TOP);   /* windowless: 站点账本 */
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    POINT pt = { rc.left, rc.top };
    ScreenToClient(GetParent((HWND)hwnd), &pt);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    return vb6_GeomCacheRead(hwnd, VB6_GEOM_TOP, pt.y, cm,
                             vb6_ScalePxToUser((double)pt.y, cm, 1));
}

void vb6_SetControlTop(void* hwnd, double top) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) {
        int32_t r[4]; void* form = NULL;
        if (vb6_OcxHost_GetRect(ctlObj, r, &form))
            vb6_OcxHost_SetRect(ctlObj, 0, (int32_t)vb6_ScaleUserToPx((double)top,
                               vb6_ContainerScaleMode(form), 1), 0, 0, 2);
        return;
    }
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    POINT pt = { rc.left, rc.top };
    ScreenToClient(GetParent((HWND)hwnd), &pt);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    SetWindowPos((HWND)hwnd, NULL, pt.x,
                 vb6_ScaleUserToPx((double)top, cm, 1),
                 0, 0, SWP_NOSIZE | SWP_NOZORDER);
    vb6_OcxHost_SyncRects(ctlObj);
    vb6_GeomCacheWrite(hwnd, VB6_GEOM_TOP, (int)top, cm);
}

double vb6_GetControlWidth(void* hwnd) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return vb6_OcxHost_GetUserCoord(ctlObj, VB6_GEOM_WIDTH);   /* windowless: 站点账本 */
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    int px = rc.right - rc.left;
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    double r2 = vb6_GeomCacheRead(hwnd, VB6_GEOM_WIDTH, px, cm,
                             vb6_ScalePxToUser((double)px, cm, 0));
    vb6_geomLog("GetWidth", ctlObj, hwnd, px, cm, (int)r2);
    return r2;
}

void vb6_SetControlWidth(void* hwnd, double width) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) {
        int32_t r[4]; void* form = NULL;
        if (vb6_OcxHost_GetRect(ctlObj, r, &form)) {
            vb6_geomLog("SetWidth(less)", ctlObj, NULL, width, vb6_ContainerScaleMode(form), 0);
            vb6_OcxHost_SetRect(ctlObj, 0, 0, (int32_t)vb6_ScaleUserToPx((double)width,
                               vb6_ContainerScaleMode(form), 0), 0, 4);
        }
        return;
    }
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    vb6_geomLog("SetWidth", ctlObj, hwnd, width, cm, 0);
    SetWindowPos((HWND)hwnd, NULL, 0, 0,
                 vb6_ScaleUserToPx((double)width, cm, 0),
                 rc.bottom - rc.top, SWP_NOMOVE | SWP_NOZORDER);
    vb6_OcxHost_SyncRects(ctlObj);
    vb6_GeomCacheWrite(hwnd, VB6_GEOM_WIDTH, (int)width, cm);
    /* czUI fix (3DMenu 方块): AutoRedraw 控件运行时改 Width 时, VB6 会按新客户区
     * 重建持久位图, 这里此前不动 ARDC —— 3DMenu 的 ImgMenuBack (AutoSize+AutoRedraw,
     * Form_Load 里 .Width = ImgMenu(0).Width) 窗口已 127x127 而 ARDC 停在设计期
     * 25x25, RuotaMenu/Timer_Shift 抓贴 127x127 背景全被裁成左上 25x25, 再贴回
     * 图标左上角就是"缺一块背景色方块"。有 ARDC 就按新客户区重建。 */
    if (GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC")) vb6_AutoRedrawRefit(hwnd);
}

double vb6_GetControlHeight(void* hwnd) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) return vb6_OcxHost_GetUserCoord(ctlObj, VB6_GEOM_HEIGHT);   /* windowless: 站点账本 */
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    int px = rc.bottom - rc.top;
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    return vb6_GeomCacheRead(hwnd, VB6_GEOM_HEIGHT, px, cm,
                             vb6_ScalePxToUser((double)px, cm, 1));
}

void vb6_SetControlHeight(void* hwnd, double height) {
    void* ctlObj = hwnd;
    hwnd = vb6_CtlWin(hwnd);
    if (!hwnd) {
        int32_t r[4]; void* form = NULL;
        if (vb6_OcxHost_GetRect(ctlObj, r, &form))
            vb6_OcxHost_SetRect(ctlObj, 0, 0, 0, (int32_t)vb6_ScaleUserToPx((double)height,
                               vb6_ContainerScaleMode(form), 1), 8);
        return;
    }
    RECT rc;
    GetWindowRect((HWND)hwnd, &rc);
    int32_t cm = vb6_ContainerScaleMode(vb6_UC_ContainerWindowOf(hwnd));
    SetWindowPos((HWND)hwnd, NULL, 0, 0, rc.right - rc.left,
                 vb6_ScaleUserToPx((double)height, cm, 1),
                 SWP_NOMOVE | SWP_NOZORDER);
    vb6_OcxHost_SyncRects(ctlObj);
    vb6_GeomCacheWrite(hwnd, VB6_GEOM_HEIGHT, (int)height, cm);
    /* czUI fix: 同 vb6_SetControlWidth —— 运行时改 Height 也要重建 ARDC。 */
    if (GetPropW((HWND)hwnd, L"VB6_AutoRedrawDC")) vb6_AutoRedrawRefit(hwnd);
}

// Fix 162a-extlist: VB6 `obj.Move Left[, Top[, Width[, Height]]]` —— 语言级方法
// (Form/控件通用), 之前落 vb6_ComGetObjectProp(hwnd, L"Move") 必失败, 导致
// Form_Resize 布局全废 (extlist 的 ListView 停在设计宽, 只有 5 列可见)。
// 单位 twips (与 Left/Top/Width/Height 属性一致); mask 位 1=Left 2=Top
// 4=Width 8=Height, 未给的参数保持当前值。子控件用父客户区坐标,
// 顶层窗口 (Form) 用屏幕坐标 —— 与对应属性 setter 的坐标空间一致。
// 账 (prjNewAniGif `With ucGIF1 : .Move …`): `.ctl` 类自己没有 Move ⇒ 它是容器的
// Extender 方法, 生成侧发成 `vb6_UCInstMove(hwnd, l, t, w, h)` (五个实参, 四个位置全给)。
// 口径与 vb6_ControlMove 完全一致, mask 固定 15。
void vb6_UCInstMove(void* hwnd, double L, double T, double W, double H) {
    vb6_ControlMove(hwnd, L, T, W, H, 15);
}

// VB6 `Form.Refresh` / `Control.Refresh`: force an immediate repaint.
void vb6_ControlRefresh(void* hwnd) {
    hwnd = vb6_CtlWin(hwnd);
    HWND hW = (HWND)hwnd;
    if (hW && IsWindow(hW)) {
        InvalidateRect(hW, NULL, TRUE);
        UpdateWindow(hW);
    }
}

void vb6_ControlMove(void* hwnd, double L, double T, double W, double H, int mask) {
    void* ctlObj = hwnd;   /* OCX 控件对象 (若实参是控件而非 HWND); 见下面的 SyncRects */
    hwnd = vb6_CtlWin(hwnd);
    HWND hW = (HWND)hwnd;
    if (!hW || !IsWindow(hW)) {
        /* windowless 控件: 没有窗口可挪, 容器的账落在站点 rcCtrl 上 */
        int32_t r[4]; void* form = NULL;
        if (vb6_OcxHost_GetRect(ctlObj, r, &form)) {
            int32_t cm = vb6_ContainerScaleMode(form);
            int x = (mask & 1) ? (int)vb6_ScaleUserToPx(L, cm, 0) : r[0];
            int y = (mask & 2) ? (int)vb6_ScaleUserToPx(T, cm, 1) : r[1];
            int w = (mask & 4) ? (int)vb6_ScaleUserToPx(W, cm, 0) : r[2];
            int h = (mask & 8) ? (int)vb6_ScaleUserToPx(H, cm, 1) : r[3];
            vb6_OcxHost_SetRect(ctlObj, x, y, w, h, 15);
        }
        return;
    }
    BOOL child = (GetWindowLongW(hW, GWL_STYLE) & WS_CHILD) != 0;
    RECT rc;
    GetWindowRect(hW, &rc);
    if (child) {
        POINT p0 = { rc.left, rc.top }, p1 = { rc.right, rc.bottom };
        ScreenToClient(GetParent(hW), &p0);
        ScreenToClient(GetParent(hW), &p1);
        rc.left = p0.x; rc.top = p0.y; rc.right = p1.x; rc.bottom = p1.y;
    }
    int32_t cm = vb6_ContainerScaleMode(child ? vb6_UC_ContainerWindowOf(hW) : NULL);
    int x = (mask & 1) ? vb6_ScaleUserToPx(L, cm, 0) : rc.left;
    int y = (mask & 2) ? vb6_ScaleUserToPx(T, cm, 1) : rc.top;
    int w = (mask & 4) ? vb6_ScaleUserToPx(W, cm, 0) : rc.right - rc.left;
    int h = (mask & 8) ? vb6_ScaleUserToPx(H, cm, 1) : rc.bottom - rc.top;

    /* Fix <vbeclipse> rev22: 尺寸真变了就触发该设计期子控件的 Resize 事件。
     *
     * 为什么要这一下: VB6 里 `Private Sub ViewArea_Resize()` 是 PictureBox 的
     * **Resize 事件**, 由运行时在该控件尺寸变化时自动跑。C3 的 RTL 以前没有这条
     * 转发, 于是 .ctl 写在子控件事件里的布局代码只会在"谁恰好手工调了它"时跑一次
     * —— 而那一次通常**早于布局就绪**。
     *
     * 实证 play78 (--arch x86, 探针实测): 每个 ucFolder 的 WM_SIZE 序列是
     *   设计期 (569,441) → 中间 (320,309) → 最终 (468,405)
     * `ViewArea` 每换一次尺寸, ucFolder.ctl:529 `ViewArea_Resize` 都该跑一次并按
     * **当时**的 ViewArea.Width 重摆视图窗体; 但 C3 只在 Refresh 里裸调一次, 而
     * Refresh 由 frmMain 在 Form_Load 期跑 —— 那时 rec 还没收到任何 WM_SIZE,
     * ViewArea.Width 还是设计期 8655 缇 ⇒ 五个 folder 的视图窗体**全都**只拿到
     * W=8505 (= 8655-30-2*margin), 停在同一个 567x423。
     *
     * 放在 vb6_ControlMove 而不是 uc_hostmodel_call.inc 的 Move 分派里: ViewArea /
     * ViewTabs 这些是 cgen **直调** vb6_ControlMove 的 (不过宿主分派), 那里打不到。
     * vb6_ControlMove 是所有摆位的唯一收口, 两类调用都从这里过。
     *
     * ⚠ 只在**尺寸真的变了**时触发, 否则每次 Move 都跑一遍事件 ⇒ 递归 Move 风暴
     *   (ucFolder.ViewArea_Resize 里自己就 Move 视图窗体)。*/
    int sizeChanged = ((w != rc.right - rc.left) || (h != rc.bottom - rc.top));
    SetWindowPos(hW, NULL, x, y, w, h, SWP_NOZORDER | SWP_NOACTIVATE);
    /* AutoRedraw 控件运行时被 Move 放大/缩小时，VB6 会按新客户区重建持久位图。
       与 SetControlWidth/Height 同口径：否则 Form_Resize 里 Move 满窗的
       PictureBox 记忆位图仍停在设计期尺寸，背景重绘会被旧尺寸裁切。 */
    if (sizeChanged && GetPropW(hW, L"VB6_AutoRedrawDC")) vb6_AutoRedrawRefit(hW);
    /* 账 (Outlook2013 日历只铺 561px): 原地激活的 OCX 要 SetObjectRects 才会重排
       自己的客户区 —— 只挪控件窗口, 内层 XTPCalendar 仍停在设计尺寸。 */
    vb6_OcxHost_SyncRects(ctlObj);
    /* 账 #230: Move 与属性赋值是同一件事的两个来路 ⇒ 给的哪几档就存哪几档。
       漏了这一处，Move 之后读 Left 会读到上一轮的旧缓存（缓存自己会被像素闸拦下，
       但那正是"存什么读什么"失效的那一格）。 */
    if (mask & 1) vb6_GeomCacheWrite(hwnd, VB6_GEOM_LEFT, (int)L, cm);
    if (mask & 2) vb6_GeomCacheWrite(hwnd, VB6_GEOM_TOP, (int)T, cm);
    if (mask & 4) vb6_GeomCacheWrite(hwnd, VB6_GEOM_WIDTH, (int)W, cm);
    if (mask & 8) vb6_GeomCacheWrite(hwnd, VB6_GEOM_HEIGHT, (int)H, cm);
    /* Fix <vbeclipse> rev24: 设计期子控件的 `<Ctrl>_Resize` 事件在这里**排队**
     * (rev22 曾直接在这里跑 ⇒ 递归; rev23 把触发改到宿主 WM_SIZE, 但那只覆盖
     * "**宿主自己**尺寸变了"这一种 —— 见下面为什么不够)。
     *
     * 为什么宿主的 WM_SIZE 不够 (play78 --arch x86 探针实测):
     *   ucFolder 的宿主窗口在第一轮布局后**尺寸再没变过**, 所以 rev23 的 drain
     *   全部挤在启动那一段跑完 (探针: 15 次 Queue / 15 次 Drain, 行号 50-68 连成一片),
     *   而 ViewArea 的最终尺寸 (567→318/136/425/101) 是**之后**才由
     *   `UserControl_Resize` 里的 `ViewArea.Move …` 定下的 —— 那发的是
     *   **ViewArea 自己**的 WM_SIZE, 不会回到宿主 ⇒ 宿主那条排队链再没机会跑。
     *   结果 `ViewArea_Resize` 全程只读到设计期宽度 567px (= 8505 缇)。
     *
     * 为什么现在挂这里不会递归 (rev22 踩过的坑):
     *   rev22 是**直接调用** `desc->designResize(...)`, 而 `ViewArea_Resize` 内部
     *   自己就 Move 视图窗体 ⇒ 又进来 ⇒ 无限展开。
     *   现在只 `PostMessage` **排队**(rev23 的机制), 真正的调用发生在**回到消息
     *   循环之后**, 那时本轮 Move 早已全部返回, 不存在栈上的重入。
     *   `vb6_UC_QueueDesignResize` 自带窗口属性去重, 一串嵌套 Move 只排一条。
     */
    if (sizeChanged) {
        extern int32_t vb6_UC_QueueDesignResizeForCtrl(const void* hwnd);
        vb6_UC_QueueDesignResizeForCtrl(hW);
        /* Fix <vbeclipse> rev29: 目标是**窗体**时, 直接调它的 Form_Resize。
         *
         * 为什么必须"直调"而不是 PostMessage 排队 (rev29 前一版实测失败, 留档):
         *   停靠视图窗体 (frmViewViews 等) 被 `vb6_ComCall(视图窗体, L"Move", …)`
         *   摆到最终尺寸 —— 尺寸**确实变了** (探针: rect 0x0 → 318x291 → 202x364),
         *   但它**一生只收到 1 次 WM_SIZE 且那次是建窗时的 0x0** ⇒ rev28 那条
         *   `case VB6_FORM_FR_MSG` 永远等不到, Form_Resize 跑 0 次。
         *   改在 `vb6_ControlMove` 里 PostMessage 也不行: 排队那一刻还在
         *   Form_Load 的同步调用栈中、**根本不在主消息循环里**, 消息进队列没人
         *   Dispatch, 实测还堆损坏 `0xC0000374`。已回退。
         *
         * 为什么现在直调是安全的:
         *   ① 时机对 —— `SetWindowPos` 已在上面执行完, 目标窗体拿到的是**最终**尺寸,
         *      Form_Resize 里 `vb6_GetScaleWidth(hwnd)` 读到的就是终值, 不是中间态
         *      (这正是 rev23/rev28 花两版才解决的问题, 现在在 Move 收口处天然成立)。
         *   ② 不递归 —— `vb6_InvokeFormResize` 有"同窗体重入"闸; 且 Form_Resize
         *      内部 Move 的是**子控件**(另一个 HWND), 那一发进来时本窗体已出栈,
         *      靠 `sizeChanged` 判据收敛。实测栈深 ≤ 2。
         *   ③ 收窄到窗体 —— 只有 `vb6_form_load_<F>` 注册过的 HWND 才有那个属性,
         *      原生控件 (TreeView/ListView/Edit) 根本没注册 ⇒ 自动跳过。
         *      这一点很关键: rev29 前一版给**所有**控件 PostMessage 自定义消息,
         *      它们的窗口过程是 Windows 自带的, 不认那条消息, 纯浪费去重名额。*/
        {
            extern int32_t vb6_InvokeFormResize(void* hwnd);
            vb6_InvokeFormResize(hW);
        }
    }
}

// P11.8: hWnd attribute (read-only)
/* 账 (Outlook2013 frmInbox: `wndCalendarControl.SetScrollBars 0, ScrollBarCalendar.hwnd`):
  OCX 控件在生成码里的 `vb6_hwnd_<name>` 槽里存的是**控件对象** (IDispatch*), 不是窗口
  句柄 —— 直接交出去就把一枚堆指针当 HWND 递给了日历 (实测 Codejock 的滚动条因此永远停在
  0 位, 参考 exe 的滑块在 41%)。VB6 的 `.hWnd` 是控件激活后的那个窗口, 这里照同一口径把它
  换回来 (无窗口控件回落 NULL, 与旧行为一致)。 */
void* vb6_GetControlHwnd(void* hwnd) {
    if (!hwnd) return NULL;
    if (IsWindow((HWND)hwnd)) return hwnd;
    void* w = vb6_OcxHost_WindowOf(hwnd);
    /* EXPERIMENT: 交给控件内部那扇等大的子窗口 */
    while (w && IsWindow((HWND)w)) {
        HWND child = GetWindow((HWND)w, GW_CHILD);
        if (!child) break;
        RECT rp, rc2;
        GetWindowRect((HWND)w, &rp); GetWindowRect(child, &rc2);
        if (rc2.right - rc2.left != rp.right - rp.left ||
            rc2.bottom - rc2.top != rp.bottom - rp.top) break;
        w = (void*)child;
    }
    return w;
}

// ============================================================
// P13.1: Font properties
// ============================================================

// 账 #200：**这枚控件现在在用的字体**只从这里问一次。
// 为什么要有这一处：PictureBox / Label 那几枚是 STATIC 类，而这个类**不记字体** ——
// 一次性探针（`.build/b200probe/fontprobe.c`，裸 STATIC、谁也没子类化）实测
// `WM_SETFONT` 之后 `WM_GETFONT` 回 NULL，`STM_SETFONT`/`STM_GETFONT` 同样回 NULL。
// 于是原来那三条读法（`vb6_GetControlLogFont` 给 .FontName/.FontSize 用、Print 落笔前选字体、
// #196 的文字量）在这类窗口上**永远拿不到用户设的字体**，只能拿 DC 的默认字体画，
// 而 .FontSize 读回来还是设计值（那是另一份自存的属性）—— 两头谁都不报错。
// 所以 setter 现在把自己创建的那张 HFONT 存进 `VB6_CtrlFont`（新名字，与 #185 那条
// "一层一个窗口属性名"同纪律），这里优先问窗口、问不到再读这份自存的。
// 账 #305 第二百七十九刀: 「我们给这枚窗口存过的那张字体」那一问也收成一处。这个槽位今天有了
// 第二位读者（自注册的窗口类本人答那一问），名字再抄一份就是第二本账。
// ⚠ 只交**我们自己存进去的那张**，刻意不采纳 WM_SETFONT 递来的句柄：Win32 的规矩是那枚句柄
// 归送的人所有，而下面那位主人换字体时无条件 DeleteObject(旧的) —— 一格存两种来源之前要先
// 分开记；分之前沿用改前的态度（DefWindowProc 也不记，见 .local/k278/wmsetfont.c 的实测）。
HFONT vb6_ControlFontStored(HWND hw) {
    if (!hw) return NULL;
    return (HFONT)GetPropW(hw, L"VB6_CtrlFont");
}

// 账 #305 第二百八十刀: 生成代码那一头的薄壳 —— 窗体自己的 WndProc 答那一问时问它。
// 答案仍旧只由上面那一格交：这里不改口径、不再另找一遍，句柄按 void* 进出（照本文件的向例，
// 生成代码不需要 HFONT 这个类型名）。
void* vb6_FormAnswerGetFont(void* hwnd) {
    return (void*)vb6_ControlFontStored((HWND)hwnd);
}

HFONT vb6_ControlFont(HWND hw) {
    HFONT h = (HFONT)SendMessageW(hw, WM_GETFONT, 0, 0);
    if (!h) h = vb6_ControlFontStored(hw);
    return h;
}

// 账 #204: 那份自存只有这一个写口 —— 谁把字体发给窗口，谁就在这里存同一张。
// 创建期那一站原来只发不存，而 STATIC/BUTTON 那一类窗口不答 `WM_GETFONT`（见上面那段），
// 于是"从没被写过字体"的控件在出口这一头两问皆空：`.FontName` 读空串、`.FontSize` 读 0、
// 文字量按 DC 的默认字体算（实测 bName= bfs=0 bpf=0 bth=16，16 是 Segoe UI 9pt、不是 VB6 的 8.25pt）。
// 存了之后还顺带有个副作用：setter 换字体时找得到"上一张是我们造的"，那张才删得掉。
void vb6_ControlFontStore(HWND hw, HFONT hFont) {
    if (!hw || !hFont) return;
    SetPropW(hw, L"VB6_CtrlFont", (HANDLE)hFont);
}

/* 第三百六十三刀: 控件窗口销毁时把它那张字体收回来。
   探针 `.temp/probe_ctlid/p15`（20000 轮 Load/Unload 同一个窗体）:
     i=2000 fs=8.25   i=5000 fs=9   i=20000 fs=9
   两条读路（.FontSize 与 .Font.Size）**一起**翻成 9、Caption 仍对 ⇒ 不是两套语义, 是窗口上
   那枚字真的变成了系统 9pt: 每轮建窗造一份 HFONT（刻意不共享，见 vb6forms.c 那段），
   而删除只发生在 vb6_SetControlFontFromLogFont（换字体）这一站 ⇒ GDI 字体句柄每轮漏一枚,
   几千轮后 CreateFontIndirectW 失败, vb6_Vb6DefaultGuiFont 退回
   GetStockObject(DEFAULT_GUI_FONT)=Segoe UI 9pt。
   时点选在窗体 WM_DESTROY（vb6_Forms_Unregister 那一句）: 此时子窗口**还在**
   （DestroyWindow 先给父发 WM_DESTROY、后灭子窗），Form_Unload 也已经跑完 —— 删在
   它之前会让卸载代码里读字体拿到已销毁句柄。 */
static BOOL CALLBACK vb6_ucFontReleaseCb(HWND hw, LPARAM lp) {
    (void)lp;
    HFONT h = (HFONT)GetPropW(hw, L"VB6_CtrlFont");
    if (getenv("C3_FONT_RELEASE_TRACE"))
        fprintf(stderr, "[FONT_REL] hw=%p font=%p\n", (void*)hw, (void*)h);
    if (h && GetObjectType(h) == OBJ_FONT) DeleteObject(h);
    RemovePropW(hw, L"VB6_CtrlFont");
    /* 账 #305 第四百廿六刀 (blade-429): VB6_CtrlFontName 是 vb6_SetControlFontFromLogFont
       在 SetProp 前挂的 BSTR, 释放时要 SysFreeString。 */
    BSTR nm = (BSTR)RemovePropW(hw, L"VB6_CtrlFontName");
    if (nm) SysFreeString(nm);
    return TRUE;
}

void vb6_ControlFontsReleaseTree(void* rootHwnd) {
    HWND root = (HWND)rootHwnd;
    if (!root) return;
    if (getenv("C3_FONT_RELEASE_TRACE"))
        fprintf(stderr, "[FONT_REL] tree root=%p\n", rootHwnd);
    vb6_ucFontReleaseCb(root, 0);
    EnumChildWindows(root, vb6_ucFontReleaseCb, 0);
}

// Helper: get LOGFONT from control's current font
static int vb6_GetControlLogFont(void* hwnd, LOGFONTW* plf) {
    if (!hwnd || !plf) return 0;
    HFONT hFont = vb6_ControlFont((HWND)hwnd);
    if (!hFont) return 0;
    return GetObjectW(hFont, sizeof(LOGFONTW), plf) > 0;
}

// Helper: create new font from modified LOGFONT and set it on control
// Also deletes the old font if it was created by us (we track via prop)
// 账 #305 第二百七十八刀: 摘掉 static —— 「造一枚 + WM_SETFONT + 存自存 + 作废旧句柄」这一站今天来了
// 第二位消费者 (UC 宿主窗口与窗体顶层以前压根没人给它们发字体)。**不抄第二份**, 只在头里露出来。
void vb6_SetControlFontFromLogFont(void* hwnd, const LOGFONTW* plf) {
    if (!hwnd || !plf) return;
    /* 账 #305 第四百廿六刀 (blade-429): 存 VB6 语义 face name + 造 HFONT 前把
       "MS Sans Serif" 位图别名映射到 "Tahoma" (TTF)。
       **语义层** (plf->lfFaceName) 记 VB6 项目里那枚声明的字体名 —— 存进
       VB6_CtrlFontName prop 供 vb6_GetControlFontName 读回 (与参考机 VB6 一致,
       K276 face-M=True / dcsurf FR01 "MS Sans Serif" 都靠它)。
       **渲染层** (CreateFontIndirectW 拿到的那份) 换成 "Tahoma" —— VB6 项目在
       Win11 主题下 GDI 的字体映射也是这么做的: "MS Sans Serif" 是点阵 .fon
       名, lfQuality 位对它无效 (wingdi.h: 位图 ANTIALIASED/NONANTIALIASED/
       CLEARTYPE quality 一律等同 DEFAULT_QUALITY), 而位图本身无 grayscale AA;
       VB6 参考图里 07/18/2C/41/52/78/A8/C4/D8/E9 那一整套中间灰阶来自 Tahoma
       TTF 的 smooth AA。C3 之前直接把 "MS Sans Serif" 塞 CreateFontIndirectW,
       渲染硬黑 (000000 / F3F3F3, 无中间灰阶), 与 VB6 不等价。
       ⚠ 只有 vb6_GetControlLogFont (WM_GETFONT + GetObject 那条) 才拿到
         物理层的 "Tahoma"; 语义层的 VB6_CtrlFontName prop 是**独立的一格**,
         用户 `.Font.Name = "Foo"` 走 vb6_SetControlFontName → 又走到本函数,
         prop 会被覆写回 "Foo", 一致。 */
    LOGFONTW lf = *plf;
    {
        /* 存 VB6 语义 face 名 (LF_FACESIZE 以内, 空串不存) —— b889: 同名不再
           SysAllocString/RemovePropW 重造 (布局每帧每节点都设一次同名字体)。 */
        if (plf->lfFaceName[0]) {
            BSTR old = (BSTR)GetPropW((HWND)hwnd, L"VB6_CtrlFontName");
            if (!old || lstrcmpW(old, plf->lfFaceName) != 0) {
                if (old) {
                    RemovePropW((HWND)hwnd, L"VB6_CtrlFontName");
                    SysFreeString(old);
                }
                SetPropW((HWND)hwnd, L"VB6_CtrlFontName", (HANDLE)SysAllocString(plf->lfFaceName));
            }
        }
        /* 位图别名映射 (只影响渲染层) */
        if (lstrcmpW(lf.lfFaceName, L"MS Sans Serif") == 0) {
            wcscpy(lf.lfFaceName, L"Tahoma");
        }
    }
    // b889: 旧字体先按"我们存过的那张"找，找不到才退回问窗口 —— 顺序反了会双删：
    // 真记字体的那几类控件（EDIT/BUTTON…）WM_GETFONT 回来的就是我们上一轮存进去的那张。
    HFONT hOldFont = vb6_ControlFontStored((HWND)hwnd);
    if (!hOldFont) hOldFont = vb6_ControlFont((HWND)hwnd);
    // b889: 请求的 LOGFONT 与当前字体逐字段相同 ⇒ 只更新了上面的语义名，无需
    // CreateFontIndirectW + WM_SETFONT + DeleteObject + InvalidateRect(TRUE)。
    // 布局热路径同值反复设 FontName/FontSize (每帧每节点 7 / 选中引脚 6) 正是这一档。
    if (hOldFont) {
        LOGFONTW curLf;
        if (GetObjectW(hOldFont, sizeof(curLf), &curLf) == (int)sizeof(curLf) &&
            memcmp(&curLf, &lf, sizeof(lf)) == 0) {
            return;
        }
    }
    HFONT hNewFont = CreateFontIndirectW(&lf);
    if (!hNewFont) return;
    SendMessageW((HWND)hwnd, WM_SETFONT, (WPARAM)hNewFont, (LPARAM)TRUE);
    vb6_ControlFontStore((HWND)hwnd, hNewFont);
    // Force redraw
    InvalidateRect((HWND)hwnd, NULL, TRUE);
    // Delete old font only if it's not a stock font
    if (hOldFont && GetObjectType(hOldFont) == OBJ_FONT) {
        // Safe to delete non-stock fonts; stock fonts have OBJ_FONT but
        // DeleteObject on stock fonts is a no-op, so it's safe
        DeleteObject(hOldFont);
    }
}

void* vb6_GetControlFontName(void* hwnd) {
    /* 账 #305 第四百廿六刀 (blade-429): 优先读 VB6_CtrlFontName prop —— 那是
       vb6_SetControlFontFromLogFont 存下的 VB6 语义 face 名 (如 "MS Sans Serif"),
       而 WM_GETFONT 拿到的 HFONT 里 lfFaceName 是渲染层的实际字体名 (可能被
       别名映射到 "Tahoma")。参考机 VB6 的 Font.Name 走的是语义层, dcsurf FR01
       和 K276 face-M 都靠这条。prop 为空时回退原口径。 */
    BSTR nameProp = (BSTR)GetPropW((HWND)hwnd, L"VB6_CtrlFontName");
    if (nameProp) {
        return SysAllocString(nameProp);
    }
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        WCHAR empty[] = {0};
        return SysAllocString(empty);
    }
    return SysAllocString(lf.lfFaceName);
}

void vb6_SetControlFontName(void* hwnd, void* bstrName) {
    if (!hwnd || !bstrName) return;
    BSTR bs = (BSTR)bstrName;
    int len = SysStringLen(bs);
    if (len > LF_FACESIZE - 1) len = LF_FACESIZE - 1;
    // b890: 同语义 face 名直接返回 —— 布局每帧 target.FontName = "Small Fonts"，
    // 旧路径每次 GetObjectW 取当前 LOGFONT、入 SetControlFontFromLogFont 再取一次。
    {
        BSTR cur = (BSTR)GetPropW((HWND)hwnd, L"VB6_CtrlFontName");
        if (cur && (int)SysStringLen(cur) == len &&
            (len == 0 || memcmp(cur, bs, (size_t)len * sizeof(WCHAR)) == 0))
            return;
    }
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        // No existing font, create a default LOGFONT
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;  // Default ~10pt
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    memcpy(lf.lfFaceName, bs, (size_t)len * sizeof(WCHAR));
    lf.lfFaceName[len] = L'\0';
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

// C29-SL-q（账 #154）: 设计期那一条走这一支 —— `.frm` 里的字体名在生成码里是一枚 C 宽字符字面量，
// 不是一枚 BSTR，而上面那支要 `SysStringLen` 量长度，喂字面量会把串尾之后的内存算进去。
// （不改用 `vb6_BSTR_FromStr` 现造一枚：那要么在发码里漏一枚串 —— 本仓刚为同类临时串开过 #119。）
void vb6_SetControlFontNameW(void* hwnd, const wchar_t* name) {
    LOGFONTW lf;
    int len;
    if (!hwnd || !name || !name[0]) return;
    len = lstrlenW(name);
    if (len > LF_FACESIZE - 1) len = LF_FACESIZE - 1;
    // b890: 与 vb6_SetControlFontName 同口径，同语义 face 名不重取 LOGFONT/比字体。
    {
        BSTR cur = (BSTR)GetPropW((HWND)hwnd, L"VB6_CtrlFontName");
        if (cur && (int)SysStringLen(cur) == len &&
            memcmp(cur, name, (size_t)len * sizeof(WCHAR)) == 0)
            return;
    }
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;  // Default ~10pt
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    memcpy(lf.lfFaceName, name, (size_t)len * sizeof(WCHAR));
    lf.lfFaceName[len] = L'\0';
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

// C29-SL-p（`ai/内置控件/Slider 控件（滑杆）.md` §4 那条例子量出来的，探针 .build/slfont）:
// 点号 → 像素是**有损**的一步（96 DPI 下 1pt = 1.3333px，字体高度只能取整），所以旧写法
// 从窗口反算会把请求值量化掉：写 8 读回 8.25、写 10 读回 9.75、写 14 读回 14.25。
// 窗口表示不了的那一半按**请求值自存**（与 Slider 的 TickFrequency / TextPosition 同一族口径）。
// Set 旗标不能省：`SetPropW(hwnd, name, 0)` 等于删属性（账 #107 踩过），而 0.0f 的位就是 0 ——
// 少了这一枚，写 0 那一档会静默变回"没设过"。
static const wchar_t kFontPtProp[]    = L"VB6_FontPt";
static const wchar_t kFontPtSetProp[] = L"VB6_FontPtSet";

float vb6_GetControlFontSize(void* hwnd) {
    LOGFONTW lf;
    float pt;
    DWORD bits;
    if (!hwnd) return 0.0f;
    if (GetPropW((HWND)hwnd, kFontPtSetProp)) {
        bits = (DWORD)(DWORD_PTR)GetPropW((HWND)hwnd, kFontPtProp);
        memcpy(&pt, &bits, sizeof(pt));
        return pt;
    }
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0.0f;
    HDC hdc = GetDC(NULL);
    int dpi = GetDeviceCaps(hdc, LOGPIXELSY);
    ReleaseDC(NULL, hdc);
    if (dpi <= 0) dpi = 96;
    int heightPx = lf.lfHeight < 0 ? -lf.lfHeight : lf.lfHeight;
    return (float)heightPx * 72.0f / (float)dpi;
}

// C29-SL-p 的判据证人（**不是 VB6 属性**，与 TickPresent / TravelIsVert / ToolTipRegistered 同族）:
// 窗口现在真在用的字体像素高度。有了它，字号那条判据才是两头的 —— 自存的数读回来当然还是自存的数，
// 只有问窗口才知道这次 WM_SETFONT 到底发没发出去。
int vb6_ControlFontPixelHeight(void* hwnd) {
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0;
    return lf.lfHeight < 0 ? -lf.lfHeight : lf.lfHeight;
}

void vb6_SetControlFontSize(void* hwnd, float sizePt) {
    if (!hwnd) return;
    // b890: 同值字号不取 LOGFONT、不比对 HFONT、不重写两枚 FontPt 属性。
    // 布局每帧每节点 `target.FontSize = 7`，选中引脚标签 `= 6`，b889 已让
    // SetControlFontFromLogFont 同值早退，这里再把进门前那一趟 GetObjectW
    // 与两枚 SetPropW 也省掉 (字号自存值即上一次成功应用的值)。
    {
        DWORD bits;
        memcpy(&bits, &sizePt, sizeof(bits));
        if (GetPropW((HWND)hwnd, kFontPtSetProp) &&
            (DWORD)(DWORD_PTR)GetPropW((HWND)hwnd, kFontPtProp) == bits)
            return;
    }
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    /* b889: 走缓存的 vb6_DpiY，不再每次 GetDC(NULL)+GetDeviceCaps+ReleaseDC */
    int dpi = vb6_DpiY();
    if (dpi <= 0) dpi = 96;
    // Convert points to pixel height (negative for character height)
    lf.lfHeight = vb6_UC_FontHeightPx((double)sizePt, dpi);   /* 同一位主人, 不再自己四舍五入 */
    vb6_SetControlFontFromLogFont(hwnd, &lf);
    {
        DWORD bits;
        memcpy(&bits, &sizePt, sizeof(bits));
        SetPropW((HWND)hwnd, kFontPtProp, (HANDLE)(DWORD_PTR)bits);
        SetPropW((HWND)hwnd, kFontPtSetProp, (HANDLE)1);
    }
}

int vb6_GetControlFontBold(void* hwnd) {
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0;
    return (lf.lfWeight >= FW_BOLD) ? -1 : 0;  // VB6: True=-1
}

void vb6_SetControlFontBold(void* hwnd, int bold) {
    if (!hwnd) return;
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    lf.lfWeight = bold ? FW_BOLD : FW_NORMAL;
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

int vb6_GetControlFontItalic(void* hwnd) {
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0;
    return lf.lfItalic ? -1 : 0;  // VB6: True=-1
}

void vb6_SetControlFontItalic(void* hwnd, int italic) {
    if (!hwnd) return;
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    lf.lfItalic = italic ? TRUE : FALSE;
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

int vb6_GetControlFontUnderline(void* hwnd) {
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0;
    return lf.lfUnderline ? -1 : 0;  // VB6: True=-1
}

void vb6_SetControlFontUnderline(void* hwnd, int underline) {
    if (!hwnd) return;
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    lf.lfUnderline = underline ? TRUE : FALSE;
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

int vb6_GetControlFontStrikethrough(void* hwnd) {
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) return 0;
    return lf.lfStrikeOut ? -1 : 0;  // VB6: True=-1
}

void vb6_SetControlFontStrikethrough(void* hwnd, int strike) {
    if (!hwnd) return;
    LOGFONTW lf;
    if (!vb6_GetControlLogFont(hwnd, &lf)) {
        memset(&lf, 0, sizeof(lf));
        lf.lfHeight = -13;
        lf.lfCharSet = DEFAULT_CHARSET;
        lf.lfOutPrecision = OUT_DEFAULT_PRECIS;
        lf.lfClipPrecision = CLIP_DEFAULT_PRECIS;
        lf.lfQuality = DEFAULT_QUALITY;
        lf.lfPitchAndFamily = DEFAULT_PITCH | FF_DONTCARE;
    }
    lf.lfStrikeOut = strike ? TRUE : FALSE;
    vb6_SetControlFontFromLogFont(hwnd, &lf);
}

// ============================================================
// P13.2: ForeColor/BackColor
// ============================================================

/* ============================================================
   **VB6 颜色值 → 实际 COLORREF 的唯一出口**（声明见 vb6forms_prop.h）。

   为什么必须收成一处：VB6 的系统色是 32 位 Long 的负值 `&H80000000& Or n`
   (n = COLOR_SCROLLBAR(0) .. COLOR_MENUBAR(30))，VB6 交回它的**种类**而不是当时色值；
   非系统色则是 0x00BBGGRR 的 COLORREF。这两件事在数值上无法用"正负"一句分辨干净：
     · 只判 `v < 0` 会把 &HFF00000D 这种负 COLORREF 误当系统色；
     · 只判低字节 n<=30 会把 &HFF00000D 误翻成 GetSysColor(13)。
   所以判据是**逐位吻合**：高 24 位恒为 0x80、低 8 位 0..30 才是系统色。
   本缺陷（VBFlexGridDemo 的 Picture2 "Drag/drop me" 黑块）就是绘制层各站点把
   `vb6_GetControlBackColor()` 的原始负值裸转 `(COLORREF)` 造刷 ——
   CreateSolidBrush(0x8000000D) 把 R=0x0D 之外全吃掉，得到 RGB(13,0,0) 暗红黑，
   而正确值是 GetSysColor(13) = 当前主题的 COLOR_HIGHLIGHT。

   ⚠ 新增消费点必须转调本函数；禁止在别处再抄一份 `& 0x80000000 / GetSysColor(...)`
   (静态哨兵 scripts/check_color_ref_authority.ps1 会拦)。
   ============================================================ */
COLORREF vb6_ColorToColorRef(int vbColor) {
    const uint32_t v = (uint32_t)vbColor;
    /* 系统色: &H80000000& Or n —— 高 24 位必须是 0x80, 低 8 位 n ∈ [0..30]。 */
    if ((v & 0xFFFFFF00u) == 0x80000000u && (v & 0xFFu) <= 30u)
        return GetSysColor((int)(v & 0xFFu));
    /* 其余按 COLORREF: 只取低 24 位 (0x00BBGGRR)。 */
    return (COLORREF)(v & 0x00FFFFFFu);
}

/* 原生 SysTreeView32 不看 VB6_BackColor/VB6_ForeColor 窗口属性 (那两位只有 RTL
   自绘与 WM_CTLCOLOR 族消费), 它的底色/文字色只认 TVM_SETBKCOLOR /
   TVM_SETTEXTCOLOR —— 不发给它, tree.BackColor / tree.ForeColor 在原生树上恒为
   默认白底黑字 (Outlook2013 左面板 "My Calendars" 树: VB6 是 F8F8F8 底 + #444444
   字, C3 是白底 + 黑字)。color 允许是 VB6 的系统色负值 (0x8000000n → GetSysColor)。 */
static void vb6_NativeTreeColorMsg(void* hwnd, UINT msg, int color) {
    wchar_t cls[64];
    if (!GetClassNameW((HWND)hwnd, cls, 64)) return;
    if (_wcsicmp(cls, L"SysTreeView32") != 0) return;
    COLORREF c = vb6_ColorToColorRef(color);
    SendMessageW((HWND)hwnd, msg, 0, (LPARAM)c);
}

int vb6_GetControlForeColor(void* hwnd) {
    if (!hwnd) return 0;
    // For most controls, text color is set via WM_CTLCOLOR* parent handler
    // We store foreground color as a window property
    HANDLE hProp = GetPropW((HWND)hwnd, L"VB6_ForeColor");
    if (hProp) return (int)(INT_PTR)hProp;
    return 0;  // Default black
}

void vb6_SetControlForeColor(void* hwnd, int color) {
    if (!hwnd) return;
    // b890: 同色写入不再 SetPropW + 整窗 InvalidateRect(TRUE)。CompositionNodes
    // layout_draw 每帧 target.ForeColor = vbWhite，同色也排一次擦底重绘是纯浪费。
    if (vb6_GetControlForeColor(hwnd) == color) return;
    SetPropW((HWND)hwnd, L"VB6_ForeColor", (HANDLE)(INT_PTR)color);
    /* 原生控件里有一族不看窗口属性、只认自己的消息: SysTreeView32 的文字色就是
       TVM_SETTEXTCOLOR。不发给它, tree.ForeColor=&H444444 在原生树上恒为黑
       (Outlook2013 左面板 "My Calendars" 树的 Calendar 行)。 */
    vb6_NativeTreeColorMsg(hwnd, TVM_SETTEXTCOLOR, color);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int vb6_GetControlBackColor(void* hwnd) {
    if (!hwnd) return 0;
    // Fix 187: 判「Set 过」要用独立哨兵 (VB6_BackColorSet) — 黑色 0x000000
    // 经 (HANDLE) 转换是 NULL, 若只判值属性, 黑色会被当「未设置」回落到
    // GetSysColor(COLOR_BTNFACE) → 颜色对话框选黑 OK 后色块永远显示灰
    // (Test.exe 实测: BG 属性写入成功但色块像素不变, 就是这条路)。
    if (GetPropW((HWND)hwnd, L"VB6_BackColorSet"))
        return (int)(INT_PTR)GetPropW((HWND)hwnd, L"VB6_BackColor");
    return (int)(INT_PTR)GetSysColor(COLOR_BTNFACE);  // Default
}

void vb6_SetControlBackColor(void* hwnd, int color) {
    if (!hwnd) return;
    HWND h = (HWND)hwnd;
    int hadColor = GetPropW(h, L"VB6_BackColorSet") != NULL;
    int oldColor = hadColor ? (int)(INT_PTR)GetPropW(h, L"VB6_BackColor")
                            : (int)(INT_PTR)GetSysColor(COLOR_BTNFACE);
    SetPropW(h, L"VB6_BackColor", (HANDLE)(INT_PTR)color);
    vb6_NativeTreeColorMsg(h, TVM_SETBKCOLOR, color);
    /* ReadOnly Edit 默认按 COLOR_BTNFACE 灰底绘制; VB6 Locked TextBox 仍是 BackColor
       白底, 必须用 EM_SETBKGNDCOLOR 把真实背景刷下发 (仅设窗口属性无效)。 */
    {
        wchar_t clsBC[32];
        if (GetClassNameW(h, clsBC, 32) && _wcsicmp(clsBC, L"Edit") == 0)
            SendMessageW(h, 0x0443 /* EM_SETBKGNDCOLOR */, 0, (LPARAM)vb6_ColorToColorRef(color));
    }
    // Fix 187: 「Set 过」哨兵必须独立于值本身 — color=0 (黑色) 经
    // (HANDLE)(INT_PTR)0 转换后是 NULL, 与「未设置」同构, 宿主判空检查会把
    // 黑色误判为未设置 (颜色对话框默认选黑 → OK 后色块不动的直接原因)。
    SetPropW(h, L"VB6_BackColorSet", (HANDLE)1);
    /* UserControl.Paint 里常见 `UserControl.BackColor = 同色`（MyButton.Refresh
       每帧都设一次）。同色再刷背景并 InvalidateRect 会让 WM_PAINT 自己把自己
       无限排回队列（100% CPU + 图标刚画到窗口 DC 就被下一次重绘盖掉）。 */
    if (hadColor && oldColor == color) return;
    // Fix 187: 背景色变化后必须失效 WM_CTLCOLORSTATIC 侧的刷子缓存
    // (vb6_ApplyCtlColorStatic 缓存在 VB6_BgBrush), 否则色块变完一次颜色后
    // 再变其他颜色永远显示第一把刷子。
    HBRUSH oldBr = (HBRUSH)GetPropW(h, L"VB6_BgBrush");
    if (oldBr) {
        DeleteObject(oldBr);
        RemovePropW(h, L"VB6_BgBrush");
    }
    if (GetEnvironmentVariableA("C3_FORMS_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_F187] SetBackColor hwnd=%p color=%06X\r\n",
                hwnd, (unsigned)color & 0xFFFFFFu);
    // Fix <ucTreeView 五窗> 2026-11-07: AutoRedraw 控件/窗体的记忆位图是唯一绘图面,
    // 改底色必须把那张位图重刷成新底色 (VB6 语义); 否则随后 Print 的内容与 .Image
    // 交出去的图都停在创建时那一版 (Agenda 66 枚头像底色全 F0F0F0 的直接来源)。
    vb6_AutoRedrawRepaintBackground(h);
    InvalidateRect(h, NULL, TRUE);
}

// ============================================================
// Fix 187: WM_CTLCOLORSTATIC 统一应用 (主窗体 WndProc / SSTab 容器共用)
// ------------------------------------------------------------
// VB6_BackColor/ForeColor 窗口属性此前只有 uc 宿主窗口消费
// (uc_host_window.c WM_CTLCOLORSTATIC), 主窗体直接子控件 (picBackColor 等
// STATIC 类色块) 与 SSTab 页内子控件的宿主 (生成窗体 WndProc /
// sstabSubclassProc) 均不处理 → vb6_SetControlBackColor 只写了属性 +
// InvalidateRect, 重绘路径读不到 → 色块永远默认底色 (Test.exe 颜色对话框
// OK 后 "颜色没有写入到颜色对话左边的控件里")。
// 约定: 仅当子控件 Set 过 VB6_BackColor 属性时才接管; 否则返回 0 由调用方
// break 到 DefWindowProcW 维持原生外观。
// ============================================================
LRESULT vb6_ApplyCtlColorStatic(HDC hdc, HWND child) {
    if (!hdc || !child) return 0;
    // Fix <c3-menu3d-labelbg>: Label BackStyle=0 (Transparent) —— VB6 里这种 Label
    // **完全不画背景**, 文字直接坐在父窗底色上。窗口层这边 Label 是 STATIC 窗口类,
    // 它的 WM_PAINT 会用本消息返回的刷子把控件矩形整块填一遍; 不接管就落到
    // DefWindowProcW 的类背景刷 (COLOR_WINDOW = 纯白) ⇒ 一块白方块。
    // 口径与 vb6_CtlColorBtnBrush 对 CheckBox/OptionButton 的处理**完全一致**:
    // 空刷 → 不填背景 → 透出父窗。
    // 两处细节:
    //   · 还必须 SetBkMode(TRANSPARENT) —— 否则 STATIC 画文字时按 DC 当前背景色
    //     在每个字形后面糊一块底色 (LblSub 的 "PROGDVB IRDETO" 就会带白边)。
    //   · 前景色仍要下发 —— 否则 STATIC 用 DC 默认黑, 丢掉 Label.ForeColor
    //     (3DMenu 的 LblSub(0) 是浅绿 &H0080FF80&)。
    // ⚠ 必须排在下面的 VB6_BackColorSet 检查**之前**: BackStyle=0 的 Label 通常
    // 压根没写 BackColor (3DMenu 的 Label3/LblSub 都是), 落到下面直接 return 0。
    if (GetPropW(child, L"VB6_BackStyle0")) {
        COLORREF tfg = vb6_ColorToColorRef(vb6_GetControlForeColor((void*)child));
        SetTextColor(hdc, tfg);
        SetBkMode(hdc, TRANSPARENT);
        return (LRESULT)GetStockObject(HOLLOW_BRUSH);
    }
    // Fix 187b: CheckBox/OptionButton 的底色请求走 **WM_CTLCOLORSTATIC**, 不是
    // WM_CTLCOLORBTN (后者只对命令按钮/owner-draw 生效)。VB6 里它们的 BackColor
    // 默认 = &H8000000F& (按钮面 240), 所以即使没显式 Set 也必须接管; 否则落到
    // DefWindowProcW 的类背景刷 (COLOR_WINDOW = 纯白) —— ucTreeView 顶排 CheckBox
    // 整块 255 白 (161x21 @ (269,48)), 参考图是 240。
    // 只认 BUTTON 窗口类 + BS_CHECKBOX/AUTOCHECKBOX/RADIOBUTTON/3STATE/
    // AUTO3STATE/AUTORADIOBUTTON 六个 style 值; STATIC(Label) 的低位同名值不进来。
    LONG_PTR st187 = GetWindowLongPtrW(child, GWL_STYLE);
    LONG_PTR kind187 = st187 & 0x0000000FL;
    wchar_t cls187[16] = {0};
    GetClassNameW(child, cls187, 16);
    int isCheck187 = (_wcsicmp(cls187, L"Button") == 0 &&
                      (kind187 == 2 || kind187 == 3 || kind187 == 4 ||
                       kind187 == 5 || kind187 == 6 || kind187 == 9));
    // 账 #305 第393刀: Opaque Label (BackStyle=1) 但 .frm 只写了 ForeColor、没写 BackColor ——
    // VB6 里不透明 label 的默认底 = 容器色 (故设计器常不落 BackColor), 旧逻辑命中下面的
    // VB6_BackColorSet 哨兵 → return 0 → DefWindowProc 黑字, **丢了 ForeColor** (症状②)。
    // 只对**文本型 Label** 且显式设过 ForeColor 的补一发: 文字色下发、背景空刷透出父窗。
    // ⚠ 类名口径: 窗体设计期控件 (vb6_CreateControl) 走 C3 自注册单字符类 "S"(STATIC 族),
    //   而 UC 设计期控件 (uc_host CreateWindowEx L"STATIC") 是全名 —— 两者都接住。SS 样式位
    //   <=2 (LEFT/CENTER/RIGHT) 把文本 label 与 SS_BITMAP 的 PictureBox/Image (同为 "S") 分开。
    // 必须排在 isCheck187 之后 (cls187 已就绪)、VB6_BackColorSet 哨兵之前 (那哨兵会把无底色的
    // 文本 label 挡在 return 0 之外)。
    int isStaticText393 = (_wcsicmp(cls187, L"S") == 0 || _wcsicmp(cls187, L"Static") == 0) &&
                          (st187 & 0x0000001FL) <= 2;
    if (!GetPropW(child, L"VB6_BackColorSet") && !isCheck187 && isStaticText393 &&
        GetPropW(child, L"VB6_ForeColor")) {
        /* VB6 opaque Label (BackStyle=1, the default) with only ForeColor set:
         * the control must erase its whole rect with default ButtonFace before
         * drawing the new Caption.  Returning HOLLOW_BRUSH / TRANSPARENT here left
         * old digits behind when captions changed (FrmBandwidth ghosting). */
        COLORREF bgLbl = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)child));
        SetTextColor(hdc, vb6_ColorToColorRef(vb6_GetControlForeColor((void*)child)));
        SetBkColor(hdc, bgLbl);
        SetBkMode(hdc, OPAQUE);
        HBRUSH brLbl = (HBRUSH)GetPropW(child, L"VB6_BgBrush");
        if (!brLbl) {
            brLbl = CreateSolidBrush(bgLbl);
            if (brLbl) SetPropW(child, L"VB6_BgBrush", (HANDLE)brLbl);
        }
        return (LRESULT)(brLbl ? brLbl : GetStockObject(WHITE_BRUSH));
    }
    // Fix 187: 只看 Set 哨兵, 不看值 — color=0 (黑) 的值属性是 NULL, 但它是合法色。
    if (!GetPropW(child, L"VB6_BackColorSet") && !isCheck187) return 0;  // 未显式设色且非复选类 → 调用方走默认绘制
    COLORREF bg = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)child));
    COLORREF fg = vb6_ColorToColorRef(vb6_GetControlForeColor((void*)child));
    SetTextColor(hdc, fg);
    SetBkColor(hdc, bg);
    HBRUSH br = (HBRUSH)GetPropW(child, L"VB6_BgBrush");
    if (!br) {
        br = CreateSolidBrush(bg);
        SetPropW(child, L"VB6_BgBrush", (HANDLE)br);
    }
    return (LRESULT)br;
}

// ============================================================
// Fix 162f-extlist: WM_CTLCOLORBTN 统一答复 (按钮类子控件的背景刷)
// ------------------------------------------------------------
// Button 类 (BUTTON 窗口类) 通过 WM_CTLCOLORBTN 向**父窗**要绘制用刷子。分两种:
//   (1) CheckBox / OptionButton: VB6 语义 = **透明**。之前返回 HOLLOW_BRUSH 即可,
//       因为它们的文字直接坐在父窗底色上, 用空刷 → 不画背景 → 透出父窗灰底。
//   (2) Frame (BS_GROUPBOX): 经典 (关主题后) groupbox 的**标题**由 BUTTON 绘制器
//       先 `FillRect(标题矩形, 该刷子)` 再 `DrawText` —— 返回 HOLLOW_BRUSH 会让
//       这块矩形**什么都不填**, 于是露出 groupbox 自身窗口的底色 (经典 BUTTON 是
//       白), 表现为标题后面一条**白色填充块** (用户实测)。VB6 里 Frame 标题是坐在
//       父窗 BackColor 上的 ⇒ 这里必须返回**父窗底色的实心刷** (通常 240 灰)。
// 判据: 子控件的 GWL_STYLE & 0xF == BS_GROUPBOX(0x7)。其余 Button 类仍走空刷。
// 实心刷缓存在子控件窗口属性上 (按控件一份, 值变了由 vb6_SetControlBackColor 失效)。
// ============================================================
LRESULT vb6_CtlColorBtnBrush(HWND child, HWND parent) {
    LONG_PTR st = child ? GetWindowLongPtrW(child, GWL_STYLE) : 0;
    if ((st & 0x0000000FL) != 0x7L) {
        // 非 groupbox: CheckBox/OptionButton/命令按钮 → 透明语义 (空刷)。
        return (LRESULT)GetStockObject(HOLLOW_BRUSH);
    }
    // 账 #305 第393刀: groupbox 标题底 = **自身** BackColor (未显式设色回落 BTNFACE = 240 灰),
    // 与 vb6forms.c::vb6_GBoxTitleBg 同口径 —— VB6 Frame 是不透明控件, 填自身色而非父窗色,
    // 否则父窗非默认色 (如白 Form) 时会把 Frame 填白 (本刀症状①)。
    COLORREF bg = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)child));
    HBRUSH br = (HBRUSH)GetPropW(child, L"VB6_GbCapBrush");
    if (br) {
        // 缓存命中: 若父窗底色已变, 需要重建 (色值存在 VB6_GbCapColor 上)。
        COLORREF cached = (COLORREF)(INT_PTR)GetPropW(child, L"VB6_GbCapColor");
        if (cached == bg) return (LRESULT)br;
        DeleteObject(br);
        RemovePropW(child, L"VB6_GbCapBrush");
    }
    br = CreateSolidBrush(bg);
    if (!br) return (LRESULT)GetStockObject(HOLLOW_BRUSH);
    SetPropW(child, L"VB6_GbCapBrush", (HANDLE)br);
    SetPropW(child, L"VB6_GbCapColor", (HANDLE)(INT_PTR)bg);
    return (LRESULT)br;
}

// ============================================================
// 账 #305 第394刀: VB6 Graphical OptionButton/CheckBox (Style=1) 的唯一自绘出口。
// 症状 (CheckBoxCombo demo optBackColor/optForeColor 色块): 原生 BS_AUTORADIOBUTTON/
// BS_AUTOCHECKBOX | BS_PUSHLIKE 在带 v6 清单的进程里被主题画成**灰按钮**, 从不读设计器
// BackColor, 5 枚色块全灰 = 症状③。
// 做法: 保留原生 style 类型位 (分组/选中/BM_GETCHECK 全靠它, BS_OWNERDRAW 与 BS_AUTORADIOBUTTON
// 在 4 位类型域互斥所以不用), 只由**控件子类的 WM_PAINT** 调本函数把画面接管过来:
//   · 客户区填 vb6_GetControlBackColor (vb6_SetControlBackColor 已把设计器色写进窗口属性;
//     未设回落 BTNFACE) 经唯一翻译 vb6_ColorToColorRef (系统色 &H8000000n → GetSysColor);
//   · 边框按选中态画: BM_GETCHECK==BST_CHECKED → EDGE_SUNKEN (按下), 否则 EDGE_RAISED
//     —— 复刻 VB6 graphical 钮「选中=凹、未选=凸」;
//   · 有 Caption 则用 vb6_GetControlForeColor 居中画字 (demo 色块无字, 通用工程有)。
// 声明进 vb6forms_prop.h, 生成代码经该头可见 (与 vb6_SetControl*Color 同族出口)。
// ============================================================
void vb6_PaintGraphicalButton(HWND hwnd) {
    if (!hwnd) return;
    PAINTSTRUCT ps;
    HDC hdc = BeginPaint(hwnd, &ps);
    if (!hdc) return;
    RECT rc; GetClientRect(hwnd, &rc);
    COLORREF bg = vb6_ColorToColorRef(vb6_GetControlBackColor((void*)hwnd));
    HBRUSH fill = CreateSolidBrush(bg);
    if (fill) { FillRect(hdc, &rc, fill); DeleteObject(fill); }
    // 选中态: 单选钮/复选钮自绘时读自己的 check 态 (原生 BS_AUTORADIO/CHECK 仍在维护它)。
    LRESULT chk = SendMessageW(hwnd, BM_GETCHECK, 0, 0);
    UINT edge = (chk == BST_CHECKED) ? EDGE_SUNKEN : EDGE_RAISED;
    DrawEdge(hdc, &rc, edge, BF_RECT);
    // Caption 若有, 按 ForeColor 居中画 (VB6 graphical 钮可带文字)。
    wchar_t cap[256] = { 0 };
    int cn = GetWindowTextW(hwnd, cap, 256);
    if (cn > 0) {
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, vb6_ColorToColorRef(vb6_GetControlForeColor((void*)hwnd)));
        HFONT hf = vb6_ControlFont(hwnd);
        HFONT old = hf ? (HFONT)SelectObject(hdc, hf) : NULL;
        RECT trc = rc;
        DrawTextW(hdc, cap, -1, &trc, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS);
        if (old) SelectObject(hdc, old);
    }
    EndPaint(hwnd, &ps);
}

// ============================================================
// Fix 185: 控件级绘制入口 PictureBox.Print / PictureBox.Cls
// ============================================================
//
// DC 来源只有下面这一处口径（账 #196）：_Paint 派发时挂上的 VB6_PaintDC（BeginPaint/
// EndPaint 之间才有效，绝不能 ReleaseDC），否则回落 GetDC。VB6 允许在非 _Paint 时机
// Print，效果就是画在屏幕上、下次重绘即消失，这里保持同样的宽松度。
// 笔位不在这里（账 #239）：Print/Cls 都转调 vb6forms_draw.c 的同一份实现，
// 笔位那份全仓唯一存储（VB6_CurrentX/Y，float）由它去问。
//
// 账 #196：**「这枚控件的绘图 DC 从哪儿来」只有下面这一处口径**（与 `.hDC` 共用）。
// 区别只在句柄归谁：Print/Cls 这类内部调用用完就 ReleaseDC；而交回给 VB 代码的
// `.hDC` 必须留着 —— VB6 是一个对象一张 hDC，反复读要读回同一个值，所以那一档
// 按 HWND 缓存进窗口属性 `VB6_ObjectDC`，由 PictureBox/Image 那层自己的 WM_DESTROY
// 归还（见 vb6forms_picture_prop.c）。以前这条没处走：`.hDC` 只能撞
// `cgen_expr_with.cpp` 那条 "hwnd.成员" 兜底 = C2039（真工程物证 ucTreeMaps PropPagFMR.c:74）。

HDC vb6_ControlDrawDC(HWND hw, BOOL* pFromPaint) {
    HDC hdc = (HDC)GetPropW(hw, L"VB6_PaintDC");
    *pFromPaint = (hdc != NULL) ? TRUE : FALSE;
    if (hdc) return hdc;
    return GetDC(hw);
}

intptr_t vb6_GetControlHDC(void* hwnd) {
    if (!hwnd) return 0;
    HWND hw = (HWND)hwnd;
    // b891: 先看派发期的 PaintDC；不在 Paint 里时先看 AutoRedraw 记忆 DC，命中就不必
    // GetDC+ReleaseDC 白拿白还一张窗口 DC (旧路径每次取 .hDC 都先 GetDC 再放)。
    HDC paintDC = (HDC)GetPropW(hw, L"VB6_PaintDC");
    if (paintDC) return (intptr_t)paintDC;
    HDC ard = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
    if (ard) {
        /* VB6 .hdc 是带控件当前 Font / ForeColor 的 DC: 直接对 PictureBox.hdc 调
         * TextOut 的代码 (RagButton2.ctl 的 WriteText) 依赖这层状态; 否则 ARDC 用
         * CreateCompatibleDC 的 stock 字体和默认色, 文字尺寸/颜色都错。 */
        HFONT hF = vb6_ControlFont(hw);
        if (hF) SelectObject(ard, hF);
        SetTextColor(ard, vb6_ColorToColorRef(vb6_GetControlForeColor(hw)));
        SetBkMode(ard, TRANSPARENT);
        /* VB6 语义: 往 AutoRedraw 记忆 DC 画完, 屏幕会在泵里跟着重绘 (Cls/hdc 绘制
         * 都不显式 Refresh, 环形菜单的定时器动画全靠这一点上屏)。C3 此前缺这一步:
         * ARDC 内容每 10ms 都在更新, 但没人 InvalidateRect → 窗口停在首次 WM_PAINT
         * 的平图 (3DMenu 实测: ARDC 里环+底图齐全, 屏幕恒 F0F0F0)。标记脏即可,
         * 不在这里 UpdateWindow — 绘制还没结束, 重绘交给泵在本 tick 回调返回后做。 */
        InvalidateRect(hw, NULL, FALSE);
        return (intptr_t)ard;
    }
    BOOL fromPaint = FALSE;
    HDC hdc = vb6_ControlDrawDC(hw, &fromPaint);   // 口径只有上面那一处
    if (!hdc) return 0;
    if (fromPaint) return (intptr_t)hdc;           // 派发期那张：既不缓存也不释放
    HDC held = (HDC)GetPropW(hw, L"VB6_ObjectDC");
    if (held) { ReleaseDC(hw, hdc); return (intptr_t)held; }   // 刚才那张是白拿的
    SetPropW(hw, L"VB6_ObjectDC", (HANDLE)hdc);
    return (intptr_t)hdc;
}

// 账 #196：按 HWND 的**文字量**（TextHeight / TextWidth）。两头都要对上才成立：
// ① 量的是**这枚控件自己的字体** —— 与上面 Print 同一口径（WM_GETFONT），不是屏幕默认字体
//    （Fix 129 在 UserControl 那一族栽过的同一件事）；DC 也从同一处权威拿，字体的 DPI 才与
//    落笔的 DPI 同源。② 交回的单位是**这枚控件自己的 ScaleMode** —— 像素量完必须过
//    vb6_ScalePxToUser（账 #177 那条：缇型对象上直接交像素，比同一枚控件的 ScaleWidth 小 15 倍）。
// 语料物证：Charts 2020/ucTreeMaps 的 PropPagFMR.pag:265 `.CurrentY + .TextHeight(Text)` ——
// 量出来的数是要加到画笔光标上的，单位错了行距就错了。
static int vb6_ControlMeasureTextPx(void* hwnd, BSTR text, int wantWidth) {
    HWND hw = (HWND)hwnd;
    int len = text ? (int)SysStringLen(text) : 0;
    if (!len) return 0;
    BOOL fromPaint = FALSE;
    // b891: AutoRedraw 控件/窗体的 TextWidth/TextHeight 直接用记忆 DC 量字，
    // 不再每次 GetDC(hw)+ReleaseDC；量字只问字体/DC，不依赖窗口 DC 状态。
    HDC hdc = (HDC)GetPropW(hw, L"VB6_PaintDC");
    if (hdc) {
        fromPaint = TRUE;
    } else {
        hdc = (HDC)GetPropW(hw, L"VB6_AutoRedrawDC");
        if (hdc) fromPaint = TRUE;
        else hdc = vb6_ControlDrawDC(hw, &fromPaint);
    }
    if (!hdc) return 0;
    HFONT hFont = vb6_ControlFont(hw);   // 账 #200: 字体只从 vb6_ControlFont 那一处问
    HFONT hOld = hFont ? (HFONT)SelectObject(hdc, hFont) : NULL;
    SIZE sz = { 0, 0 };
    GetTextExtentPoint32W(hdc, text, len, &sz);
    if (hOld) SelectObject(hdc, hOld);
    if (!fromPaint) ReleaseDC(hw, hdc);
    return wantWidth ? sz.cx : sz.cy;
}

// 返回档刻意用 **float**：VB6 的 TextHeight/TextWidth 就是 Single，RTL 这头直接交 Single
// 宽的数 ⇒ 生成 C 里 `t = picA.TextHeight(s)` 不必再靠 double→float 的隐式收窄（C4244）。
float vb6_ControlTextWidth(void* hwnd, void* bstrText) {
    if (!hwnd) return 0;
    return (float)vb6_ScalePxToUser((double)vb6_ControlMeasureTextPx(hwnd, (BSTR)bstrText, 1),
                                    vb6_WindowScaleModeSelf(hwnd), 0);
}

float vb6_ControlTextHeight(void* hwnd, void* bstrText) {
    if (!hwnd) return 0;
    return (float)vb6_ScalePxToUser((double)vb6_ControlMeasureTextPx(hwnd, (BSTR)bstrText, 0),
                                    vb6_WindowScaleModeSelf(hwnd), 1);
}

// 账 #221 = C29-PL-a: VB6 的 Picture.Line 落到原生 GDI。
//
// 为什么非补不可: 语料里那 8 条 Line 调用全发成
// `vb6_ComCallObject(vb6_ComGetObjectProp(vb6_hwnd_PictureN, L"Line"), L"Item", {...}, 6)`
// —— 先把方法名当**属性**取、再对取回的东西取 Item。而 RTL 两处都把 Line 登记成
// 「认识但什么都不做」(vb6forms_axcontainer.c 的属性位交回 Empty + uc_hostmodel_call.inc
// 的 return 1)，于是**两跳都返回成功、两跳都不落笔** —— 编得过、跑得起、画面空白。
//
// 账 #239 第三枚: 与 vb6_ControlPrint / vb6_ControlCls 同形 —— 笔位/DC/色/单位四件经
// 账 #233/#234/#235/#237 已收成全仓唯一权威 (vb6_GetCurrentX / vb6_DrawAcquire /
// vb6_GetControlForeColor / vb6_ScaleUserToPx 都对控件 HWND 成立), 转发 vb6_Form_Line
// 不引入第二套口径。has 位 (起点省略 = 取当前笔位) 与「Line 之后笔位移到终点」由
// Form_Line (vb6forms_draw.c:201 / :253) 兜下 —— 此前旧体「刻意没做」的那两头随转发一并补上。
// style 位口径同 Form: 1=B 矩形 / 2=C 椭圆 / 4=F 填充 (BF=5), parser 折旗标那一张表;
// color 传负数 = "没写颜色", 落到控件自己的 ForeColor。
void vb6_ControlLine(void* hwnd,
                     int32_t step1, int32_t has1, double x1, double y1,
                     int32_t step2, int32_t has2, double x2, double y2,
                     int32_t hasColor, int32_t color,
                     int32_t style) {
    vb6_Form_Line(hwnd, step1, has1, x1, y1, step2, has2, x2, y2,
                  hasColor, color, style);
}

// 账 #239: 这两条以前是本族**另写的一份**实现 —— 笔位存在窗口属性 VB6_PrintX/Y 上、
// 按像素推进，既不读 pic.CurrentX/CurrentY 也不动它们（实测把笔位放到 20 像素后 Print，
// 墨仍落在第 2 行；Print 之后 CurrentY 的推进是 0，而同一枚控件自己答 TextHeight = 13）。
// Form 那一族的 vb6_Form_Print / vb6_Form_Cls 经过 #233(笔位) #234(DC) #235(色)
// #237(单位) 之后，五件都问的已经是全仓唯一的权威 ⇒ 这里直接转调：控件与窗体的
// Print/Cls 从此同一份代码，缺的那件补上，抄的那份撤掉。
void vb6_ControlCls(void* hwnd) {
    vb6_Form_Cls(hwnd);
}

void vb6_ControlPrint(void* hwnd, void* bstrText) {
    vb6_Form_Print(hwnd, bstrText);
}


// ============================================================
// C29-9 / D6: CommonDialog —— 原生 comdlg32，**不再走 MSComDlg.OCX**
// ============================================================
// 为什么必须换：那个 OCX 只有 32 位，x64 进程里 CoCreateInstance 直接失败，于是
// 今天这枚控件在 64 位下是静默空转（029 §九 给了实测读数：属性读回全空、ShowOpen
// 不出现、退出码照旧 0）。
//
// 实现口径：
//   * 属性宿主 = 一枚自注册的不可见子窗口 `VB6_COMMONDIALOG`（0x0、不带 WS_VISIBLE）。
//     有了句柄，字符串/整数属性就照 DirListBox 那一族同一套 SetPropW 存法走，cgen 的
//     "readFn(hwnd)" / "writeFn(hwnd, v)" 形状完全不用特判。
//     整数一律存 val+1：SetPropW(hwnd, name, (HANDLE)0) 与"从没设过"不可分辨，
//     而 Flags / Color / Min 的合法取值域含 0（C29-1a 那条教训）。
//   * API 只经 LoadLibrary + GetProcAddress 取（照 vb6_di_com_stubs.c 里 GDI+ 那条例子）
//     => 不给工具链加新的 import lib 依赖。
//   * VB6 的 Filter 用竖线串，原生 OPENFILENAME 要 `\0` 分隔的成对表 —— 折叠集中在
//     vb6_CdFoldFilter 一处做；读回时原样返回竖线串（VB6 的读数口径）。
//   * 取消：CancelError=True 时报 32755（VB6 的 cdlCancel），且**不改**已有读数。

#include <commdlg.h>

// 本模块的头链没引 vb6rtl_array.h，而取消路径要报 VB6 的 32755 —— 不声明就会踩
// "隐式原型"那一刀（C29-1b 刚被咬过：返回指针的函数按 int 取）。照 vb6com_internal.h 同法补一句。
extern void vb6_RaiseError(int32_t errNum, void* description);

static HMODULE vb6_ComDlgModule(void) {
    static HMODULE hMod = NULL;
    if (!hMod) hMod = LoadLibraryW(L"comdlg32.dll");
    return hMod;
}

static const wchar_t* vb6_CdDupSrc(const wchar_t* s) { return s ? s : (const wchar_t*)L""; }

static wchar_t* vb6_CdDupStr(const wchar_t* s) {
    s = vb6_CdDupSrc(s);
    size_t n = wcslen(s) + 1;
    wchar_t* b = (wchar_t*)HeapAlloc(GetProcessHeap(), 0, n * sizeof(wchar_t));
    if (b) wcscpy_s(b, n, s);
    return b;
}

static wchar_t* vb6_CdGetStr(void* hwnd, const wchar_t* key) {
    if (!hwnd) return SysAllocString(L"");
    HANDLE h = GetPropW((HWND)hwnd, key);
    return SysAllocString(h ? (const wchar_t*)h : (const wchar_t*)L"");
}

static void vb6_CdSetStr(void* hwnd, const wchar_t* key, const wchar_t* v) {
    if (!hwnd) return;
    HANDLE old = GetPropW((HWND)hwnd, key);
    if (old) { RemovePropW((HWND)hwnd, key); HeapFree(GetProcessHeap(), 0, old); }
    SetPropW((HWND)hwnd, key, vb6_CdDupStr(v));
}

static int vb6_CdGetInt(void* hwnd, const wchar_t* key, int dflt) {
    if (!hwnd) return dflt;
    HANDLE h = GetPropW((HWND)hwnd, key);
    return h ? (int)(INT_PTR)h - 1 : dflt;
}

static void vb6_CdSetInt(void* hwnd, const wchar_t* key, int v) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, key, (HANDLE)(INT_PTR)(v + 1));
}

#define VB6_CD_STR(Name, Key)                                                \
    wchar_t* vb6_CdGet##Name(void* hwnd) { return vb6_CdGetStr(hwnd, Key); }  \
    void vb6_CdSet##Name(void* hwnd, wchar_t* v) { vb6_CdSetStr(hwnd, Key, v); }

#define VB6_CD_INT(Name, Key, Dflt)                                          \
    int vb6_CdGet##Name(void* hwnd) { return vb6_CdGetInt(hwnd, Key, Dflt); } \
    void vb6_CdSet##Name(void* hwnd, int v) { vb6_CdSetInt(hwnd, Key, v); }

VB6_CD_STR(Filter,      L"VB6_Cd_Filter")
VB6_CD_STR(FileName,    L"VB6_Cd_FileName")
VB6_CD_STR(FileTitle,   L"VB6_Cd_FileTitle")
VB6_CD_STR(DialogTitle, L"VB6_Cd_DialogTitle")
VB6_CD_STR(InitDir,     L"VB6_Cd_InitDir")
VB6_CD_STR(DefaultExt,  L"VB6_Cd_DefaultExt")
VB6_CD_STR(FontName,    L"VB6_Cd_FontName")
VB6_CD_INT(Flags,       L"VB6_Cd_Flags",       0)
// CancelError 是布尔：VB6 的 True 是 **-1**，而整数袋存的是 val+1（避开 SetPropW 存 0
// 与"从没设过"不可分辨那一坑）⇒ -1 会被存成 0、读回来变成 False。这里单独 normalize：
// 存 0/1 再 +1，读回按 VB6 口径给 0 / -1。
int vb6_CdGetCancelError(void* hwnd) {
    return vb6_CdGetInt(hwnd, L"VB6_Cd_CancelError", 0) ? -1 : 0;
}
void vb6_CdSetCancelError(void* hwnd, int v) {
    vb6_CdSetInt(hwnd, L"VB6_Cd_CancelError", v ? 1 : 0);
}

VB6_CD_INT(Color,       L"VB6_Cd_Color",       0)
VB6_CD_INT(Min,         L"VB6_Cd_Min",         0)
VB6_CD_INT(Max,         L"VB6_Cd_Max",         0)
VB6_CD_INT(Copies,      L"VB6_Cd_Copies",      1)
VB6_CD_INT(FontSize,    L"VB6_Cd_FontSize",    0)
// Fix <vbeclipse>: FilterIndex (1 基, 默认 1) —— OPENFILENAME.nFilterIndex 直通
VB6_CD_INT(FilterIndex, L"VB6_Cd_FilterIndex", 1)

#undef VB6_CD_STR
#undef VB6_CD_INT

// 自注册的不可见类。WndProc 什么都不做 —— 它只是属性袋，外加用 GetParent 拿模态父窗。
static LRESULT CALLBACK vb6_CdWndProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    return DefWindowProcW(h, m, w, l);
}

// C29-T: Timer 的身份类（同样不可见、同样只当句柄用 —— 计时器真正的状态在
// vb6forms.c 的 g_timerTable 里，按这个句柄找回那一格）。
static LRESULT CALLBACK vb6_TimerWndProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    return DefWindowProcW(h, m, w, l);
}

void vb6_RegisterTimerClass(void* hInstance) {
    static BOOL done = FALSE;
    if (done) return;
    WNDCLASSW wc;
    ZeroMemory(&wc, sizeof(wc));
    wc.lpfnWndProc   = vb6_TimerWndProc;
    wc.hInstance     = (HINSTANCE)hInstance;
    wc.lpszClassName = L"VB6_TIMER";
    if (RegisterClassW(&wc)) done = TRUE;
}

void vb6_RegisterCommDialogClass(void* hInstance) {
    static BOOL done = FALSE;
    if (done) return;
    WNDCLASSW wc;
    ZeroMemory(&wc, sizeof(wc));
    wc.lpfnWndProc   = vb6_CdWndProc;
    wc.hInstance     = (HINSTANCE)hInstance;
    wc.lpszClassName = L"VB6_COMMONDIALOG";
    if (RegisterClassW(&wc)) done = TRUE;
}

// VB6 "文本 (*.txt)|*.txt|所有文件 (*.*)|*.*" -> 原生成对表（每段以 \0 结束、整体再补一个 \0）
static void vb6_CdFoldFilter(const wchar_t* src, wchar_t* dst, size_t dstChars) {
    size_t o = 0;
    if (!src || !*src) { dst[0] = 0; dst[1] = 0; return; }
    const wchar_t* p = src;
    while (*p && o + 2 < dstChars) {
        const wchar_t* bar = wcschr(p, L'|');
        size_t len = bar ? (size_t)(bar - p) : wcslen(p);
        if (len > dstChars - o - 2) len = dstChars - o - 2;
        for (size_t i = 0; i < len; i++) dst[o++] = p[i];
        dst[o++] = 0;                       // 段结束
        if (!bar) break;                    // 落单的一段（VB6 要求描述与模式成对）
        p = bar + 1;
    }
    dst[o] = 0;                             // 表结束
}

static HWND vb6_CdOwner(void* hwnd) {
    HWND h = (HWND)hwnd;
    HWND p = h ? GetParent(h) : NULL;
    return p ? p : h;
}

static void vb6_CdCancel(void* hwnd) {
    if (vb6_CdGetCancelError(hwnd))
        vb6_RaiseError(32755, SysAllocString(L"Dialog was canceled by the user"));
}

// ai/029 C29-9b: 「起窗自关」探针 —— 让模态对话框这条判据能在无头环境里跑。
// 只有环境变量 C3_CDPROBE=1 才上膛，不设时这条路完全不存在（现有 ctrldlg 用例逐字不变）。
// 线程只认**本线程**创建的 #32770（EnumThreadWindows），所以不会去关别人的窗；发过去的
// WM_COMMAND/IDCANCEL 就是「用户点了取消」那条出口。于是「对话框真出现过」这条判据的断点
// 就是取消出口本身：框没出现 ⇒ 没人取消 ⇒ CancelError 不会报 32755。线程只认两条出口
// ——命中(Fired)与撤膛(Stop)——，都等不到才由 60 s 保险丝罢手（真兜底是套件的逐例预算，
// §B140 那张表；这一格的重复收费记在 §B157）。
typedef struct { DWORD tid; } vb6_CdProbeArgs;

static volatile LONG vb6_CdProbeFired = 0;
static volatile LONG vb6_CdProbeStop = 0;

static BOOL CALLBACK vb6_CdProbeEnum(HWND h, LPARAM lp) {
    wchar_t cls[16] = {0};
    (void)lp;
    if (GetClassNameW(h, cls, 16) > 0 && wcscmp(cls, L"#32770") == 0) {
        PostMessageW(h, WM_COMMAND, (WPARAM)IDCANCEL, MAKELPARAM(BN_CLICKED, 0));
        InterlockedExchange(&vb6_CdProbeFired, 1);
        return FALSE;
    }
    return TRUE;
}

static DWORD WINAPI vb6_CdProbeProc(LPVOID arg) {
    vb6_CdProbeArgs a = *(vb6_CdProbeArgs*)arg;
    free(arg);
    // 出口只有两条，且都是真事件：Fired = 那一发 WM_COMMAND/IDCANCEL 已经递进框里；
    // Stop = 调用方已经从 pFn 回来（撤膛）。改前这里问的是一枚**没人写**的 `found`（回调只
    // (void)lp 就返回了），于是命中之后线程照样每拍重数一遍窗口、把取消一遍遍投进
    // 正在关的框 —— 本机 8 枚忙等压 4 vCPU 实测一枚框吃到 259 发、同一枚 ShowSave 的墙钟
    // 从空载 0.22 s 推到 4.64 s，而这笔放大正是门 #548/#569 那两轮吃满具名 150 s 预算的因
    // （台账 §B157）。Fired 从前有写者没读者，哨兵 check_run_budget 的 B7 现在两头都钉。
    // 保险丝按**毫秒**记：Sleep(10) 实测落在 15.6 ms 的系统 tick 上、压满时更长，所以拍数
    // 不是时间单位，拿它当上限就是拿运气当上限。
    const DWORD fuse = GetTickCount() + 60000;
    for (;;) {
        EnumThreadWindows(a.tid, vb6_CdProbeEnum, 0);
        if (InterlockedCompareExchange(&vb6_CdProbeFired, 0, 0)) break;
        if (InterlockedCompareExchange(&vb6_CdProbeStop, 0, 0)) break;
        if ((LONG)(GetTickCount() - fuse) >= 0) break;
        Sleep(10);
    }
    return 0;
}

static int vb6_CdProbeOn(void) {
    static int cached = -1;
    if (cached < 0) {
        wchar_t b[8];
        cached = (GetEnvironmentVariableW(L"C3_CDPROBE", b, 8) > 0) ? 1 : 0;
    }
    return cached;
}

// 返回句柄表示已上膛（调用方要 CloseHandle）；0 = 不上膛。
static HANDLE vb6_CdProbeArm(void) {
    if (!vb6_CdProbeOn()) return 0;
    InterlockedExchange(&vb6_CdProbeStop, 0);
    InterlockedExchange(&vb6_CdProbeFired, 0);   // 每一发重新归零：线程读的就是它，不归零则第二发 Show* 会看见第一发的命中、一发都不投
    vb6_CdProbeArgs* a = (vb6_CdProbeArgs*)malloc(sizeof(vb6_CdProbeArgs));
    if (!a) return 0;
    a->tid = GetCurrentThreadId();
    DWORD id = 0;
    HANDLE h = CreateThread(NULL, 0, vb6_CdProbeProc, a, 0, &id);
    if (!h) free(a);
    return h;
}

// 撤膛必须真撤：上一发的线程还活着就会去关**下一发** Show* 的框。Stop 落地后它最多再睡一拍
// （实测 15.6 ms）就退，所以这里等 2 s 是够的 —— 改前那句「一直轮到 4 s」把拍数当成了时间。
static void vb6_CdProbeDisarm(HANDLE h) {
    if (h) {
        InterlockedExchange(&vb6_CdProbeStop, 1);
        WaitForSingleObject(h, 2000);
        CloseHandle(h);
    }
}

static const wchar_t* vb6_CdBaseName(const wchar_t* full) {
    const wchar_t* s = wcsrchr(full, L'\\');
    if (!s) s = wcsrchr(full, L'/');
    return s ? s + 1 : full;
}

int vb6_CdShowFile(void* hwnd, int saveAs) {
    HMODULE m = vb6_ComDlgModule();
    if (!hwnd || !m) return 0;
    typedef BOOL (WINAPI *FnOFN)(LPOPENFILENAMEW);
    FnOFN pFn = (FnOFN)(void*)GetProcAddress(m, saveAs ? "GetSaveFileNameW" : "GetOpenFileNameW");
    if (!pFn) return 0;

    wchar_t filter[2048];
    wchar_t* filtVB = vb6_CdGetFilter(hwnd);
    vb6_CdFoldFilter(filtVB, filter, 2048);
    SysFreeString(filtVB);

    wchar_t file[1024] = {0};
    wchar_t title[1024] = {0};
    wchar_t initDir[1024] = {0};
    wchar_t defExt[64] = {0};
    wchar_t* s;
    s = vb6_CdGetFileName(hwnd);    wcsncpy_s(file, 1024, s, _TRUNCATE);  SysFreeString(s);
    s = vb6_CdGetDialogTitle(hwnd); wcsncpy_s(title, 1024, s, _TRUNCATE); SysFreeString(s);
    s = vb6_CdGetInitDir(hwnd);     wcsncpy_s(initDir, 1024, s, _TRUNCATE); SysFreeString(s);
    s = vb6_CdGetDefaultExt(hwnd);  wcsncpy_s(defExt, 64, s, _TRUNCATE);  SysFreeString(s);

    OPENFILENAMEW ofn;
    ZeroMemory(&ofn, sizeof(ofn));
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner   = vb6_CdOwner(hwnd);
    ofn.lpstrFilter = filter[0] ? filter : NULL;
    ofn.lpstrFile   = file;
    ofn.nMaxFile    = 1024;
    ofn.lpstrInitialDir = initDir[0] ? initDir : NULL;
    ofn.lpstrDefExt     = defExt[0] ? defExt : NULL;
    ofn.lpstrTitle      = title[0] ? title : (saveAs ? L"Save As" : L"Open");
    ofn.Flags = (DWORD)vb6_CdGetFlags(hwnd) | OFN_EXPLORER | OFN_HIDEREADONLY;
    if (saveAs) ofn.Flags |= OFN_OVERWRITEPROMPT;
    ofn.nFilterIndex = (DWORD)vb6_CdGetFilterIndex(hwnd);

    HANDLE probe = vb6_CdProbeArm();
    int shown = pFn(&ofn);
    vb6_CdProbeDisarm(probe);
    if (!shown) { vb6_CdCancel(hwnd); return 0; }
    vb6_CdSetStr(hwnd, L"VB6_Cd_FileName", file);
    vb6_CdSetStr(hwnd, L"VB6_Cd_FileTitle", vb6_CdBaseName(file));
    return 1;
}

int vb6_CdShowOpen(void* hwnd) { return vb6_CdShowFile(hwnd, 0); }
int vb6_CdShowSave(void* hwnd) { return vb6_CdShowFile(hwnd, 1); }

int vb6_CdShowColor(void* hwnd) {
    HMODULE m = vb6_ComDlgModule();
    if (!hwnd || !m) return 0;
    typedef BOOL (WINAPI *FnCC)(LPCHOOSECOLORW);
    FnCC pFn = (FnCC)(void*)GetProcAddress(m, "ChooseColorW");
    if (!pFn) return 0;
    static COLORREF g_cCustom[16] = {0};
    CHOOSECOLORW cc;
    ZeroMemory(&cc, sizeof(cc));
    cc.lStructSize  = sizeof(cc);
    cc.hwndOwner    = vb6_CdOwner(hwnd);
    cc.rgbResult    = (COLORREF)vb6_CdGetColor(hwnd);
    cc.lpCustColors = g_cCustom;
    cc.Flags        = (DWORD)vb6_CdGetFlags(hwnd) | CC_ANYCOLOR | CC_RGBINIT;
    HANDLE probe = vb6_CdProbeArm();
    int shown = pFn(&cc);
    vb6_CdProbeDisarm(probe);
    if (!shown) { vb6_CdCancel(hwnd); return 0; }
    vb6_CdSetColor(hwnd, (int)cc.rgbResult);
    return 1;
}

int vb6_CdShowFont(void* hwnd) {
    HMODULE m = vb6_ComDlgModule();
    if (!hwnd || !m) return 0;
    typedef BOOL (WINAPI *FnCF)(LPCHOOSEFONTW);
    FnCF pFn = (FnCF)(void*)GetProcAddress(m, "ChooseFontW");
    if (!pFn) return 0;
    LOGFONTW lf;
    ZeroMemory(&lf, sizeof(lf));
    wchar_t face[64] = {0};
    wchar_t* s = vb6_CdGetFontName(hwnd);
    wcsncpy_s(face, 64, s, _TRUNCATE);
    SysFreeString(s);
    wcscpy_s(lf.lfFaceName, (size_t)_countof(lf.lfFaceName), face);

    CHOOSEFONTW cf;
    ZeroMemory(&cf, sizeof(cf));
    cf.lStructSize = sizeof(cf);
    cf.hwndOwner   = vb6_CdOwner(hwnd);
    cf.lpLogFont   = &lf;
    cf.iPointSize  = vb6_CdGetFontSize(hwnd) * 10;
    cf.Flags       = (DWORD)vb6_CdGetFlags(hwnd) | CF_SCREENFONTS | CF_INITTOLOGFONTSTRUCT;
    HANDLE probe = vb6_CdProbeArm();
    int shown = pFn(&cf);
    vb6_CdProbeDisarm(probe);
    if (!shown) { vb6_CdCancel(hwnd); return 0; }
    vb6_CdSetStr(hwnd, L"VB6_Cd_FontName", lf.lfFaceName);
    vb6_CdSetFontSize(hwnd, (int)(cf.iPointSize / 10));
    return 1;
}

int vb6_CdShowPrinter(void* hwnd) {
    HMODULE m = vb6_ComDlgModule();
    if (!hwnd || !m) return 0;
    typedef BOOL (WINAPI *FnPD)(LPPRINTDLGW);
    FnPD pFn = (FnPD)(void*)GetProcAddress(m, "PrintDlgW");
    if (!pFn) return 0;
    PRINTDLGW pd;
    ZeroMemory(&pd, sizeof(pd));
    pd.lStructSize = sizeof(pd);
    pd.hwndOwner   = vb6_CdOwner(hwnd);
    pd.Flags       = (DWORD)vb6_CdGetFlags(hwnd) | PD_RETURNDC;
    pd.nCopies     = (WORD)vb6_CdGetCopies(hwnd);
    pd.nFromPage   = (WORD)vb6_CdGetMin(hwnd);
    pd.nToPage     = (WORD)vb6_CdGetMax(hwnd);
    HANDLE probe = vb6_CdProbeArm();
    int shown = pFn(&pd);
    vb6_CdProbeDisarm(probe);
    if (!shown) { vb6_CdCancel(hwnd); return 0; }
    if (pd.hDC) DeleteDC(pd.hDC);           // v1 不把 DC 交给用户（Printer 对象另立批次）
    vb6_CdSetCopies(hwnd, (int)pd.nCopies);
    return 1;
}

int vb6_CdShowAbout(void* hwnd) {
    HMODULE m = vb6_ComDlgModule();
    if (!hwnd || !m) return 0;
    typedef BOOL (WINAPI *FnSA)(HWND, LPCWSTR, LPCWSTR, HICON);
    FnSA pFn = (FnSA)(void*)GetProcAddress(m, "ShellAboutW");
    if (!pFn) return 0;
    wchar_t* t = vb6_CdGetDialogTitle(hwnd);
    BOOL ok = pFn(vb6_CdOwner(hwnd), (t && *t) ? t : (const wchar_t*)L"About",
                  (const wchar_t*)L"", NULL);
    SysFreeString(t);
    if (!ok) vb6_CdCancel(hwnd);
    return ok ? 1 : 0;
}
