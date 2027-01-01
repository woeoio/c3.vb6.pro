// vb6forms_widget.c - vb6forms 模块拆分: 控件子类化 + 窗体属性 + Label/Button/Menu/Shape 属性 + 绘图属性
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
// P18-F: 控件子类化基础设施
// ============================================================

// 通用控件子类化安装 (属性名 = 本层自己的槽位)
// 账 #185 的口径: **每一层子类用自己的属性名**存它的原始窗口过程 (本层 = VB6_OrigProc,
// RTL 自绘的 PictureBox/Image = VB6_ImageOrigProc, Frame = VB6_GBox_OrigProc,
// 图形按钮 = VB6_GfxBtn_OrigProc, SSTab = VB6_SSTab_OrigProc)。两层同名 ⇒ 后装的那层
// 看见"只装一次"那一问就直接返回, 于是它的事件臂一条也不响 (实测 PictureBox/Image 全灭)。
void vb6_InstallControlSubclass(void* hwnd, void* subclassProc) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    /* Only install once */
    if (GetPropW(hw, L"VB6_OrigProc")) return;
    WNDPROC origProc = (WNDPROC)SetWindowLongPtrW(hw, GWLP_WNDPROC, (LONG_PTR)subclassProc);
    if (origProc) SetPropW(hw, L"VB6_OrigProc", (HANDLE)origProc);
}

// 获取原始窗口过程 (子类化Proc内调用CallWindowProc用)
void* vb6_GetOriginalWndProc(void* hwnd) {
    if (!hwnd) return NULL;
    return (void*)GetPropW((HWND)hwnd, L"VB6_OrigProc");
}

// 移除控件子类化 (WM_DESTROY时调用)
void vb6_RemoveControlSubclass(void* hwnd) {
    if (!hwnd) return;
    HWND hw = (HWND)hwnd;
    WNDPROC origProc = (WNDPROC)GetPropW(hw, L"VB6_OrigProc");
    if (origProc) {
        SetWindowLongPtrW(hw, GWLP_WNDPROC, (LONG_PTR)origProc);
        RemovePropW(hw, L"VB6_OrigProc");
    }
    RemovePropW(hw, L"VB6_MouseTracked");
}

// 启动鼠标跟踪 (TrackMouseEvent封装, 用于MouseEnter/MouseLeave)
void vb6_StartMouseTracking(void* hwnd) {
    if (!hwnd) return;
    TRACKMOUSEEVENT tme;
    tme.cbSize = sizeof(tme);
    tme.dwFlags = TME_LEAVE | TME_HOVER;
    tme.hwndTrack = (HWND)hwnd;
    tme.dwHoverTime = HOVER_DEFAULT;
    TrackMouseEvent(&tme);
}

// ============================================================
// Fix 142: 容器控件把子控件的 WM_COMMAND 转发到窗体 WndProc
// ------------------------------------------------------------
// 子控件(按钮/复选框/文本框等)的通知消息发往其「直接父窗口」(即容器),
// 而生成的窗体 WndProc 只处理自己收到的 WM_COMMAND, 因此容器内子控件的
// Click/Change 事件永远不会派发 (cmdButtonInPic_Click 形同虚设).
// 这里用 comctl32 的 SetWindowSubclass 叠加安装一个转发子类: 收到
// WM_COMMAND 时把消息原样 SendMessage 给顶层窗口(窗体), 由窗体 WndProc
// 按控件 ID 派发. SetWindowSubclass 支持在同一 HWND 上叠加多个子类,
// 与生成代码使用的 vb6_InstallControlSubclass (SetWindowLongPtr 单实例)
// 互不冲突, 且可链式调用原始过程.
// ============================================================
typedef LRESULT (CALLBACK *VB6_SUBCLASSPROC_142)(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
typedef BOOL    (WINAPI   *VB6_SETWNDSUBCLASS_142)(HWND, VB6_SUBCLASSPROC_142, UINT_PTR, DWORD_PTR);
typedef LRESULT (WINAPI   *VB6_DEFSUBCLASSPROC_142)(HWND, UINT, WPARAM, LPARAM);

static VB6_DEFSUBCLASSPROC_142 g_defSubclassProc142 = NULL;
static VB6_SETWNDSUBCLASS_142  g_setWindowSubclass142 = NULL;

static LRESULT CALLBACK vb6_CmdForwardSubclass142(HWND hwnd, UINT msg, WPARAM wp,
                                                  LPARAM lp, UINT_PTR idSub,
                                                  DWORD_PTR refData) {
    (void)idSub; (void)refData;
    /* 账 (C3 事件语义 / TeeChart 示例): 与 WM_COMMAND 同一条理由 —— VB6 的
       HScrollBar/VScrollBar Change 是在**窗体模块**里声明的，而控件在 Frame 里时
       原生通知只到 Frame。原来的转发只认 WM_COMMAND，于是程序化 `Value = 32`
       （vb6_SetScrollValue 发 SB_ENDSCROLL）到 Frame 就停住，Panel.MarginRight 等
       副作用整条丢失（实测：图表整体右移 12px、标题中心 +6px）。两族通知走同一扇门。 */
    if (msg == WM_COMMAND || msg == WM_HSCROLL || msg == WM_VSCROLL) {
        /* 目标是**所属 VB6 窗体**，不是 GA_ROOT：MDI 子窗是 WS_CHILD，
         * GA_ROOT 会一路爬到最外层 MDI 主框架，子窗体自己的 WndProc 根本看不到；
         * 容器里 ComboBox 的 CBN_SELCHANGE 于是静默丢失（企业人事管理系统
         * frmJCDA 的 Picture1→Combo1_Change 不触发，列表为空）。沿父链上行，
         * 到 MDIClient 的下一层（MDI 子窗）或顶层窗口即停。 */
        HWND target = GetParent(hwnd);
        while (target) {
            HWND p = GetParent(target);
            if (!p) break;
            wchar_t pcls[32] = {0};
            GetClassNameW(p, pcls, 31);
            if (wcscmp(pcls, L"MDIClient") == 0) break;
            target = p;
        }
        if (target && target != hwnd) {
            SendMessageW(target, msg, wp, lp);
        }
    }
    if (g_defSubclassProc142) return g_defSubclassProc142(hwnd, msg, wp, lp);
    return DefWindowProcW(hwnd, msg, wp, lp);
}

void vb6_ForwardChildCommands(void* containerHwnd) {
    if (!containerHwnd) return;
    if (!g_setWindowSubclass142) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (!h) return;
        g_setWindowSubclass142 = (VB6_SETWNDSUBCLASS_142)GetProcAddress(h, (LPCSTR)410);
        if (!g_setWindowSubclass142)
            g_setWindowSubclass142 = (VB6_SETWNDSUBCLASS_142)GetProcAddress(h, "SetWindowSubclass");
        g_defSubclassProc142 = (VB6_DEFSUBCLASSPROC_142)GetProcAddress(h, (LPCSTR)413);
        if (!g_defSubclassProc142)
            g_defSubclassProc142 = (VB6_DEFSUBCLASSPROC_142)GetProcAddress(h, "DefSubclassProc");
    }
    if (g_setWindowSubclass142)
        g_setWindowSubclass142((HWND)containerHwnd, vb6_CmdForwardSubclass142, 0x56424346, 0);
}

// ============================================================
// P20-40: Form属性 (KeyPreview/WindowState/ControlBox/MaxButton/MinButton)
// ============================================================

int32_t vb6_GetKeyPreview(void* hwnd) {
    if (!hwnd) return 0;
    return GetPropW((HWND)hwnd, L"VB6_KeyPreview") ? -1 : 0;
}

void vb6_SetKeyPreview(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val) SetPropW((HWND)hwnd, L"VB6_KeyPreview", (HANDLE)1);
    else RemovePropW((HWND)hwnd, L"VB6_KeyPreview");
}

int32_t vb6_GetWindowState(void* hwnd) {
    if (!hwnd) return 0;
    WINDOWPLACEMENT wp;
    wp.length = sizeof(wp);
    if (GetWindowPlacement((HWND)hwnd, &wp)) {
        switch (wp.showCmd) {
            case SW_SHOWMINIMIZED: return 1;
            case SW_SHOWMAXIMIZED: return 2;
            default: return 0;
        }
    }
    return 0;
}

void vb6_MDI_UpdateFrameCaption(void* child);

void vb6_SetWindowState(void* hwnd, int32_t val) {
    if (!hwnd) return;
    HWND h = (HWND)hwnd;
    /* 账 (MDI 布局刀): MDI 子窗的 WindowState **不走 ShowWindow** —— 实测
     * `ShowWindow(child, SW_SHOWMAXIMIZED)` 对 MDI 子窗是空操作: 样式里没有
     * WS_MAXIMIZE (0x54000000 只有 CHILD|VISIBLE|CLIPSIBLINGS), showCmd 仍为 1,
     * 子窗停在创建时那点尺寸 (夹具 mdimax 实测 604x465, MDIClient client 750x500,
     * 右侧/底部各留一条灰带)。MDI 最大化必须发给 MDICLIENT: WM_MDIMAXIMIZE
     * (恢复那一档是 WM_MDIRESTORE), 它才会把子窗铺满客户区并接管标题。 */
    HWND par = GetParent(h);
    wchar_t clsPar[32] = {0};
    if (par) GetClassNameW(par, clsPar, 31);
    int isMdi = (par && _wcsicmp(clsPar, L"MDICLIENT") == 0);
    /* 子窗在自己 Show 里设 Maximized 时, MDI 父窗体通常还没上屏 (VB6 的
     * MDIForm_Load 里 Show 子窗就是这一档) —— MDICLIENT 对不可见客户区里的
     * 子窗不回 WM_MDIMAXIMIZE (实测样式已补齐仍无效)。这里把目标状态挂到子窗
     * 属性上, 父窗体 Show 完之后由 vb6_MDIApplyPendingChildStates 补发。 */
    if (isMdi && val != 0 && !IsWindowVisible(par)) {
        SetPropW(h, L"VB6_PendingWindowState", (HANDLE)(intptr_t)(val + 1));
        return;
    }
    switch (val) {
        case 0:
            if (isMdi) SendMessageW(par, WM_MDIRESTORE, (WPARAM)h, 0);
            else ShowWindow(h, SW_SHOWNORMAL);
            if (isMdi) vb6_MDI_UpdateFrameCaption((void*)h);
            break;
        case 1: ShowWindow(h, SW_MINIMIZE); break;
        case 2:
            if (isMdi) SendMessageW(par, WM_MDIMAXIMIZE, (WPARAM)h, 0);
            else ShowWindow(h, SW_SHOWMAXIMIZED);
            if (isMdi) vb6_MDI_UpdateFrameCaption((void*)h);
            break;
    }
}

/* VB6 的最大化 MDI 子窗把标题合进 MDI 框架: "主标题 - [子窗标题]"。
 * 原生 MDICLIENT 只在 WM_MDIMAXIMIZE 的瞬间改框架标题，之后子窗 Caption
 * 运行期变化 (EPM frmJCDA Form_Load: Me.Caption = gXtmc) 不会跟着刷新；
 * 另外 C3 的窗体 WndProc 不走 DefFrameProc，补一条显式同步。 */
void vb6_MDI_UpdateFrameCaption(void* child) {
    HWND h = (HWND)child;
    if (!h || !IsWindow(h)) return;
    HWND par = GetParent(h);
    if (!par) return;
    wchar_t cls[32] = {0};
    GetClassNameW(par, cls, 31);
    if (_wcsicmp(cls, L"MDICLIENT") != 0) return;
    HWND frame = GetParent(par);
    if (!frame) return;
    wchar_t cur[512] = {0}, cap[512] = {0};
    GetWindowTextW(frame, cur, 511);
    // 剥掉上一次拼上的 " - [...]" 后缀，得到框架基础标题。
    wchar_t* cut = wcsstr(cur, L" - [");
    if (cut && cur[wcslen(cur) - 1] == L']') *cut = L'\0';
    int zoomed = (GetWindowLongPtrW(h, GWL_STYLE) & WS_MAXIMIZE) != 0;
    if (zoomed) {
        GetWindowTextW(h, cap, 511);
        wchar_t out[1100];
        swprintf(out, 1100, L"%ls - [%ls]", cur, cap);
        SetWindowTextW(frame, out);
    } else if (cut) {
        SetWindowTextW(frame, cur);
    }
}

void vb6_SetDesignWindowState(void* hwnd, int32_t val) {
    if (!hwnd) return;
    /* val+1 存属性 (0 = 无属性). 设计期那一档只记不发 —— 建窗那一刻 MDI 子窗
     * 还没归入 MDICLIENT, 发 SW_SHOWMAXIMIZED 会把它按成 0x0 (见 mdimax 夹具)。 */
    SetPropW((HWND)hwnd, L"VB6_DesignWindowState", (HANDLE)(intptr_t)(val + 1));
}

void vb6_ApplyDesignWindowState(void* hwnd) {
    if (!hwnd) return;
    HANDLE v = GetPropW((HWND)hwnd, L"VB6_DesignWindowState");
    if (!v) return;
    int32_t val = (int32_t)(intptr_t)v - 1;
    if (val > 0) vb6_SetWindowState(hwnd, val);
}

/* 账 (b734 第三十三刀): ScaleWidth / ScaleHeight 的**出口型别**从 int32_t 翻成 **float**。
 *
 * 为什么翻: VB6 里这两枚是 **Single** (同族的 ScaleLeft / ScaleTop 也是 Single ——
 * 账 #305 存用户坐标系那一族时就已经按 float 的位图案存了)。宿主模型那一层以前答 Long、
 * 发码那一层 (`vb6_VariantFromValue(vb6_GetScaleWidth(hwnd))`) 也答 Long (装箱口的
 * _Generic 按 **C 类型**分派: int32_t → VT_I4/Long, float → VT_R4/Single) ⇒ 同一个事实
 * 在 VB6 与本仓之间两个答复。b734 把**出口**翻成 float 之后, 强类型那一路的 Variant 装箱
 * 与宿主模型那一层**同时**变成 Single ⇒ 两路同型, 且都对齐 VB6。
 *
 * **值一字未改**: 内部那两处截断 ((int32_t)uW / (int32_t)vb6_ScalePxToUser(...)) 原样留着
 * ⇒ 读出来的数与改前逐位相同, 本刀只改**型别身份**。分数精度 (VB6 的 ScaleWidth 在英寸档
 * 可以带小数) 另记挂账, 不在本刀。
 *
 * 账 (b736 第三十五刀): 那个挂账**结掉了** —— vbUser 那一档的 `(int32_t)uW` / `(int32_t)uH`
 * **去掉** ⇒ 读出来的是用户设出来的那个**小数**。真 VB6 6.00.9782 编译探针实测:
 * `Me.Scale (10.5, 20.25)-(100.5, 100.5)` 之后 ScaleWidth=90 / ScaleHeight=**80.25**
 * (本仓改前答 90 / 80 —— 差的正是那个小数)。**客户区像素/缇那一档的
 * `(int32_t)vb6_ScalePxToUser(...)` 原样留着** —— 那里的整数性是**值域**本身的
 * (像素与缇本来就是整数单位), 不是精度截断, 两回事。
 */
float vb6_GetScaleWidth(void* hwnd) {
    if (!hwnd) return 0.0f;
    double uLeft = 0.0, uTop = 0.0, uW = 0.0, uH = 0.0;
    /* 账 #305: vbUser 那一档的 ScaleWidth 是**用户设出来的跨度**, 不是从客户区像素
       倒推的 —— `Scale (0,0)-(100,100)` 之后读数必须是 100。而 vb6_ScalePxToUser 在
       mode==0 上按 1:1 像素交回客户区像素数, `Line (0,0)-(ScaleWidth, ScaleHeight)`
       这类写法会因为读数与落笔两头口径不同而画不满整窗。 */
    if (vb6_UserScaleOf(hwnd, &uLeft, &uTop, &uW, &uH)) return (float)uW;
    RECT rc;
    if (GetClientRect((HWND)hwnd, &rc)) {
        /* VB6 ScaleWidth: 客户区宽度, 单位 = 该窗口自己的 ScaleMode (账 #175)。
           Fix 184: 缇那一档仍走同一个 DPI 源 (vb6_ScalePxToUser 的 mode==1 分支
           就是 vb6_XToTwipX), 所以窗体 (缺省 1=缇) 的读数与改动前逐字节相同。 */
        int32_t m = vb6_WindowScaleModeSelf(hwnd);
        int32_t v = (int32_t)vb6_ScalePxToUser((double)(rc.right - rc.left), m, 0);
        if (GetEnvironmentVariableW(L"C3_GEOM_TRACE", NULL, 0) > 0) {
            fprintf(stderr, "[C3_GEOM] ScaleWidth win=%p mode=%d px=%ld val=%d\n",
                    (void*)hwnd, (int)m, (long)(rc.right - rc.left), (int)v);
            fflush(stderr);
        }
        return (float)v;
    }
    return 0.0f;
}

float vb6_GetScaleHeight(void* hwnd) {
    if (!hwnd) return 0.0f;
    double uLeft = 0.0, uTop = 0.0, uW = 0.0, uH = 0.0;
    /* 同上 (账 #305): vbUser 的 ScaleHeight 是用户设的跨度, 不是客户区像素。 */
    if (vb6_UserScaleOf(hwnd, &uLeft, &uTop, &uW, &uH)) return (float)uH;
    RECT rc;
    if (GetClientRect((HWND)hwnd, &rc)) {
        /* VB6 ScaleHeight: 客户区高度, 单位同上 (账 #175)。 */
        return (float)(int32_t)vb6_ScalePxToUser((double)(rc.bottom - rc.top),
                                          vb6_WindowScaleModeSelf(hwnd), 1);
    }
    return 0.0f;
}

// 账 #305 那一刀的第四/第五格: ScaleLeft / ScaleTop 与 ScaleWidth / ScaleHeight 是**同一套
// 自定义坐标系的四个数** (`Scale (x1,y1)-(x2,y2)` ⇒ Left=x1 Top=y1 Width=x2-x1 Height=y2-y1),
// 所以读法必须问同一位主人 vb6_UserScaleOf, 不能各自从客户区像素倒推 —— 倒推出来的原点恒 0,
// `Scale (10,20)-(100,100)` 之后读到 0 就是"编得过、跑得起、读数恒 0"那一味。
/* 账 (b735 第三十四刀): ScaleLeft / ScaleTop 的**出口型别**从 int32_t 翻成 **float**。
 *
 * 为什么翻: VB6 里这两枚也是 **Single** (b734 已把同族的 ScaleWidth / ScaleHeight 翻过
 * —— 那一刀顺手记下「同族的 ScaleLeft / ScaleTop 也是 Single」, 就是留给本刀的)。
 * 强类型那一路 (`vb6_VariantFromValue(vb6_GetScaleLeft(hwnd))`) 以前答 Long (装箱口的
 * _Generic 按 **C 类型**分派: int32_t → VT_I4/Long, float → VT_R4/Single), 宿主模型那一层
 * (晚绑定) 也答 Long ⇒ 本仓与 VB6 之间同一个事实两个答复。
 *
 * **权威本来就是同一处**: 这一族四个数 (Left/Top/Width/Height) 都问同一位主人
 * vb6_UserScaleOf ⇒ 值早就是同一个数, 本刀只改**型别身份**。
 *
 * **值一字未改**: 内部那处截断 ((int32_t)uLeft / (int32_t)uTop) 原样留着 ⇒ 读出来的数
 * 与改前逐位相同。分数精度 (VB6 的 ScaleLeft 在英寸档可以带小数) 另记挂账, 不在本刀。
 *
 * 账 (b736 第三十五刀): 那个挂账**结掉了** —— `(int32_t)uLeft` / `(int32_t)uTop`
 * **去掉** ⇒ 读出来的是用户设出来的那个**小数**。真 VB6 6.00.9782 编译探针实测:
 * `Me.Scale (10.5, 20.25)-(100.5, 100.5)` 之后 ScaleLeft=**10.5** / ScaleTop=**20.25**
 * (本仓改前答 10 / 20)。**顺带修掉本仓内部的一处分叉**: vb6forms_draw.c 的落笔那一路
 * **一直**直接用 vb6_UserScaleOf 交出来的 double (不截断) ⇒ 改前读侧答 10 而画侧用 10.5,
 * 同一个坐标系两个数; 现在两路同数。 */
float vb6_GetScaleLeft(void* hwnd) {
    if (!hwnd) return 0.0f;
    double uLeft = 0.0, uTop = 0.0, uW = 0.0, uH = 0.0;
    /* vbUser 那一档的 ScaleLeft 是**用户设出来的原点**, 与 ScaleWidth 同一条口径。 */
    if (vb6_UserScaleOf(hwnd, &uLeft, &uTop, &uW, &uH)) return (float)uLeft;
    /* VB6: 没挂自定义坐标系时原点恒为 0, 与 ScaleMode 取哪一档无关 (缺省坐标系的原点就是
       客户区左上角)。这里刻意不从客户区倒推 —— 倒推只会再答一个 0, 还把"有没有挂坐标系"
       这一问的答案糊掉。 */
    return 0.0f;
}

float vb6_GetScaleTop(void* hwnd) {
    if (!hwnd) return 0.0f;
    double uLeft = 0.0, uTop = 0.0, uW = 0.0, uH = 0.0;
    if (vb6_UserScaleOf(hwnd, &uLeft, &uTop, &uW, &uH)) return (float)uTop;
    return 0.0f;
}

int32_t vb6_GetControlBox(void* hwnd) {
    if (!hwnd) return -1;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    return (style & WS_SYSMENU) ? -1 : 0;
}

void vb6_SetControlBox(void* hwnd, int32_t val) {
    if (!hwnd) return;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    if (val) style |= WS_SYSMENU;
    else style &= ~WS_SYSMENU;
    SetWindowLongW((HWND)hwnd, GWL_STYLE, style);
    SetWindowPos((HWND)hwnd, NULL, 0, 0, 0, 0, SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER);
}

int32_t vb6_GetMaxButton(void* hwnd) {
    if (!hwnd) return -1;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    return (style & WS_MAXIMIZEBOX) ? -1 : 0;
}

void vb6_SetMaxButton(void* hwnd, int32_t val) {
    if (!hwnd) return;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    if (val) style |= WS_MAXIMIZEBOX;
    else style &= ~WS_MAXIMIZEBOX;
    SetWindowLongW((HWND)hwnd, GWL_STYLE, style);
    SetWindowPos((HWND)hwnd, NULL, 0, 0, 0, 0, SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER);
}

int32_t vb6_GetMinButton(void* hwnd) {
    if (!hwnd) return -1;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    return (style & WS_MINIMIZEBOX) ? -1 : 0;
}

void vb6_SetMinButton(void* hwnd, int32_t val) {
    if (!hwnd) return;
    LONG style = GetWindowLongW((HWND)hwnd, GWL_STYLE);
    if (val) style |= WS_MINIMIZEBOX;
    else style &= ~WS_MINIMIZEBOX;
    SetWindowLongW((HWND)hwnd, GWL_STYLE, style);
    SetWindowPos((HWND)hwnd, NULL, 0, 0, 0, 0, SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER);
}

// ============================================================
// P20-39: Label属性 (AutoSize/WordWrap/BackStyle)
// ============================================================

int32_t vb6_GetLabelAutoSize(void* hwnd) {
    if (!hwnd) return 0;
    return GetPropW((HWND)hwnd, L"VB6_AutoSize") ? -1 : 0;
}

void vb6_SetLabelAutoSize(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val) {
        SetPropW((HWND)hwnd, L"VB6_AutoSize", (HANDLE)1);
        HDC hdc = GetDC((HWND)hwnd);
        // Fix 190: 标签文本是 Unicode (窗口层已切 W), 度量必须用 W 版 API ——
        // GetWindowTextA 读 Unicode 窗口会把非 ASCII 降级成 '?', GetTextExtentPoint32A
        // 再按单字节量宽, 中文标签的 AutoSize 宽度会算错 (截字/留白)。
        wchar_t text[2048] = {0};
        GetWindowTextW((HWND)hwnd, text, 2048);
        HFONT hFont = vb6_ControlFont((HWND)hwnd);   // 账 #204: 同一处问法 —— STATIC 自己不应这一问，裸问恒 NULL 就等于按 DC 默认字体算宽度
        HFONT hOld = (HFONT)SelectObject(hdc, hFont);
        int nw = 0, nh = 0;
        // 多行 Caption（如 frmMain.Label1 的工作室联系信息，7 行以 CRLF 分隔）：
        // GetTextExtentPoint32W 把整串当单行量，只得到一行的高度/极宽的宽度，
        // 随后的 SetWindowPos 把 Label 压成一行高、其余行全被裁掉。VB6 Label
        // AutoSize=True 会按最长行定宽、按实际行数定高 —— DrawTextW(DT_CALCRECT)
        // 正是这个语义（CRLF 换行、不强制折行）。
        RECT rc = {0, 0, 0, 0};
        int wordWrap = GetPropW((HWND)hwnd, L"VB6_WordWrap") != NULL;
        int keepWidth = 0;
        if (text[0]) {
            if (wordWrap) {
                /* LimitInputEditUC Label9/2/6: VB6 AutoSize=True + WordWrap=True 保持
                 * 设计宽度不变, 只按该宽度折行后的高度调整 Height (单行 DT_CALCRECT
                 * 会把长文本拉成一条超宽单行, 覆盖设计宽度并冲出父窗口)。 */
                RECT wr;
                GetClientRect((HWND)hwnd, &wr);
                keepWidth = wr.right - wr.left;
                if (keepWidth > 0) rc.right = keepWidth;
            }
            DrawTextW(hdc, text, -1, &rc,
                      DT_CALCRECT | DT_LEFT | DT_NOPREFIX | (wordWrap ? DT_WORDBREAK : 0));
            nw = rc.right - rc.left;
            nh = rc.bottom - rc.top;
            if (wordWrap && keepWidth > 0) nw = keepWidth;
        }
        if (nw <= 0 || nh <= 0) {
            SIZE sz;
            GetTextExtentPoint32W(hdc, text, (int)wcslen(text), &sz);
            nw = sz.cx;
            nh = sz.cy;
        }
        SelectObject(hdc, hOld);
        ReleaseDC((HWND)hwnd, hdc);
        /* 设计期 AutoSize 落盘时 Caption 还是空串: 此时量到 0x0, 不能把控件压成
         * 4x2 的细条, 否则运行期 Form_Load 里再赋 Caption 时高度只剩 2px 被裁没
         * (frmMain.lblInfoShowBar 的底部 “中国开源博客室荣誉出品” 就整个不可见)。 */
        if (nw > 0 && nh > 0)
            SetWindowPos((HWND)hwnd, NULL, 0, 0,
                         wordWrap && keepWidth > 0 ? keepWidth : nw + 4,
                         nh + 2, SWP_NOMOVE | SWP_NOZORDER);
    } else {
        RemovePropW((HWND)hwnd, L"VB6_AutoSize");
    }
}

int32_t vb6_GetLabelWordWrap(void* hwnd) {
    if (!hwnd) return 0;
    return GetPropW((HWND)hwnd, L"VB6_WordWrap") ? -1 : 0;
}

void vb6_SetLabelWordWrap(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val) SetPropW((HWND)hwnd, L"VB6_WordWrap", (HANDLE)1);
    else RemovePropW((HWND)hwnd, L"VB6_WordWrap");
}

int32_t vb6_GetLabelBackStyle(void* hwnd) {
    if (!hwnd) return 1;
    return GetPropW((HWND)hwnd, L"VB6_BackStyle0") ? 0 : 1;
}

void vb6_SetLabelBackStyle(void* hwnd, int32_t val) {
    if (!hwnd) return;
    if (val == 0) {
        SetPropW((HWND)hwnd, L"VB6_BackStyle0", (HANDLE)1);
        /* b979 (AnimatedChart lblInfo): 放在 VB6_UserControlHost 里的透明 Label 不能加
         * WS_EX_TRANSPARENT —— 宿主是 WS_CLIPCHILDREN 的窗口化 UC，扩展透明会让 STATIC
         * 在宿主反复 BitBlt 期间始终不落屏（实测加/去该位：去位+重绘即显示白色数值）。
         * 透明效果改由 WM_CTLCOLORSTATIC 的 HOLLOW_BRUSH + TRANSPARENT BK 模式达成；
         * 普通窗体上的 Label 维持原样。 */
        wchar_t parCls[64] = {0};
        HWND par = GetParent((HWND)hwnd);
        if (par) GetClassNameW(par, parCls, 64);
        if (_wcsicmp(parCls, L"VB6_UserControlHost") != 0) {
            LONG exStyle = GetWindowLongW((HWND)hwnd, GWL_EXSTYLE);
            exStyle |= WS_EX_TRANSPARENT;
            SetWindowLongW((HWND)hwnd, GWL_EXSTYLE, exStyle);
        }
        InvalidateRect((HWND)hwnd, NULL, TRUE);
    } else {
        RemovePropW((HWND)hwnd, L"VB6_BackStyle0");
        LONG exStyle = GetWindowLongW((HWND)hwnd, GWL_EXSTYLE);
        exStyle &= ~WS_EX_TRANSPARENT;
        SetWindowLongW((HWND)hwnd, GWL_EXSTYLE, exStyle);
        InvalidateRect((HWND)hwnd, NULL, TRUE);
    }
}
