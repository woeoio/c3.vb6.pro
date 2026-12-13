// uc_combo_mirror388.c - 账 #305 第388刀: VB.ComboBox 自绘下拉镜像
//                        第389刀: 弹窗收起 (点别处/切走/最小化/ESC)
//
// VB6 CheckBoxCombo 类 UC 的设计: native ComboBox 只做"文本显示区", 同 UC 里另一枚
// 设计期 ListBox (Style=1 Checkbox) 才是真正的下拉列表; UC 靠 ssc_Subclass(lhWndCombo)
// 拦 native combo 的 WM_CTLCOLORLISTBOX → 藏 native ComboLBox → ShowDropDown 弹自家
// listbox。C3 里 ssc 反射类 vtable 那条不通 (第386刀让 zAddressOf 优雅返 0,
// ssc_Subclass 什么也不做) → 用户点下拉看到 native combo 的自有空列表 (CB_GETCOUNT=0,
// items 全躺在隐藏的 lstListCheckBox 里, LB_GETCOUNT=10/20)。
//
// 第388刀绕开 VB6 ssc 框架: RTL 给 Controls.Add("VB.ComboBox",...) 建出来的原生 combo
// 装一条 comctl32 SetWindowSubclass, 拦到 WM_CTLCOLORLISTBOX 就手动做等价动作:
//   1) 藏 native combo 的 ComboLBox (MoveWindow 到 0×1 + ShowWindow SW_HIDE) —— 这是
//      native combo 内部持有的**非 VB6 控件**窗口, 不受 R17 "uc_controls.c 里
//      vb6_ControlMove 是唯一摆位收口" 的约束;
//   2) 在同 UC parent 下 GetWindow(GW_CHILD)+GW_HWNDNEXT 找一枚 LB_GETCOUNT>0 的
//      LISTBOX sibling (兼容标准 LISTBOX 与 C3 单字符 "L");
//   3) SetParent(mirror, GetDesktopWindow()) 让它成 top-level;
//   4) 加 WS_EX_TOOLWINDOW|WS_EX_CLIENTEDGE → SetWindowPos(HWND_TOPMOST, combo 下方
//      按 items 高, SWP_SHOWWINDOW);
//   5) mirror HWND 记忆在 combo 的 SetProp/GetProp ("VB6_Mirror388") 上, 首次扫描
//      一次固定, 之后重开下拉只 SetWindowPos+ShowWindow。
//
// 第389刀 (用户读数: "点开后鼠标点击其他地方他的下拉列表不收回去; 甚至最小化了它还
// 显示在桌面上"): 388 的收起只挂在 mirror 的 WM_KILLFOCUS 上, 实测那条**永远不会来**:
//   - mirror 是 WS_CHILD 且父窗口 = 桌面 ⇒ SetFocus(mirror) 失败 (GetGUIThreadInfo 里
//     focus 一直停在原来的 Edit 上), 没拿到焦点就没有 WM_KILLFOCUS;
//   - 真正持有 capture 的是 native ComboLBox (Win32 combo 弹列表时 SetCapture 给自己,
//     它也被 reparent 到桌面: parent=GetDesktopWindow(), 我们只是把它 0×1 + SW_HIDE)
//     ⇒ 用户点别处时鼠标消息全进了那枚隐藏的 ComboLBox, mirror 什么也收不到。
// 所以收起判据改成两条真实通道, 都挂在本刀自己的状态上:
//   A) ComboLBox 的 subclass (它才是 capture 主人):
//      WM_LBUTTONDOWN/NCRBUTTONDOWN… → 光标不在 mirror 矩形内 ⇒ 收起 (点里面则吞掉,
//      条目交互是第390刀 owner-draw 的活); WM_CAPTURECHANGED ⇒ 收起 (点了别的程序 /
//      别的窗口抢走 capture); 这同时修好"最小化后还挂在桌面上"——任务栏那一击必然让
//      capture 易主或让顶层窗体收到 WM_ACTIVATEAPP(0)。
//   B) 顶层窗体 (GetAncestor(combo, GA_ROOT)) 的 subclass:
//      WM_ACTIVATE(WA_INACTIVE) / WM_ACTIVATEAPP(0) / WM_SIZE(SIZE_MINIMIZED) /
//      WM_SHOWWINDOW(0) ⇒ 收起。最小化即使没走 capture 那条路也一定命中这里。
// 收起 = ①给 native combo 发 CB_SHOWDROPDOWN(FALSE) 复位它自己的"已展开"状态 (否则
// 下次点箭头是"关"而不是"开", 要连点两下才出得来) ②mirror SW_HIDE ③摘掉窗体 subclass。
//
// owner-draw 勾选框留给第390刀 (Style=1 → LBS_OWNERDRAWFIXED + WM_MEASUREITEM/
// WM_DRAWITEM + 点行 toggle + 鼠标消息转发给 mirror)。
//
// 独立文件的另一个原因: 与 check_com_latebind_guard R17 (uc_controls.c 的摆位收口
// 约束) 天然分离, 不动那条锁的语义。

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <stdio.h>
#include <string.h>
#include <wchar.h>
#endif

#ifdef __cplusplus
extern "C" {
#endif

/* comctl32 SetWindowSubclass/DefSubclassProc/RemoveWindowSubclass 动态解析 (口径抄第142刀
 * vb6_ForwardChildCommands, 避免硬链 comctl32 新符号, ordinal 410/412/413 优先)。 */
typedef LRESULT (CALLBACK *vb6_SubclassProc_388)(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
typedef BOOL    (WINAPI   *vb6_SetWindowSubclass_388)(HWND, vb6_SubclassProc_388, UINT_PTR, DWORD_PTR);
typedef LRESULT (WINAPI   *vb6_DefSubclassProc_388)(HWND, UINT, WPARAM, LPARAM);
typedef BOOL    (WINAPI   *vb6_RemoveWindowSubclass_388)(HWND, vb6_SubclassProc_388, UINT_PTR);

static vb6_SetWindowSubclass_388    g_setWindowSubclass388    = NULL;
static vb6_DefSubclassProc_388      g_defSubclassProc388      = NULL;
static vb6_RemoveWindowSubclass_388 g_removeWindowSubclass388 = NULL;
static int g_subclass388Tried = 0;

static void vb6_uc_loadSubclass388(void) {
    if (g_subclass388Tried) return;
    g_subclass388Tried = 1;
    HMODULE h = GetModuleHandleW(L"comctl32.dll");
    if (!h) h = LoadLibraryW(L"comctl32.dll");
    if (!h) return;
    g_setWindowSubclass388 = (vb6_SetWindowSubclass_388)GetProcAddress(h, (LPCSTR)410);
    if (!g_setWindowSubclass388)
        g_setWindowSubclass388 = (vb6_SetWindowSubclass_388)GetProcAddress(h, "SetWindowSubclass");
    g_defSubclassProc388 = (vb6_DefSubclassProc_388)GetProcAddress(h, (LPCSTR)413);
    if (!g_defSubclassProc388)
        g_defSubclassProc388 = (vb6_DefSubclassProc_388)GetProcAddress(h, "DefSubclassProc");
    g_removeWindowSubclass388 = (vb6_RemoveWindowSubclass_388)GetProcAddress(h, (LPCSTR)412);
    if (!g_removeWindowSubclass388)
        g_removeWindowSubclass388 = (vb6_RemoveWindowSubclass_388)GetProcAddress(h, "RemoveWindowSubclass");
}

/* ---------------- 第389刀: 弹窗状态 ---------------- */

#define VB6_POPUP_ID_MIRROR389 ((UINT_PTR)0x56423848)   /* 'VBH' (388 起就在用) */
#define VB6_POPUP_ID_LBOX389   ((UINT_PTR)0x5642384A)   /* 'VBJ' ComboLBox */
#define VB6_POPUP_ID_OWNER389  ((UINT_PTR)0x56423849)   /* 'VBI' 顶层窗体 */

typedef struct {
    HWND mirror;      /* 正弹出的 sibling listbox */
    HWND combo;       /* 它的 native combo (收起时要 CB_SHOWDROPDOWN(FALSE) 复位) */
    HWND nativeList;  /* native ComboLBox (capture 主人) */
    HWND owner;       /* 装了 subclass 的顶层窗体 */
} vb6_ComboPopup389;

static vb6_ComboPopup389 g_popup389;

/* 第390刀: 弹窗宿主窗口 (自己注册的类)。mirror 是它的子窗口 —— owner-draw 的
 * WM_MEASUREITEM / WM_DRAWITEM 只发给**直接父窗口**, 挂在桌面上的话没人画。 */
static HWND g_popupHost390 = NULL;
static int  g_restoring390 = 0;

#define VB6_ITEM_HEIGHT_390 16

static void vb6_uc_popupHide389(void);
static LRESULT CALLBACK vb6_uc_mirrorHide388(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
static LRESULT CALLBACK vb6_uc_owner389(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
static LRESULT CALLBACK vb6_uc_comboLBox389(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
static LRESULT CALLBACK vb6_uc_popupHostProc390(HWND, UINT, WPARAM, LPARAM);

/* 一条行 = 勾选框 + 文本。勾选态就存在 LISTBOX 自己的 per-item selection 里
 * (`Selected(i)` ↔ LB_GETSEL/LB_SETSEL, 见 uc_host.c 的 LBS_MULTIPLESEL), 这里只负责画。
 * 高亮行 = LB_GETCARETINDEX (当前行), 与 VB6 的 checkbox ListBox 一致: 勾了的那几行
 * 带勾选框, 只有"当前行"是蓝底。 */
static void vb6_uc_drawItem390(DRAWITEMSTRUCT* dis) {
    wchar_t text[512];
    RECT rc = dis->rcItem;
    RECT cb, tr;
    int idx = (int)dis->itemID;
    int checked, caret, hot;
    HBRUSH bg;
    int h;

    if (idx < 0) return;
    text[0] = 0;
    SendMessageW(dis->hwndItem, LB_GETTEXT, (WPARAM)idx, (LPARAM)text);
    checked = (int)SendMessageW(dis->hwndItem, LB_GETSEL, (WPARAM)idx, 0) > 0;
    caret = (int)SendMessageW(dis->hwndItem, LB_GETCARETINDEX, 0, 0);
    hot = (caret == idx);

    bg = CreateSolidBrush(GetSysColor(hot ? COLOR_HIGHLIGHT : COLOR_WINDOW));
    FillRect(dis->hDC, &rc, bg);
    DeleteObject(bg);

    h = rc.bottom - rc.top;
    cb.left = rc.left + 2;
    cb.top = rc.top + (h - 13) / 2;
    cb.right = cb.left + 13;
    cb.bottom = cb.top + 13;
    DrawFrameControl(dis->hDC, &cb, DFC_BUTTON,
                     DFCS_BUTTONCHECK | (checked ? DFCS_CHECKED : 0));

    SetBkMode(dis->hDC, TRANSPARENT);
    SetTextColor(dis->hDC, GetSysColor(hot ? COLOR_HIGHLIGHTTEXT : COLOR_WINDOWTEXT));
    tr.left = cb.right + 3;
    tr.top = rc.top;
    tr.right = rc.right - 2;
    tr.bottom = rc.bottom;
    DrawTextW(dis->hDC, text, -1, &tr,
              DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX | DT_END_ELLIPSIS);
}

static LRESULT CALLBACK vb6_uc_popupHostProc390(HWND h, UINT m, WPARAM w, LPARAM l) {
    switch (m) {
    case WM_MEASUREITEM: {
        MEASUREITEMSTRUCT* mis = (MEASUREITEMSTRUCT*)l;
        mis->itemHeight = VB6_ITEM_HEIGHT_390;
        return TRUE;
    }
    case WM_DRAWITEM: {
        DRAWITEMSTRUCT* dis = (DRAWITEMSTRUCT*)l;
        vb6_uc_drawItem390(dis);
        return TRUE;
    }
    case WM_COMMAND:
        /* LBN_SELCHANGE = 某一行被 toggle; 整块重画最省事 (行数不多)。 */
        if (HIWORD(w) == LBN_SELCHANGE || HIWORD(w) == LBN_DBLCLK) {
            InvalidateRect(h, NULL, FALSE);
        }
        return 0;
    case WM_MOUSEACTIVATE:
        /* 点弹窗**不许**把主窗体顶掉 (顶掉就会走 WM_ACTIVATE(WA_INACTIVE) 收起)。 */
        return MA_NOACTIVATE;
    case WM_ERASEBKGND:
        return 1;   /* listbox 铺满客户区, 自己擦 */
    case WM_NCDESTROY:
        if (g_popupHost390 == h) g_popupHost390 = NULL;
        break;
    default:
        break;
    }
    return DefWindowProcW(h, m, w, l);
}

/* 取/建弹窗宿主。owner = 顶层窗体 (owned popup: 主窗体最小化时系统会一并收走)。 */
static HWND vb6_uc_popupHost390(HWND owner) {
    static int regTried = 0;
    if (!regTried) {
        WNDCLASSEXW wc;
        regTried = 1;
        memset(&wc, 0, sizeof(wc));
        wc.cbSize = sizeof(wc);
        wc.lpfnWndProc = vb6_uc_popupHostProc390;
        wc.hInstance = GetModuleHandleW(NULL);
        wc.hCursor = LoadCursorW(NULL, IDC_ARROW);
        wc.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
        wc.lpszClassName = L"VB6_ComboPopup390";
        RegisterClassExW(&wc);
    }
    if (g_popupHost390 && IsWindow(g_popupHost390)) {
        SetWindowLongPtrW(g_popupHost390, GWLP_HWNDPARENT, (LONG_PTR)owner);
        return g_popupHost390;
    }
    g_popupHost390 = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_NOACTIVATE,
                                     L"VB6_ComboPopup390", L"", WS_POPUP,
                                     0, 0, 10, 10, owner, NULL,
                                     GetModuleHandleW(NULL), NULL);
    return g_popupHost390;
}

/* 把 capture 主人 (ComboLBox) 收到的鼠标消息按屏幕坐标转给 mirror。
 * lParam 是 ComboLBox 的客户坐标 (它被摆到 0×1, 但坐标仍按客户原点算) ⇒
 * ClientToScreen 再 ScreenToClient(mirror)。坐标换算是确定的, 不依赖 GetCursorPos,
 * 所以夹具可以直接 SendMessage 驱动。 */
static void vb6_uc_relayMouse390(HWND from, HWND to, UINT m, WPARAM w, LPARAM l) {
    POINT pt;
    pt.x = (int)(short)LOWORD(l);
    pt.y = (int)(short)HIWORD(l);
    ClientToScreen(from, &pt);
    ScreenToClient(to, &pt);
    SendMessageW(to, m, w, MAKELPARAM((short)pt.x, (short)pt.y));
}

/* 清状态 + 收起。closeCombo: 是否给 native combo 发 CB_SHOWDROPDOWN(FALSE)。
 * 开新下拉时用 0 (combo 正处在"已展开", 发 FALSE 会把刚开的那次关掉);
 * 用户点走 / 切窗口 / 最小化时用 1 (把 combo 的内部状态复位, 否则下次点箭头是"关")。 */
static void vb6_uc_popupClear389(int closeCombo) {
    HWND m  = g_popup389.mirror;
    HWND c  = g_popup389.combo;
    HWND ow = g_popup389.owner;
    if (!m && !c && !ow) return;
    memset(&g_popup389, 0, sizeof(g_popup389));   /* 先清: 下面 SendMessage 会重入 */
    if (closeCombo && c && IsWindow(c)) {
        SendMessageW(c, CB_SHOWDROPDOWN, (WPARAM)FALSE, 0);
    }
    if (m && IsWindow(m)) {
        if (GetCapture() == m) ReleaseCapture();
        ShowWindow(m, SW_HIDE);
    }
    if (g_popupHost390 && IsWindow(g_popupHost390)) {
        ShowWindow(g_popupHost390, SW_HIDE);
    }
    if (ow && IsWindow(ow) && g_removeWindowSubclass388) {
        g_removeWindowSubclass388(ow, vb6_uc_owner389, VB6_POPUP_ID_OWNER389);
    }
}

static void vb6_uc_popupHide389(void) { vb6_uc_popupClear389(1); }

/* 第390刀: owner-draw 的通知**仍发给 UC 宿主** —— 实测 mirror 的 parent 已经是我们自己的
 * 弹窗宿主 (SetParent 后 GetParent 就是它), 但 WM_DRAWITEM 的 hwndItem 是本 mirror 的那条
 * 消息落在 UC 宿主窗口过程里 (Win32 对 LBS_OWNERDRAWFIXED 的通知目标在建窗时就定了)。
 * 所以由 UC 宿主先问一句: 这条 DRAWITEM 是不是下拉弹窗那枚列表的? 是就转给弹窗宿主画。 */
int vb6_UC_ComboPopupOwnerDraw390(void* ucHost, unsigned msg, void* lparam) {
    DRAWITEMSTRUCT* dis = (DRAWITEMSTRUCT*)lparam;
    (void)ucHost;
    if (msg != WM_DRAWITEM || !dis || !g_popupHost390) return 0;
    if (dis->hwndItem != g_popup389.mirror) return 0;
    SendMessageW(g_popupHost390, WM_DRAWITEM, (WPARAM)dis->CtlID, (LPARAM)dis);
    return 1;
}

/* 弹出: 定位 + 显示 + 装两条收起通道。mirror 挂到自己的弹窗宿主下面 (第390刀)。 */
static void vb6_uc_popupShow389(HWND mirror, HWND combo, HWND nativeList) {
    RECT r;
    int wpx, hpx, items, vis;
    HWND top, host;

    /* WM_CTLCOLORLISTBOX 在列表重绘时会再来一次; 同一枚 mirror 已经在弹就直接返回,
     * 免得 Clear+Show 抖一下。 */
    if (g_popup389.mirror == mirror && IsWindowVisible(mirror)) return;

    vb6_uc_popupClear389(0);      /* 收上一枚, 但不动当前 combo 的展开状态 */

    GetWindowRect(combo, &r);
    wpx = r.right - r.left;
    items = (int)(INT_PTR)SendMessageW(mirror, LB_GETCOUNT, 0, 0);
    vis = items > 8 ? 8 : items;
    if (vis < 1) vis = 1;
    hpx = vis * VB6_ITEM_HEIGHT_390 + 4;

    top = GetAncestor(combo, GA_ROOT);
    host = vb6_uc_popupHost390(top && top != GetDesktopWindow() ? top : NULL);
    if (!host) return;

    /* owner-draw 的条目高度: WM_MEASUREITEM 早在建窗时发给了 UC 宿主 (那时没人管),
     * 这里补一刀 LB_SETITEMHEIGHT (固定高度 owner-draw 列表: index 0 = 全部)。 */
    SendMessageW(mirror, LB_SETITEMHEIGHT, 0, (LPARAM)VB6_ITEM_HEIGHT_390);

    if (GetParent(mirror) != host) {
        SetParent(mirror, host);
    }
    MoveWindow(mirror, 0, 0, wpx, hpx, TRUE);
    ShowWindow(mirror, SW_SHOW);
    SetWindowPos(host, HWND_TOPMOST, r.left, r.bottom, wpx, hpx,
                 SWP_SHOWWINDOW | SWP_NOACTIVATE);
    /* 换过父窗口之后必须强制重画一次: 第一次 WM_DRAWITEM 可能还在旧父 (UC 宿主) 名下
     * 被丢掉, 结果整块空白只剩焦点框。 */
    InvalidateRect(mirror, NULL, TRUE);
    UpdateWindow(mirror);

    g_popup389.mirror = mirror;
    g_popup389.combo = combo;
    g_popup389.nativeList = nativeList;

    /* 通道 A: native ComboLBox 才是 capture 主人 —— 用户点别处时消息全到它那里。 */
    if (nativeList && IsWindow(nativeList) && g_setWindowSubclass388 &&
        !GetPropW(nativeList, L"VB6_LBox389")) {
        if (g_setWindowSubclass388(nativeList, vb6_uc_comboLBox389, VB6_POPUP_ID_LBOX389, 0)) {
            SetPropW(nativeList, L"VB6_LBox389", (HANDLE)1);
        }
    }
    /* 通道 B: 顶层窗体 (最小化 / 切走 / 隐藏)。 */
    top = GetAncestor(combo, GA_ROOT);
    if (top && top != GetDesktopWindow() && g_setWindowSubclass388) {
        if (g_setWindowSubclass388(top, vb6_uc_owner389, VB6_POPUP_ID_OWNER389, 0)) {
            g_popup389.owner = top;
        }
    }
}

/* mirror 自己的 subclass: ESC 收起; 点完一行后把 capture 还给 ComboLBox。
 * 389 之后 mirror 拿不到焦点 (child-of-desktop), 焦点那两条只作兜底。 */
static LRESULT CALLBACK vb6_uc_mirrorHide388(HWND h, UINT m, WPARAM w, LPARAM l,
                                             UINT_PTR id, DWORD_PTR ref) {
    (void)id; (void)ref;
    switch (m) {
    case WM_CAPTURECHANGED:
        /* 第390刀: listbox 被点一下会自己抓 capture 做拖动选择, 松手后它把 capture 放掉 ——
         * 这时必须还给 ComboLBox, 否则"点别处"再也没人接 (收起的通道 A 就断了)。 */
        if (g_popup389.mirror == h && !g_restoring390 &&
            g_popup389.nativeList && IsWindow(g_popup389.nativeList) &&
            GetCapture() == NULL) {
            g_restoring390 = 1;
            SetCapture(g_popup389.nativeList);
            g_restoring390 = 0;
        }
        break;
    case WM_KEYDOWN:
        if (w == VK_ESCAPE && g_popup389.mirror == h) { vb6_uc_popupHide389(); return 0; }
        break;
    case WM_NCDESTROY:
        if (g_popup389.mirror == h) g_popup389.mirror = NULL;
        break;
    default:
        break;
    }
    if (g_defSubclassProc388) return g_defSubclassProc388(h, m, w, l);
    return DefWindowProcW(h, m, w, l);
}

/* 通道 A: native ComboLBox。弹窗开着时它是 capture 主人 ⇒ 所有鼠标消息先到这里。
 * 点 mirror 外面 = 收起 (并吞掉这一击, 与真 combo 一致); 点里面 = 原样转给 mirror
 * (第390刀: 勾选框的 toggle 由 listbox 自己的多选语义做, 状态就落在 Selected(i) 上);
 * capture 易主 (点了别的窗口/程序) = 收起。 */
static LRESULT CALLBACK vb6_uc_comboLBox389(HWND h, UINT m, WPARAM w, LPARAM l,
                                            UINT_PTR id, DWORD_PTR ref) {
    (void)id; (void)ref;
    switch (m) {
    case WM_MOUSEACTIVATE:
        /* capture 主人 (隐藏的 ComboLBox) 挨这一下时**不许**激活 —— 一激活主窗体就收到
         * WM_ACTIVATE(WA_INACTIVE), 收起通道会把它当成"点别处"直接收掉弹窗。 */
        if (g_popup389.mirror) return MA_NOACTIVATE;
        break;
    case WM_LBUTTONDOWN:
    case WM_RBUTTONDOWN:
    case WM_MBUTTONDOWN: {
        if (g_popup389.mirror) {
            POINT pt;
            RECT rc;
            pt.x = (int)(short)LOWORD(l);
            pt.y = (int)(short)HIWORD(l);
            ClientToScreen(h, &pt);
            GetWindowRect(g_popup389.mirror, &rc);
            if (!PtInRect(&rc, pt)) {
                vb6_uc_popupHide389();
                return 0;
            }
            vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l);
            return 0;
        }
        break;
    }
    case WM_MOUSEMOVE:
        if (g_popup389.mirror) {
            if (w & MK_LBUTTON) vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l);
            return 0;
        }
        break;
    case WM_LBUTTONUP:
    case WM_RBUTTONUP:
    case WM_MBUTTONUP:
        if (g_popup389.mirror) {
            vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l);
            return 0;
        }
        break;
    case WM_MOUSEWHEEL:
        if (g_popup389.mirror) {
            /* wheel 的 lParam 本来就是屏幕坐标, 直接转。 */
            SendMessageW(g_popup389.mirror, m, w, l);
            return 0;
        }
        break;
    case WM_NCLBUTTONDOWN: {
        if (g_popup389.mirror) {
            /* NC 消息的 lParam 是屏幕坐标; 落在 mirror 的滚动条上就按 HTVSCROLL 转过去,
             * 落在弹窗外面就收起。 */
            POINT pt;
            RECT rc;
            pt.x = (int)(short)LOWORD(l);
            pt.y = (int)(short)HIWORD(l);
            GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) {
                SendMessageW(g_popup389.mirror, WM_NCLBUTTONDOWN, HTVSCROLL, l);
            } else {
                vb6_uc_popupHide389();
            }
            return 0;
        }
        break;
    }
    case WM_CAPTURECHANGED:
        if (g_popup389.mirror) {
            /* lParam = 抢走 capture 的那枚窗口。listbox 自己抓走的 (拖动选择) 不算"点了别处";
             * ⚠ 别只看 GetCapture(): 这条消息可能在新 capture 落定**之前**就送到, 那时
             * GetCapture() 还是 NULL —— 照它判会把"点行"当成"点别处"直接收起。 */
            HWND gain = (HWND)l;
            HWND cap = GetCapture();
            if ((gain && (gain == g_popup389.mirror || IsChild(g_popup389.mirror, gain))) ||
                (cap && (cap == g_popup389.mirror || IsChild(g_popup389.mirror, cap)))) {
                break;
            }
            /* gain==NULL && cap==NULL = capture 只是被**放掉**了 (点完一行松手), 不是被别人
             * 抢走。这时把 capture 收回来, 别收起 —— 否则点一行就把弹窗关掉。 */
            if (!gain && !cap) {
                if (!g_restoring390) {
                    g_restoring390 = 1;
                    SetCapture(h);
                    g_restoring390 = 0;
                }
                break;
            }
            vb6_uc_popupHide389();
        }
        break;
    case WM_NCDESTROY:
        if (g_popup389.nativeList == h) g_popup389.nativeList = NULL;
        break;
    default:
        break;
    }
    if (g_defSubclassProc388) return g_defSubclassProc388(h, m, w, l);
    return DefWindowProcW(h, m, w, l);
}

/* 通道 B: 顶层窗体。最小化 / 切走 / 隐藏 ⇒ 收起。
 * 注意: 弹窗是 child-of-desktop, 点它不会让窗体失活, 所以这里不会误收。 */
static LRESULT CALLBACK vb6_uc_owner389(HWND h, UINT m, WPARAM w, LPARAM l,
                                        UINT_PTR id, DWORD_PTR ref) {
    (void)id; (void)ref;
    switch (m) {
    /* ⚠ 第390刀实测: **不能用 WM_ACTIVATE(WA_INACTIVE) 当收起判据** —— 弹窗宿主
     * (WS_EX_NOACTIVATE 也一样) 会在用户点条目时成为本线程的 active window, 主窗体
     * 于是收到 WA_INACTIVE, 而系统前台窗口仍是主窗体 (GetForegroundWindow 返回它)。
     * 照它收起 = "点一行就把弹窗关掉"。真正该管的是"离开本应用"(WM_ACTIVATEAPP(0))
     * 与"点了别的窗口"(capture 易主) —— 那两条都在。 */
    case WM_ACTIVATEAPP:
        if (!w && g_popup389.owner == h) { vb6_uc_popupHide389(); }
        break;
    case WM_SIZE:
        if (w == SIZE_MINIMIZED && g_popup389.owner == h) { vb6_uc_popupHide389(); }
        break;
    case WM_SHOWWINDOW:
        if (!w && g_popup389.owner == h) { vb6_uc_popupHide389(); }
        break;
    case WM_NCDESTROY:
        if (g_popup389.owner == h) g_popup389.owner = NULL;
        break;
    default:
        break;
    }
    if (g_defSubclassProc388) return g_defSubclassProc388(h, m, w, l);
    return DefWindowProcW(h, m, w, l);
}

/* combo 自己收到的 WM_CTLCOLORLISTBOX: lParam 是 native ComboLBox。藏起来,
 * 找同 UC 里另一枚有 items 的 LISTBOX 顶上去弹在 combo 下方。 */
static LRESULT CALLBACK vb6_uc_comboMirror388(HWND h, UINT m, WPARAM w, LPARAM l,
                                              UINT_PTR id, DWORD_PTR ref) {
    (void)id;
    if (m == WM_CTLCOLORLISTBOX) {
        HWND nativeList = (HWND)l;
        if (nativeList && IsWindow(nativeList)) {
            /* native ComboLBox 是 Win32 combo 内部持有的窗口, 不是 VB6 控件, 直接
             * MoveWindow+ShowWindow 收口不涉及 vb6_ControlMove 语义。 */
            MoveWindow(nativeList, 0, 0, 0, 1, TRUE);
            ShowWindow(nativeList, SW_HIDE);
        }
        /* mirror 记忆: 首次找 UC sibling 后 SetProp 到 combo, 之后直接 GetProp。
         * VB6 设计期 sibling 就是设计意图, 一次扫描固定。 */
        HWND mirror = (HWND)GetPropW(h, L"VB6_Mirror388");
        if (!mirror || !IsWindow(mirror)) {
            mirror = NULL;
            HWND ucHost = (HWND)ref;
            if (!ucHost) ucHost = GetParent(h);
            for (HWND c = GetWindow(ucHost, GW_CHILD); c; c = GetWindow(c, GW_HWNDNEXT)) {
                wchar_t cls[32] = {0};
                GetClassNameW(c, cls, 32);
                if (_wcsicmp(cls, L"LISTBOX") == 0 || _wcsicmp(cls, L"L") == 0) {
                    if (SendMessageW(c, LB_GETCOUNT, 0, 0) > 0) { mirror = c; break; }
                }
            }
            if (mirror) {
                SetPropW(h, L"VB6_Mirror388", (HANDLE)mirror);
                vb6_uc_loadSubclass388();
                if (g_setWindowSubclass388) {
                    g_setWindowSubclass388(mirror, vb6_uc_mirrorHide388, VB6_POPUP_ID_MIRROR389, 0);
                }
            }
        }
        if (mirror) {
            vb6_uc_popupShow389(mirror, h, nativeList);
        }
    }
    if (g_defSubclassProc388) return g_defSubclassProc388(h, m, w, l);
    return DefWindowProcW(h, m, w, l);
}

/* 公开入口: uc_controls.c::vb6_UC_ControlsAdd 在 VB.ComboBox 分支建原生 combo 后
 * 调用一次, 把 subclass 装到 combo 上。dwRefClass 携带 UC host HWND, 供回调扫 sibling
 * 使用; 若 NULL, 回调回落 GetParent(combo) 兜底。 */
void vb6_UC_AttachComboMirror388(void* comboHwnd, void* ucHost) {
    if (!comboHwnd) return;
    vb6_uc_loadSubclass388();
    if (!g_setWindowSubclass388) return;   /* comctl32 载入失败: 什么都不做, combo 保持原生行为 */
    g_setWindowSubclass388((HWND)comboHwnd, vb6_uc_comboMirror388,
                           0x56423838 /* 'VB88' */, (DWORD_PTR)ucHost);
}

#ifdef __cplusplus
}
#endif
