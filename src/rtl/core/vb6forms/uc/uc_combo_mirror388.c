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
#include <stdlib.h>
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
static DWORD g_armUntil391 = 0;   /* 第391刀: SetCapture 后这段时间内吃掉宿主收到的"补发/自身"down, 不误收 */
static HHOOK g_mouseHook391 = NULL;   /* 第391刀: 弹窗开着时装线程 WH_MOUSE 钩做"点别处收起" (比 host capture 稳) */

#define VB6_ITEM_HEIGHT_390 16

static void vb6_uc_popupHide389(void);
static void vb6_uc_popupClear389(int closeCombo);
static void vb6_uc_installMouseHook391(void);
static void vb6_uc_uninstallMouseHook391(void);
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
    case WM_LBUTTONDOWN:
    case WM_NCLBUTTONDOWN: {
        /* 第391刀: 弹窗开着时宿主持 capture。只有"新的一次按下"落在宿主外才收起;
         * **抬起永不收起** —— 开下拉那一击的 mouse-up 仍落在箭头(宿主上方,宿主外),
         * 若按 up 判会把刚开的弹窗立刻关掉。 */
        HWND mirror = g_popup389.mirror;
        if (!mirror || !IsWindow(mirror)) break;
        RECT hr; GetClientRect(h, &hr);
        int cx = (int)(short)LOWORD(l), cy = (int)(short)HIWORD(l);
        int inside = (m != WM_NCLBUTTONDOWN) && cx >= 0 && cy >= 0 && cx < hr.right && cy < hr.bottom;
        if (inside) {
            SendMessageW(mirror, m, w, MAKELPARAM((short)cx, (short)cy));
        } else if (GetTickCount() < g_armUntil391) {
            /* 刚 SetCapture 的一小段窗口内, 系统可能给宿主补发 down (按钮还按着时),
             * 或这一击本身就是"开下拉"那一击的余波 —— 一律吃掉, 不收。 */
            
            return 0;
        } else {
            
            if (GetCapture() == h) ReleaseCapture();
            vb6_uc_popupClear389(0);
        }
        return 0;
    }
    case WM_LBUTTONUP: {
        HWND mirror = g_popup389.mirror;
        if (mirror && IsWindow(mirror)) {
            RECT hr; GetClientRect(h, &hr);
            int cx = (int)(short)LOWORD(l), cy = (int)(short)HIWORD(l);
            if (cx >= 0 && cy >= 0 && cx < hr.right && cy < hr.bottom)
                SendMessageW(mirror, m, w, MAKELPARAM((short)cx, (short)cy));
        }
        return 0;   /* 关键: up 不收起 (见上) */
    }
    case WM_MOUSEMOVE: {
        HWND mirror = g_popup389.mirror;
        if (mirror && IsWindow(mirror) && (w & MK_LBUTTON)) {
            RECT hr; GetClientRect(h, &hr);
            int cx = (int)(short)LOWORD(l), cy = (int)(short)HIWORD(l);
            if (cx >= 0 && cy >= 0 && cx < hr.right && cy < hr.bottom)
                SendMessageW(mirror, m, w, MAKELPARAM((short)cx, (short)cy));
        }
        return 0;
    }
    case WM_CAPTURECHANGED:
        /* 我们自己 ReleaseCapture (收起时) 会送到这里, 忽略; 被别人抢走 = 该关。 */
        break;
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

/* 收起: 只藏我们的 mirror/host + 摘 owner subclass。**不**再 CB_SHOWDROPDOWN 复位 combo ——
 * 账 #305 第391刀: native list 保持"已显示但 0×1", combo 的 dropped/capture 生命周期完全交给
 * Win32 自己: 点别处 / 再点箭头 → combo 自然 undrop 并给 parent 发 CBN_CLOSEUP → 由
 * vb6_UC_ComboPopupCloseUp391 收 our mirror。我们自伤 (SW_HIDE list / re-capture / 强发
 * CB_SHOWDROPDOWN) 才是"二次展不开"的根源。closeCombo 参数保留兼容调用点, 已忽略。 */
static void vb6_uc_popupClear389(int closeCombo) {
    HWND m  = g_popup389.mirror;
    HWND c  = g_popup389.combo;
    HWND ow = g_popup389.owner;
    (void)closeCombo;
    
    if (!m && !c && !ow) return;
    vb6_uc_uninstallMouseHook391();   /* 第391刀: 收起即摘 WH_MOUSE 钩 */
    memset(&g_popup389, 0, sizeof(g_popup389));   /* 先清: 下面 SendMessage 会重入 */
    /* 第391刀修正: 收起时复位 native combo 的 dropped 标志。CB_SHOWDROPDOWN(TRUE) 打开的下拉
     * 若我们不复位, combo 内部仍认为"已展开" → 下一次 CB_SHOWDROPDOWN(TRUE) 是空操作 → 不再发
     * WM_CTLCOLORLISTBOX → 重开失效 (b804 REOPEN2/3 读数)。这里对 combo 直接发 FALSE; 它已 undrop
     * 时是无害空操作。用 PostMessage 出栈避免在鼠标/capture 消息处理里重入 combo。 */
    if (c && IsWindow(c)) SendMessageW(c, CB_SHOWDROPDOWN, (WPARAM)FALSE, 0);
    if (m && IsWindow(m)) {
        if (GetCapture() == m) ReleaseCapture();
        ShowWindow(m, SW_HIDE);
    }
    if (g_popupHost390 && IsWindow(g_popupHost390)) {
        if (GetCapture() == g_popupHost390) ReleaseCapture();   /* 第391刀: 收 host 的 capture */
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

/* 账 #305 第391刀: combo 自然 undrop (点别处 / 再点箭头 / 选完) 会给它的 parent (UC 宿主) 发
 * WM_COMMAND + CBN_CLOSEUP, lParam = combo HWND。这是"列表已关"的唯一权威信号 —— 由 UC 宿主
 * 在 WM_COMMAND 派发到窗体表之前先问一句: 这枚 combo 是不是正在弹我们那个下拉? 是就把我们的
 * mirror/宿主收起 (不再依赖 ComboLBox 的 capture 时序, 所以重开永远干净)。返回 1 表示已认领
 * (调用方仍可继续正常上抛给 VB6 UC 自己的事件处理)。 */
int vb6_UC_ComboPopupCloseUp391(void* ucHost, unsigned msg, unsigned wparam, void* lparam) {
    (void)ucHost; (void)msg; (void)wparam; (void)lparam;
    /* 第391刀修正: **不能**拿 CBN_CLOSEUP 当收起判据 —— mirror 是我们自己的独立窗 (挂在弹窗宿主
     * 下), 用户点它时 native combo 会认为"焦点/鼠标离开了自己的列表"而 undrop + 发 CBN_CLOSEUP,
     * 于是"点一行"就触发收起 → 无法连续勾选 (b805 STILL 读数)。点别处收起交给 WH_MOUSE 钩 (只认
     * 硬件点击) + owner 通道 (切走/最小化), 二次展开交给 CB_SHOWDROPDOWN 复位 + CTLCOLOR。 */
    return 0;
}

/* 第391刀: 弹窗开着时装线程级 WH_MOUSE 钩做"点别处收起"。比 host SetCapture 稳 —— 用户点表单上
 * 别的控件时, 那控件/focus 变化会悄悄弄丢 host 的 capture, 导致 host 收不到那条 down (用户读数:
 * "点别处列表不收")。WH_MOUSE(线程) 在本线程每条鼠标消息派发前都进来, 与焦点/capture 无关:
 * 落点不在弹窗宿主矩形内 (mirror 铺满宿主) → 收起 + 摘钩。返回 CallNextHookEx 让点击照常送到
 * 底下控件 (与真 combo 一致: 点别处 = 关下拉 + 那一下照常生效)。 */
static LRESULT CALLBACK vb6_uc_mouseHook391(int code, WPARAM w, LPARAM l) {
    if (code == HC_ACTION && g_popup389.mirror && g_popupHost390) {
        UINT mm = (UINT)w;
        if (mm == WM_LBUTTONDOWN || mm == WM_RBUTTONDOWN || mm == WM_MBUTTONDOWN ||
            mm == WM_NCLBUTTONDOWN || mm == WM_NCRBUTTONDOWN || mm == WM_NCMBUTTONDOWN ||
            mm == WM_LBUTTONDBLCLK || mm == WM_NCLBUTTONDBLCLK) {
            MSLLHOOKSTRUCT* mh = (MSLLHOOKSTRUCT*)l;
            RECT hr;
            /* ⚠ 第391刀修正: 忽略**注入/合成**的鼠标事件 (LLMHF_INJECTED)。WH_MOUSE(线程) 对本线程
             * 内 SendMessage 派发的鼠标消息也会触发 —— 夹具的"点行"以及我们自己把 ComboLBox 点击
             * 转给 mirror 的 relay 都是这种合成消息, 若照 pt 判"弹窗外"会误收 (b805 STILL 读数:
             * 点一行列表反而关了 → 无法连续勾选)。真用户点击是硬件消息 (flags 无 INJECTED), 才走
             * 收起判据。 */
            if (mh && !(mh->flags & 0x00000001 /*LLMHF_INJECTED*/) && GetWindowRect(g_popupHost390, &hr)) {
                if (!PtInRect(&hr, mh->pt)) {
                    vb6_uc_popupHide389();
                }
            }
        }
    }
    return CallNextHookEx(g_mouseHook391, code, w, l);
}

static void vb6_uc_installMouseHook391(void) {
    if (g_mouseHook391) return;
    g_mouseHook391 = SetWindowsHookExW(WH_MOUSE, vb6_uc_mouseHook391,
                                       GetModuleHandleW(NULL), GetCurrentThreadId());
}
static void vb6_uc_uninstallMouseHook391(void) {
    if (g_mouseHook391) { UnhookWindowsHookEx(g_mouseHook391); g_mouseHook391 = NULL; }
}

/* 弹出: 定位 + 显示 + 装两条收起通道。mirror 挂到自己的弹窗宿主下面 (第390刀)。 */
static void vb6_uc_popupShow389(HWND mirror, HWND combo, HWND nativeList) {
    RECT r;
    int wpx, hpx, items, vis;
    HWND top, host;

    /* WM_CTLCOLORLISTBOX 在列表重绘时会再来一次; 同一枚 mirror 已经在弹就直接返回,
     * 免得 Clear+Show 抖一下。 */
    
    if (g_popup389.mirror == mirror && IsWindowVisible(mirror)) {  return; }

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
    /* ⚠ 账 #305 第391刀: 必须**先**落 g_popup389 状态再 ShowWindow/UpdateWindow。
     * 否则下面强制重画同步触发的首帧 WM_DRAWITEM, 经 UC 宿主 → vb6_UC_ComboPopupOwnerDraw390
     * 时判据 `dis->hwndItem != g_popup389.mirror` 因 mirror 刚被上面 popupClear389(0) 清成
     * NULL 而**丢掉首帧** → "点开是空白、滚动一下才显示" (用户读数)。 */
    g_popup389.mirror = mirror;
    g_popup389.combo = combo;
    g_popup389.nativeList = nativeList;

    MoveWindow(mirror, 0, 0, wpx, hpx, TRUE);
    ShowWindow(mirror, SW_SHOW);
    /* 账 #305 第391刀 (第390刀遗留的"关闭后再次点展开不了"): 宿主窗口上一轮收起只做了
     * ShowWindow(SW_HIDE), 重开时必须显式再 SW_SHOW 一次; 单靠下面 SetWindowPos 的
     * SWP_SHOWWINDOW 在某些时序下 (宿主仍是 WS_VISIBLE 被系统记为不可见 / owned popup 刚被
     * 关掉) 不生效 → 列表弹不出来。先 SW_SHOW 宿主再 SetWindowPos 定位, 稳。 */
    ShowWindow(host, SW_SHOW);
    SetWindowPos(host, HWND_TOPMOST, r.left, r.bottom, wpx, hpx,
                 SWP_SHOWWINDOW | SWP_NOACTIVATE);
    /* 换过父窗口之后必须强制重画一次: 第一次 WM_DRAWITEM 可能还在旧父 (UC 宿主) 名下
     * 被丢掉, 结果整块空白只剩焦点框。 */
    InvalidateRect(mirror, NULL, TRUE);
    UpdateWindow(mirror);

    /* 第391刀: 弹开后装 WH_MOUSE 线程钩做"点别处收起" (比 host capture 可靠)。 */
    vb6_uc_installMouseHook391();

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
        if (!g_popup389.mirror) break;
        {
            /* ⚠ 账 #305 第391刀 (combo 自绘下拉最稳的收法): ComboLBox 才是 capture 主人
             * (combo 下拉时自己 SetCapture 给它), 所以弹窗开着时的鼠标消息先到这里。判据只有一条:
             * 点落在我们的 mirror 矩形内 → 转给 mirror 处理条目交互; 落在 mirror 外 → **原样放行给
             * ComboLBox 的默认过程**, 让 Win32 combo 走它自己的"点到列表外 = undrop"逻辑, 它会发
             * CBN_CLOSEUP 给 parent, 由 vb6_UC_ComboPopupCloseUp391 收 our mirror。
             * 老代码在这里自己 popupHide389 + SetCapture 抢回 capture + CB_SHOWDROPDOWN 强复位,
             * 把 combo 的 dropped/capture 状态机搞乱 → 二次展不开 (用户读数)。全部交给 combo。 */
            POINT pt;
            RECT rc;
            pt.x = (int)(short)LOWORD(l);
            pt.y = (int)(short)HIWORD(l);
            ClientToScreen(h, &pt);
            GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) {
                vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l);
                return 0;
            }
        }
        break;
    }
    case WM_MOUSEMOVE:
        if (g_popup389.mirror && (w & MK_LBUTTON)) {
            POINT pt; RECT rc;
            pt.x = (int)(short)LOWORD(l); pt.y = (int)(short)HIWORD(l);
            ClientToScreen(h, &pt); GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) { vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l); return 0; }
        }
        break;
    case WM_LBUTTONUP:
    case WM_RBUTTONUP:
    case WM_MBUTTONUP:
        if (g_popup389.mirror) {
            POINT pt; RECT rc;
            pt.x = (int)(short)LOWORD(l); pt.y = (int)(short)HIWORD(l);
            ClientToScreen(h, &pt); GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) { vb6_uc_relayMouse390(h, g_popup389.mirror, m, w, l); return 0; }
        }
        break;
    case WM_MOUSEWHEEL:
        if (g_popup389.mirror) {
            /* wheel 的 lParam 本来就是屏幕坐标, 落在 mirror 内才转, 否则放行。 */
            POINT pt; RECT rc;
            pt.x = (int)(short)LOWORD(l); pt.y = (int)(short)HIWORD(l);
            GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) { SendMessageW(g_popup389.mirror, m, w, l); return 0; }
        }
        break;
    case WM_NCLBUTTONDOWN: {
        if (g_popup389.mirror) {
            POINT pt; RECT rc;
            pt.x = (int)(short)LOWORD(l); pt.y = (int)(short)HIWORD(l);
            GetWindowRect(g_popup389.mirror, &rc);
            if (PtInRect(&rc, pt)) {
                SendMessageW(g_popup389.mirror, WM_NCLBUTTONDOWN, HTVSCROLL, l);
                return 0;
            }
        }
        break;
    }
    case WM_CAPTURECHANGED:
        if (g_popup389.mirror) {
            /* capture 主人 (ComboLBox) 的 capture 变了。判据 (第390刀沿用的权威口径):
             *  - 被别人抢走 (点了别窗口/别程序) → 收起;
             *  - gain==NULL && cap==NULL = 只是被**放掉** (拖动选择松手), 不是被抢 → 重新抓回
             *    capture, **不收** (否则点一行就把列表关掉, b805 STILL 读数)。
             * ⚠ 别只看 GetCapture(): 这条消息可能在新 capture 落定前就到, 那时 cap 还是 NULL。 */
            HWND gain = (HWND)l;
            HWND cap = GetCapture();
            if ((gain && (gain == g_popup389.mirror || IsChild(g_popup389.mirror, gain))) ||
                (cap && (cap == g_popup389.mirror || IsChild(g_popup389.mirror, cap)))) {
                break;
            }
            if (!gain && !cap) {
                if (!g_restoring390) {
                    g_restoring390 = 1;
                    SetCapture(h);
                    g_restoring390 = 0;
                }
                break;
            }
            vb6_uc_popupHide389();
            return 0;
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
/* 找/记忆 combo 对应的 sibling mirror listbox (VB6 设计期 sibling)。首次扫描后 SetProp 固定。 */
static HWND vb6_uc_comboMirrorWnd(HWND h, DWORD_PTR ref) {
    HWND mirror = (HWND)GetPropW(h, L"VB6_Mirror388");
    if (mirror && IsWindow(mirror)) return mirror;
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
    return mirror;
}

/* ⚠ 账 #305 第391刀 (二次展不开的真正修法): 不再"骑" native combo 的 dropped 状态
 * (combo 空列表 mouse-up 命中测试判定在列表外 → 立即自 undrop + CBN_CLOSEUP → 开完秒关,
 * 且我们 re-capture / CB_SHOWDROPDOWN 复位把 combo 状态机彻底打乱 → 再点箭头打不开)。
 * 改为**自己接管开关**: 吞掉 combo 的 WM_(N)LBUTTONDOWN, combo 永不进入 dropped;
 * 我们 toggle 自家 mirror 弹窗 + SetCapture(弹窗宿主) 兜"点别处"收起。
 * CTLCOLORLISTBOX 保留作兜底 (万一 combo 仍以别的方式下拉)。 */
static LRESULT CALLBACK vb6_uc_comboMirror388(HWND h, UINT m, WPARAM w, LPARAM l,
                                              UINT_PTR id, DWORD_PTR ref) {
    (void)id;
    if (m == WM_LBUTTONDOWN || m == WM_NCLBUTTONDOWN || m == WM_RBUTTONDOWN || m == WM_NCRBUTTONDOWN) {
        if (g_popup389.combo == h) {
            /* 已开 → 再点箭头/输入区 = 关。第391刀核心: **不碰 combo 的 dropped/capture 状态机**
             * (老代码 SW_HIDE native list + re-capture ComboLBox + CB_SHOWDROPDOWN 复位, 把后续
             * 箭头点击全吞进隐藏窗 → 二次展不开)。吞掉 combo 这一击 + 自己管开合: combo 永不进
             * dropped ⇒ 每次点箭头都是干净 toggle, 二次三次都能开。收起时释放 host capture。 */
            
            if (g_popup389.mirror && GetParent(g_popup389.mirror) &&
                GetCapture() == GetParent(g_popup389.mirror)) ReleaseCapture();
            vb6_uc_popupClear389(0);
            return 0;
        }
        HWND mirror = vb6_uc_comboMirrorWnd(h, ref);
        
        if (mirror) {
            vb6_uc_popupShow389(mirror, h, NULL);
            /* host 抓 capture → 点别处收 (click-away); 用一小段 arm 窗口吃掉"开下拉这一击"的
             * 补发/余波 down, 避免刚弹就自杀 (第391刀二次展不开的另一半)。 */
            HWND host = g_popup389.mirror ? GetParent(g_popup389.mirror) : NULL;
            if (host && IsWindow(host)) {
                g_armUntil391 = GetTickCount() + 300;
                SetCapture(host);
            }
        }
        return 0;   /* 吞掉, combo 不 drop */
    }
    if (m == WM_CTLCOLORLISTBOX) {
        HWND mirror = vb6_uc_comboMirrorWnd(h, ref);
        if (mirror && g_popup389.combo != h) vb6_uc_popupShow389(mirror, h, (HWND)l);
        return g_defSubclassProc388 ? g_defSubclassProc388(h, m, w, l) : DefWindowProcW(h, m, w, l);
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
