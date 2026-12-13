// uc_combo_mirror388.c - 账 #305 第388刀: VB.ComboBox 自绘下拉镜像
//
// VB6 CheckBoxCombo 类 UC 的设计: native ComboBox 只做"文本显示区", 同 UC 里另一枚
// 设计期 ListBox (Style=1 Checkbox) 才是真正的下拉列表; UC 靠 ssc_Subclass(lhWndCombo)
// 拦 native combo 的 WM_CTLCOLORLISTBOX → 藏 native ComboLBox → ShowDropDown 弹自家
// listbox。C3 里 ssc 反射类 vtable 那条不通 (第386刀让 zAddressOf 优雅返 0,
// ssc_Subclass 什么也不做) → 用户点下拉看到 native combo 的自有空列表 (CB_GETCOUNT=0,
// items 全躺在隐藏的 lstListCheckBox 里, LB_GETCOUNT=10/20)。
//
// 本刀绕开 VB6 ssc 框架: RTL 给 Controls.Add("VB.ComboBox",...) 建出来的原生 combo
// 装一条 comctl32 SetWindowSubclass, 拦到 WM_CTLCOLORLISTBOX 就手动做等价动作:
//   1) 藏 native combo 的 ComboLBox (MoveWindow 到 0×1 + ShowWindow SW_HIDE) —— 这是
//      native combo 内部持有的**非 VB6 控件**窗口, 不受 R17 "uc_controls.c 里
//      vb6_ControlMove 是唯一摆位收口" 的约束;
//   2) 在同 UC parent 下 GetWindow(GW_CHILD)+GW_HWNDNEXT 找一枚 LB_GETCOUNT>0 的
//      LISTBOX (兼容标准 LISTBOX 与 C3 单字符 "L");
//   3) SetParent(mirror, GetDesktopWindow()) 让它成 top-level;
//   4) 加 WS_EX_TOOLWINDOW|WS_EX_CLIENTEDGE → SetWindowPos(HWND_TOPMOST, combo 下方
//      按 items 高, SWP_SHOWWINDOW) → SetFocus(mirror);
//   5) 给 mirror 自己装一条 subclass 拦 WM_KILLFOCUS → ShowWindow SW_HIDE 收起
//      (不 SetParent 回 UC, 保持下次直接 ShowWindow 最简);
//   6) mirror HWND 记忆在 combo 的 SetProp/GetProp ("VB6_Mirror388") 上, 首次扫描
//      一次固定, 之后重开下拉只 SetWindowPos+ShowWindow。
//
// owner-draw 勾选框留给第389刀 (Style=1 → LBS_OWNERDRAWFIXED + WM_MEASUREITEM/
// WM_DRAWITEM + 点行 toggle)、mouse hook / HideDropDown 精确时机留给第390刀。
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

/* comctl32 SetWindowSubclass/DefSubclassProc 动态解析 (口径抄第142刀
 * vb6_ForwardChildCommands, 避免硬链 comctl32 新符号, ordinal 410/413 优先)。 */
typedef LRESULT (CALLBACK *vb6_SubclassProc_388)(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
typedef BOOL    (WINAPI   *vb6_SetWindowSubclass_388)(HWND, vb6_SubclassProc_388, UINT_PTR, DWORD_PTR);
typedef LRESULT (WINAPI   *vb6_DefSubclassProc_388)(HWND, UINT, WPARAM, LPARAM);

static vb6_SetWindowSubclass_388 g_setWindowSubclass388 = NULL;
static vb6_DefSubclassProc_388   g_defSubclassProc388   = NULL;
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
}

/* 焦点丢失 → 收起镜像 listbox。挂在 mirror 自己的 subclass 上, 因为 mirror 已被
 * SetParent 到桌面 —— UC host 已不再收到它的通知。 */
static LRESULT CALLBACK vb6_uc_mirrorHide388(HWND h, UINT m, WPARAM w, LPARAM l,
                                             UINT_PTR id, DWORD_PTR ref) {
    (void)id; (void)ref;
    if (m == WM_KILLFOCUS) {
        ShowWindow(h, SW_HIDE);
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
                    g_setWindowSubclass388(mirror, vb6_uc_mirrorHide388, 0x56423848, 0);
                }
            }
        }
        if (mirror) {
            RECT r; GetWindowRect(h, &r);
            int wpx = r.right - r.left;
            int items = (int)(INT_PTR)SendMessageW(mirror, LB_GETCOUNT, 0, 0);
            int vis = items > 8 ? 8 : items;
            if (vis < 1) vis = 1;
            int hpx = vis * 16 + 4;
            if (GetParent(mirror) != GetDesktopWindow()) {
                SetParent(mirror, GetDesktopWindow());
            }
            LONG_PTR ex = GetWindowLongPtrW(mirror, GWL_EXSTYLE);
            if (!(ex & WS_EX_TOOLWINDOW)) {
                SetWindowLongPtrW(mirror, GWL_EXSTYLE, ex | WS_EX_TOOLWINDOW | WS_EX_CLIENTEDGE);
            }
            SetWindowPos(mirror, HWND_TOPMOST, r.left, r.bottom, wpx, hpx, SWP_SHOWWINDOW);
            SetFocus(mirror);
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
