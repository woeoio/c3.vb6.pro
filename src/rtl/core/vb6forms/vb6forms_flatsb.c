// vb6forms_flatsb.c — b1004: MSComCtl2.FlatScrollBar 原生复刻
//
// 窗口用标准 SCROLLBAR 类（与 HScrollBar/VScrollBar 同类：SCROLLBAR 是 Win32 标准滚动条，
// 不是 OCX 窗口），值面直接复用 vb6forms_scroll.c 的 Min/Max/Value/SmallChange/LargeChange
// 读写与父窗 WM_HSCROLL/WM_VSCROLL 通知通道。UF: IFlatSB 的 Appearance/Arrows/Orientation
// 是自身的属性面；Orientation 通过 SBS_VERT/SBS_HORZ 样式位切换。

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#endif

#include <stdint.h>

#include "vb6forms.h"
#include "vb6forms_internal.h"

#ifdef _WIN32

#define VF_SBS_VERT 0x0001L
#define VF_SBS_HORZ 0x0000L
#define VF_UNSET    (-999)

static int vf_intProp(HWND h, const wchar_t* name, int def) {
    HANDLE p = GetPropW(h, name);
    return p ? (int)(INT_PTR)p : def;
}

static void vf_restoreSbarSubclass(HWND h) {
    // vb6_CreateControl 对 SCROLLBAR 类会调 vb6_InstallScrollBarSubclass：
    // 普通尺寸只关主题，小尺寸会挂 VB6_SBar_OrigProc 自绘子类化。FlatScrollBar 是
    // 系统滚动条语义（不是 VB6 自绘的 ThunderRT6 滚动条），这里把自绘子类还原掉。
    WNDPROC orig = (WNDPROC)GetPropW(h, L"VB6_SBar_OrigProc");
    if (orig) {
        SetWindowLongPtrW(h, GWLP_WNDPROC, (LONG_PTR)orig);
        RemovePropW(h, L"VB6_SBar_OrigProc");
        RemovePropW(h, L"VB6_SBar_Track");
        RemovePropW(h, L"VB6_SBar_Hot");
    }
}

static void vf_applyOrientation(HWND h, int ori) {
    LONG_PTR st = GetWindowLongPtrW(h, GWL_STYLE);
    LONG_PTR ns = (ori == 0)
        ? ((st | (LONG_PTR)VF_SBS_VERT) & ~(LONG_PTR)VF_SBS_HORZ)
        : ((st | (LONG_PTR)VF_SBS_HORZ) & ~(LONG_PTR)VF_SBS_VERT);
    if (ns == st) return;
    SetWindowLongPtrW(h, GWL_STYLE, ns);
    SetWindowPos(h, NULL, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    InvalidateRect(h, NULL, TRUE);
}

static void vf_applyClassicTheme(HWND h) {
    typedef HRESULT (WINAPI *PFN_SWT)(HWND, LPCWSTR, LPCWSTR);
    HMODULE ux = LoadLibraryW(L"uxtheme.dll");
    if (!ux) return;
    PFN_SWT pfn = (PFN_SWT)(void*)GetProcAddress(ux, "SetWindowTheme");
    if (pfn) pfn(h, L"", L"");
    FreeLibrary(ux);
}

void vb6_FlatSB_Init(void* hwnd, long min, long max, long value,
                     long smallChange, long largeChange, long orientation,
                     long appearance, long arrows, long enabled) {
    HWND h = (HWND)hwnd;
    if (!h) return;

    SetPropW(h, L"VB6_FlatSB", (HANDLE)1);
    vf_restoreSbarSubclass(h);
    vf_applyClassicTheme(h);

    int mn = (min == VF_UNSET) ? 0 : (int)min;
    int mx = (max == VF_UNSET) ? 32767 : (int)max;
    int sc = (smallChange == VF_UNSET) ? 1 : (int)smallChange;
    int lc = (largeChange == VF_UNSET) ? 1 : (int)largeChange;
    int val = (value == VF_UNSET) ? 0 : (int)value;

    if (orientation != VF_UNSET) {
        vf_applyOrientation(h, orientation == 0 ? 0 : 1);
    }
    if (appearance != VF_UNSET)
        SetPropW(h, L"VB6_FlatSB_Appearance", (HANDLE)(INT_PTR)appearance);
    if (arrows != VF_UNSET)
        SetPropW(h, L"VB6_FlatSB_Arrows", (HANDLE)(INT_PTR)arrows);

    vb6_SetScrollMin(hwnd, mn);
    vb6_SetScrollMax(hwnd, mx);
    vb6_SetSmallChange(hwnd, sc);
    vb6_SetLargeChange(hwnd, lc);
    vb6_SetScrollValue(hwnd, val);

    if (enabled != VF_UNSET)
        vb6_SetControlEnabled(hwnd, enabled ? 1 : 0);

    InvalidateRect(h, NULL, TRUE);
}

int32_t vb6_GetFlatSBAppearance(void* hwnd) {
    if (!hwnd) return 0;
    return vf_intProp((HWND)hwnd, L"VB6_FlatSB_Appearance", 0);  // fsb3D
}

void vb6_SetFlatSBAppearance(void* hwnd, int32_t v) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_FlatSB_Appearance", (HANDLE)(INT_PTR)v);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_GetFlatSBArrows(void* hwnd) {
    if (!hwnd) return 0;
    return vf_intProp((HWND)hwnd, L"VB6_FlatSB_Arrows", 0);      // cc2Both
}

void vb6_SetFlatSBArrows(void* hwnd, int32_t v) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_FlatSB_Arrows", (HANDLE)(INT_PTR)v);
    InvalidateRect((HWND)hwnd, NULL, TRUE);
}

int32_t vb6_GetFlatSBOrientation(void* hwnd) {
    if (!hwnd) return 0;
    LONG_PTR st = GetWindowLongPtrW((HWND)hwnd, GWL_STYLE);
    return (st & (LONG_PTR)VF_SBS_VERT) ? 0 : 1;  // 0=Vertical 1=Horizontal
}

void vb6_SetFlatSBOrientation(void* hwnd, int32_t v) {
    if (!hwnd) return;
    vf_applyOrientation((HWND)hwnd, v == 0 ? 0 : 1);
}

void vb6_FlatSB_SetHwndNoop(void* hwnd, intptr_t v) {
    (void)hwnd;
    (void)v;
}

void vb6_FlatSB_AboutBox(void* hwnd) {
    MessageBoxW((HWND)hwnd, L"MSComCtl2 FlatScrollBar Control (C3 native)",
                L"About FlatScrollBar", MB_OK | MB_ICONINFORMATION);
}

#endif  // _WIN32
