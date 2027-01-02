// vb6forms_animation.c — b1004: MSComCtl2.Animation 原生复刻 (SysAnimate32)
//
// 不加载 MSCOMCT2.OCX：窗口类是 comctl32 注册的 SysAnimate32
// (vb6forms.c 的 InitCommonControlsEx 已请求 ICC_ANIMATE_CLASS)。
// 属性读回直问控件样式位；AutoPlay/Center/BackStyle 通过 GWL_STYLE 的
// ACS_AUTOPLAY(4)/ACS_CENTER(1)/ACS_TRANSPARENT(2) 切换后重排一次。
// 方法 Open/Play/Stop/Close 直发 ACM_OPEN(WM_USER+100)/ACM_PLAY(+101)/ACM_STOP(+102)。
// 背景：BackStyle=0(默认 Transparent) 挂 ACS_TRANSPARENT + VB6_BackStyle0，
//       父窗 WM_CTLCOLORSTATIC 走透明空刷；BackStyle=1(Opaque) 用 BackColor 实心刷。

#ifdef _WIN32
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#endif

#include <stdint.h>

#include "vb6forms.h"
#include "vb6forms_internal.h"

#ifdef _WIN32

#define VA_ACS_CENTER      0x0001L
#define VA_ACS_TRANSPARENT 0x0002L
#define VA_ACS_AUTOPLAY    0x0004L

#define VA_ACM_OPEN (WM_USER + 100)
#define VA_ACM_PLAY (WM_USER + 101)
#define VA_ACM_STOP (WM_USER + 102)

#define VA_UNSET (-999)

static void va_styleToggle(HWND h, LONG_PTR add, LONG_PTR remove) {
    LONG_PTR st = GetWindowLongPtrW(h, GWL_STYLE);
    LONG_PTR ns = (st & ~remove) | add;
    if (ns == st) return;
    SetWindowLongPtrW(h, GWL_STYLE, ns);
    SetWindowPos(h, NULL, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    InvalidateRect(h, NULL, TRUE);
}

static int va_hasStyle(HWND h, LONG_PTR bit) {
    return (GetWindowLongPtrW(h, GWL_STYLE) & bit) != 0;
}

static int va_intProp(HWND h, const wchar_t* name, int def) {
    HANDLE p = GetPropW(h, name);
    return p ? (int)(INT_PTR)p : def;
}

static void va_playRaw(HWND h, int repeat, int startFrame, int endFrame) {
    WORD rep = (repeat < 0) ? 0xFFFFu : (WORD)repeat;
    if (repeat == 0) rep = 1;
    WORD start = (startFrame < 0) ? 0u : (WORD)startFrame;
    WORD finish = (endFrame < 0) ? 0xFFFFu : (WORD)endFrame;
    SendMessageW(h, VA_ACM_PLAY,
                 (WPARAM)(DWORD)MAKELONG(rep, start),
                 (LPARAM)(DWORD)finish);
}

void vb6_Anim_Init(void* hwnd, long autoPlay, long backStyle, long center,
                   long enabled, long oleDropMode) {
    HWND h = (HWND)hwnd;
    if (!h) return;

    long ap = (autoPlay == VA_UNSET) ? 0 : autoPlay;
    long bs = (backStyle == VA_UNSET) ? 0 : backStyle;
    long ce = (center == VA_UNSET) ? 0 : center;

    if (ap) va_styleToggle(h, VA_ACS_AUTOPLAY, 0);
    else    va_styleToggle(h, 0, VA_ACS_AUTOPLAY);
    if (ce) va_styleToggle(h, VA_ACS_CENTER, 0);
    else    va_styleToggle(h, 0, VA_ACS_CENTER);

    if (bs == 0) {
        va_styleToggle(h, VA_ACS_TRANSPARENT, 0);
        SetPropW(h, L"VB6_BackStyle0", (HANDLE)1);
    } else {
        va_styleToggle(h, 0, VA_ACS_TRANSPARENT);
        RemovePropW(h, L"VB6_BackStyle0");
        // 标成 Set 过 ⇒ 父窗 WM_CTLCOLORSTATIC 走 BackColor 实心刷。
        vb6_SetControlBackColor(hwnd, vb6_GetControlBackColor(hwnd));
    }

    if (enabled != VA_UNSET)
        vb6_SetControlEnabled(hwnd, enabled ? 1 : 0);

    if (oleDropMode != VA_UNSET && oleDropMode != 0) {
        SetPropW(h, L"VB6_Anim_OLEDropMode", (HANDLE)(INT_PTR)oleDropMode);
        vb6_SetOLEDropMode(hwnd, (int32_t)oleDropMode);
    } else {
        SetPropW(h, L"VB6_Anim_OLEDropMode", (HANDLE)0);
    }
}

int32_t vb6_GetAnimAutoPlay(void* hwnd) {
    if (!hwnd) return 0;
    return va_hasStyle((HWND)hwnd, VA_ACS_AUTOPLAY) ? -1 : 0;
}

void vb6_SetAnimAutoPlay(void* hwnd, int32_t on) {
    if (!hwnd) return;
    HWND h = (HWND)hwnd;
    if (on) va_styleToggle(h, VA_ACS_AUTOPLAY, 0);
    else    va_styleToggle(h, 0, VA_ACS_AUTOPLAY);
    if (on && va_intProp(h, L"VB6_Anim_Opened", 0))
        vb6_Anim_PlayDefaults(hwnd);
    else if (!on)
        vb6_Anim_Stop(hwnd);
}

int32_t vb6_GetAnimBackStyle(void* hwnd) {
    if (!hwnd) return 0;
    return va_hasStyle((HWND)hwnd, VA_ACS_TRANSPARENT) ? 0 : 1;
}

void vb6_SetAnimBackStyle(void* hwnd, int32_t v) {
    if (!hwnd) return;
    HWND h = (HWND)hwnd;
    if (v == 0) {
        va_styleToggle(h, VA_ACS_TRANSPARENT, 0);
        SetPropW(h, L"VB6_BackStyle0", (HANDLE)1);
    } else {
        va_styleToggle(h, 0, VA_ACS_TRANSPARENT);
        RemovePropW(h, L"VB6_BackStyle0");
        vb6_SetControlBackColor(hwnd, vb6_GetControlBackColor(hwnd));
    }
    InvalidateRect(h, NULL, TRUE);
}

int32_t vb6_GetAnimCenter(void* hwnd) {
    if (!hwnd) return 0;
    return va_hasStyle((HWND)hwnd, VA_ACS_CENTER) ? -1 : 0;
}

void vb6_SetAnimCenter(void* hwnd, int32_t on) {
    if (!hwnd) return;
    HWND h = (HWND)hwnd;
    if (on) va_styleToggle(h, VA_ACS_CENTER, 0);
    else    va_styleToggle(h, 0, VA_ACS_CENTER);
    InvalidateRect(h, NULL, TRUE);
}

int32_t vb6_GetAnimOLEDropMode(void* hwnd) {
    if (!hwnd) return 0;
    return va_intProp((HWND)hwnd, L"VB6_Anim_OLEDropMode", 0);
}

void vb6_SetAnimOLEDropMode(void* hwnd, int32_t v) {
    if (!hwnd) return;
    SetPropW((HWND)hwnd, L"VB6_Anim_OLEDropMode", (HANDLE)(INT_PTR)v);
    vb6_SetOLEDropMode(hwnd, v ? 1 : 0);
}

void vb6_Anim_Open(void* hwnd, void* bstrFilename) {
    HWND h = (HWND)hwnd;
    if (!h) return;
    const wchar_t* path = (const wchar_t*)bstrFilename;
    LRESULT ok = SendMessageW(h, VA_ACM_OPEN, 0, (LPARAM)path);
    if (ok && path && path[0]) {
        SetPropW(h, L"VB6_Anim_Opened", (HANDLE)1);
        if (va_hasStyle(h, VA_ACS_AUTOPLAY))
            vb6_Anim_PlayDefaults(hwnd);
    } else {
        RemovePropW(h, L"VB6_Anim_Opened");
    }
}

void vb6_Anim_Play(void* hwnd, int32_t repeat, int32_t startFrame, int32_t endFrame) {
    if (!hwnd) return;
    va_playRaw((HWND)hwnd, (int)repeat, (int)startFrame, (int)endFrame);
}

void vb6_Anim_PlayDefaults(void* hwnd) {
    if (!hwnd) return;
    // VB6 默认 RepeatCount = -1（连续循环），StartFrame = 0，EndFrame = -1（到末帧）。
    va_playRaw((HWND)hwnd, -1, 0, -1);
}

void vb6_Anim_Stop(void* hwnd) {
    if (!hwnd) return;
    SendMessageW((HWND)hwnd, VA_ACM_STOP, 0, 0);
}

void vb6_Anim_Close(void* hwnd) {
    HWND h = (HWND)hwnd;
    if (!h) return;
    vb6_Anim_Stop(hwnd);
    RemovePropW(h, L"VB6_Anim_Opened");
    SendMessageW(h, VA_ACM_OPEN, 0, 0);
}

void vb6_Anim_AboutBox(void* hwnd) {
    MessageBoxW((HWND)hwnd, L"MSComCtl2 Animation Control (C3 native)",
                L"About Animation", MB_OK | MB_ICONINFORMATION);
}

#endif  // _WIN32
