// vb6_di_stubs.c - Fix 076: Declare import forwarding stubs
// C3 generates extern declarations with vb6_di_ prefix for VB6 Declare functions.
// These stubs forward from the vb6_di_ name to the real Windows API.
// Separate compilation unit to avoid #define conflicts with generated code.
//
// Fix 081e: ByVal Long参数在x64下映射为intptr_t (8字节), 以正确传递指针/句柄。
// ByRef Long参数保持int32_t*不变。
// Fix 082f: 所有stub参数类型与C3生成的头文件声明完全一致。

#include <windows.h>
#include <commctrl.h>   /* LBItemFromPt (Currency 桩) 声明在此头 */
#include <oleauto.h>
#include <olectl.h>
#include <vfw.h>
#include <oledlg.h>
#include <stdint.h>
#include <math.h>
#include <shlwapi.h>
/* Currency 的 4 位定点缩放只许问主人 vb6_CurrencyScale (vb6rtl_base.h, 账 #305
   §11.159; 它把整数部分与小数部分拆开, 避免「先乘再舍」的双重舍入)。
   本文件是独立的编译单元, 直接 include 那个头即可 —— 它与生成码的 #define 冲突无关。 */
#include "vb6rtl_base.h"

// Use static CRT to match the generated code linkage
#pragma comment(lib, "gdi32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

/* ================= Currency-boundary Declare stubs =================
 * VB6 的 Currency 形参在 Declare 边界上是**原始 64 位定标整数** (value*10000):
 *   ByVal -> 8 字节整数按值 (x64 通用寄存器 / x86 栈槽);
 *   ByRef -> 指向该 int64 的指针 (API 直接写原始位, 如 GetFileSizeEx)。
 * C3 内部把 Currency 承载为 double 的**值** (Fix 126), 生成的原型是 double/double*,
 * 所以换算只能发生在桩里: 调用点前后都是表达式, `If API(...) <> 0 Then 用变量` 这种
 * 同句消费等不到语句末回写 (pdFSO.FileLenW_Large 实测恒返回 0 ⇒ 所有文件判零长度 ⇒
 * PhotoDemon 主题永远加载不出来)。
 * 这些符号由 gen_di_stubs.ps1 从本文件自动识别为"手写符号"并跳过, 重新生成桩族文件
 * 时不会再把它们覆盖回 1:1 double 转发。 */
static int64_t vb6_di_cur_raw(double v) { return vb6_CurrencyScale(v); }
static double vb6_di_cur_val(int64_t raw) { return (double)raw / 10000.0; }

/* FileTimeToLocalFileTime: 两侧 Currency (ByRef), 入 raw/出 raw -> 值 */
intptr_t __stdcall vb6_di_FileTimeToLocalFileTime(double* lpFileTime, double* lpLocalFileTime) {
    int64_t rawIn = vb6_di_cur_raw(*lpFileTime);
    int64_t rawOut = vb6_di_cur_raw(*lpLocalFileTime);
    intptr_t r = ((intptr_t (WINAPI *)(int64_t*, int64_t*))FileTimeToLocalFileTime)(&rawIn, &rawOut);
    *lpLocalFileTime = vb6_di_cur_val(rawOut);
    return r;
}
/* GetSystemTimeAsFileTime: Currency (ByRef) 出参 */
void __stdcall vb6_di_GetSystemTimeAsFileTime(double* dstTime) {
    int64_t raw = vb6_di_cur_raw(*dstTime);
    ((void (WINAPI *)(int64_t*))GetSystemTimeAsFileTime)(&raw);
    *dstTime = vb6_di_cur_val(raw);
}
/* QueryPerformanceCounter / Frequency: Currency (ByRef) 出参 */
intptr_t __stdcall vb6_di_QueryPerformanceCounter(double* lpPerformanceCount) {
    int64_t raw = vb6_di_cur_raw(*lpPerformanceCount);
    intptr_t r = ((intptr_t (WINAPI *)(int64_t*))QueryPerformanceCounter)(&raw);
    *lpPerformanceCount = vb6_di_cur_val(raw);
    return r;
}
intptr_t __stdcall vb6_di_QueryPerformanceFrequency(double* lpFrequency) {
    int64_t raw = vb6_di_cur_raw(*lpFrequency);
    intptr_t r = ((intptr_t (WINAPI *)(int64_t*))QueryPerformanceFrequency)(&raw);
    *lpFrequency = vb6_di_cur_val(raw);
    return r;
}
/* GetFileSizeEx: Currency (ByRef) 出参 (LARGE_INTEGER 字节数) */
intptr_t __stdcall vb6_di_GetFileSizeEx(intptr_t hFile, double* lpFileSize) {
    int64_t raw = vb6_di_cur_raw(*lpFileSize);
    intptr_t r = ((intptr_t (WINAPI *)(intptr_t, int64_t*))GetFileSizeEx)(hFile, &raw);
    *lpFileSize = vb6_di_cur_val(raw);
    return r;
}
/* SetFilePointerEx: Currency (ByVal) */
intptr_t __stdcall vb6_di_SetFilePointerEx(intptr_t hFile, double liDistanceToMove, void* lpNewFilePointer, intptr_t dwMoveMethod) {
    int64_t raw = vb6_di_cur_raw(liDistanceToMove);
    return ((intptr_t (WINAPI *)(intptr_t, int64_t, void*, intptr_t))SetFilePointerEx)(hFile, raw, lpNewFilePointer, dwMoveMethod);
}
/* StrFormatByteSizeW: Currency (ByVal) */
intptr_t __stdcall vb6_di_StrFormatByteSizeW(double srcSize, intptr_t ptrDstString, intptr_t sizeDstStringInChars) {
    int64_t raw = vb6_di_cur_raw(srcSize);
    return ((intptr_t (WINAPI *)(int64_t, intptr_t, intptr_t))StrFormatByteSizeW)(raw, ptrDstString, sizeDstStringInChars);
}
/* WindowFromPoint / ChildWindowFromPoint: Declare 里常见把 ByVal POINTAPI 展成
 * 两个 ByVal Long 的写法（x86 stdcall 栈布局与 8 字节 POINT 完全相同）：
 *   Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
 * 生成码按这条 VB 声明发 `(int32_t xPoint, int32_t yPoint)` 调用；旧桩却按
 * `double XY` (Currency) 收，x86 下把两个 int32 当 double 读，得到垃圾坐标，
 * 导致 SnowCalcButton 判断 `WindowFromPoint(...) = UserControl.hWnd` 永假，
 * Click 事件整条不发（下拉按钮点不开 frmCalculator）。按真实签名收 x/y。 */
intptr_t __stdcall vb6_di_WindowFromPoint(int32_t xPoint, int32_t yPoint) {
    POINT pt; pt.x = xPoint; pt.y = yPoint;
    return (intptr_t)WindowFromPoint(pt);
}
intptr_t __stdcall vb6_di_ChildWindowFromPoint(intptr_t hWndParent, int32_t xPoint, int32_t yPoint) {
    POINT pt; pt.x = xPoint; pt.y = yPoint;
    return (intptr_t)ChildWindowFromPoint((HWND)hWndParent, pt);
}
intptr_t __stdcall vb6_di_LBItemFromPt(intptr_t hLB, double XY, intptr_t bAutoScroll) {
    return ((intptr_t (WINAPI *)(intptr_t, int64_t, intptr_t))LBItemFromPt)(hLB, vb6_di_cur_raw(XY), bAutoScroll);
}
/* VarDecFromI8 / VarI8FromDec / VarI8FromR8 / VarI8FromStr: Currency 即 int64 载体 */
intptr_t __stdcall vb6_di_VarDecFromI8(double i64In, void* pDecOut) {
    return ((intptr_t (WINAPI *)(int64_t, void*))VarDecFromI8)(vb6_di_cur_raw(i64In), pDecOut);
}
intptr_t __stdcall vb6_di_VarI8FromDec(void* pDecIn, double* i64Out) {
    int64_t raw = 0;
    intptr_t r = ((intptr_t (WINAPI *)(void*, int64_t*))VarI8FromDec)(pDecIn, &raw);
    *i64Out = vb6_di_cur_val(raw);
    return r;
}
intptr_t __stdcall vb6_di_VarI8FromR8(double DblIn, double* i64Out) {
    int64_t raw = 0;
    intptr_t r = ((intptr_t (WINAPI *)(double, int64_t*))VarI8FromR8)(DblIn, &raw);
    *i64Out = vb6_di_cur_val(raw);
    return r;
}
intptr_t __stdcall vb6_di_VarI8FromStr(intptr_t lpStrIn, intptr_t LCID, intptr_t dwFlags, double* i64Out) {
    int64_t raw = 0;
    intptr_t r = ((intptr_t (WINAPI *)(intptr_t, intptr_t, intptr_t, int64_t*))VarI8FromStr)(lpStrIn, LCID, dwFlags, &raw);
    *i64Out = vb6_di_cur_val(raw);
    return r;
}

/* GDI32 forwarding stubs */
intptr_t __stdcall vb6_di_CreateEnhMetaFileW(intptr_t a, intptr_t b, intptr_t c, intptr_t d) {
    return (intptr_t)(uintptr_t)CreateEnhMetaFileW((HDC)(uintptr_t)a, (LPCWSTR)(uintptr_t)b, (const RECT*)(uintptr_t)c, (LPCWSTR)(uintptr_t)d);
}
intptr_t __stdcall vb6_di_CloseEnhMetaFile(intptr_t a) {
    return (intptr_t)(uintptr_t)CloseEnhMetaFile((HDC)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_GetStockObject(intptr_t a) {
    return (intptr_t)(uintptr_t)GetStockObject((int)a);
}
intptr_t __stdcall vb6_di_SelectObject(intptr_t a, intptr_t b) {
    return (intptr_t)(uintptr_t)SelectObject((HDC)(uintptr_t)a, (HGDIOBJ)(uintptr_t)b);
}
// gdi32: GetMapMode —— 账 (prjNewAniGif modTileBlt: SetMapMode lHDCMem, GetMapMode(lHDCdest))
// 不在生成器目录里, 手写补上; 调用约定必须是 __stdcall (VB6 Declare 默认 StdCall)。
intptr_t __stdcall vb6_di_GetMapMode(intptr_t a) {
    return (intptr_t)(uintptr_t)GetMapMode((HDC)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_DeleteObject(intptr_t a) {
    return (intptr_t)DeleteObject((HGDIOBJ)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_CreateSolidBrush(intptr_t a) {
    return (intptr_t)(uintptr_t)CreateSolidBrush((COLORREF)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_CreateCompatibleDC(intptr_t a) {
    return (intptr_t)(uintptr_t)CreateCompatibleDC((HDC)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_DeleteDC(intptr_t a) {
    return (intptr_t)DeleteDC((HDC)(uintptr_t)a);
}
intptr_t __stdcall vb6_di_CreateDIBSection(intptr_t a, void* b, intptr_t c, intptr_t* d, intptr_t e, intptr_t f) {
    return (intptr_t)(uintptr_t)CreateDIBSection((HDC)(uintptr_t)a, (BITMAPINFO*)b, (UINT)c, (void**)d, (HANDLE)(uintptr_t)e, (DWORD)f);
}
intptr_t __stdcall vb6_di_SetStretchBltMode(intptr_t a, intptr_t b) {
    return (intptr_t)SetStretchBltMode((HDC)(uintptr_t)a, (int)b);
}
intptr_t __stdcall vb6_di_StretchBlt(intptr_t a, intptr_t b, intptr_t c, intptr_t d, intptr_t e, intptr_t f, intptr_t g, intptr_t h, intptr_t i, intptr_t j, intptr_t k) {
    StretchBlt((HDC)(uintptr_t)a, (int)b, (int)c, (int)d, (int)e, (HDC)(uintptr_t)f, (int)g, (int)h, (int)i, (int)j, (DWORD)k);
    return 1;
}
intptr_t __stdcall vb6_di_GetDeviceCaps(intptr_t a, intptr_t b) {
    return (intptr_t)GetDeviceCaps((HDC)(uintptr_t)a, (int)b);
}
intptr_t __stdcall vb6_di_PolyPolygon(intptr_t a, void* b, void* c, intptr_t d) {
    return (intptr_t)PolyPolygon((HDC)(uintptr_t)a, (const POINT*)b, (const INT*)c, (int)d);
}
intptr_t __stdcall vb6_di_SetMapMode(intptr_t a, intptr_t b) {
    return (intptr_t)SetMapMode((HDC)(uintptr_t)a, (int)b);
}

/* USER32 forwarding stubs */
intptr_t __stdcall vb6_di_FillRect(intptr_t a, RECT* b, intptr_t c) {
    return (intptr_t)FillRect((HDC)(uintptr_t)a, b, (HBRUSH)(uintptr_t)c);
}

/* P6.4c: BalloonTooltips 需要的 user32 转发 (声明省略 LPARAM 名字, 按 C3 生成的
 * intptr_t 签名逐一转发). Fix 082f: 与生成头文件 vb6_di_ 原型逐参一致. */
intptr_t __stdcall vb6_di_CreateWindowExW(intptr_t dwExStyle, intptr_t lpClassName, intptr_t lpWindowName, intptr_t dwStyle, intptr_t X, intptr_t Y, intptr_t nWidth, intptr_t nHeight, intptr_t hWndParent, intptr_t hMenu, intptr_t hInstance, void* lpParam) {
    return (intptr_t)(uintptr_t)CreateWindowExW((DWORD)dwExStyle, (LPCWSTR)(uintptr_t)lpClassName, (LPCWSTR)(uintptr_t)lpWindowName, (DWORD)dwStyle, (int)X, (int)Y, (int)nWidth, (int)nHeight, (HWND)(uintptr_t)hWndParent, (HMENU)(uintptr_t)hMenu, (HINSTANCE)(uintptr_t)hInstance, lpParam);
}
intptr_t __stdcall vb6_di_GetWindowLongW(intptr_t hWnd, intptr_t nIndex) {
    return (intptr_t)(uintptr_t)GetWindowLongW((HWND)(uintptr_t)hWnd, (int)nIndex);
}
/* GetWindow — §56.73. VB6 口径: 顶层窗体的 GW_OWNER 是隐藏的 ThunderMain。
 * 只在真 API 回 NULL 时补答, 且**从不真的设 owner** —— 设了的话 .NET
 * Process.MainWindowHandle (靠"无主 + 可见"认主窗口) 会让 GUI 套件全体找不到主窗口
 * (实测 2026-12-07: BalloonTooltips/Charts2020/czUI/… 全部 10s 超时)。
 * 实现在 vb6forms.c (窗口类名 VB6_Form_* 判定 + ThunderRT6Main 懒建)。 */
extern void* vb6_Forms_GetOwnerOverride(void* hwnd);
intptr_t __stdcall vb6_di_GetWindow(intptr_t hWnd, intptr_t wCmd) {
    intptr_t r = (intptr_t)(uintptr_t)GetWindow((HWND)(uintptr_t)hWnd, (UINT)wCmd);
    if (r == 0 && (int)wCmd == 4 /* GW_OWNER */) {
        void* ov = vb6_Forms_GetOwnerOverride((void*)(uintptr_t)hWnd);
        if (ov) return (intptr_t)(uintptr_t)ov;
    }
    return r;
}
intptr_t __stdcall vb6_di_TrackMouseEvent(intptr_t lpEventTrack) {
    return (intptr_t)TrackMouseEvent((LPTRACKMOUSEEVENT)(uintptr_t)lpEventTrack);
}
/* 账 #305 第四百七刀 (簇D1): McListBox.ctl:215 `Declare Function TrackMouseEventComCtl Lib
 * "Comctl32" Alias "_TrackMouseEvent"` —— C3 把带下划线前缀的 Alias 规范成 vb6_di_vb6__TrackMouseEvent
 * (见 cgen_decl_api.cpp), 生成器 Substring(7) 会得到不存在的 "vb6__TrackMouseEvent" 而误发坏桩
 * (RTL 里 C2065 连累全体工程)。故此符号留手, 生成器 step-2 检测到 vb6_di_stubs.c 已定义即跳过。
 * _TrackMouseEvent 在老 SDK 是 commctrl.h 宏、在新 SDK 由 comctl32/uxtheme 按名导出; 为避免宏/链接
 * 歧义, 走 GetProcAddress 动态解析 (与 SetWindowTheme 同一手法), 先 comctl32 再退 user32。 */
intptr_t __stdcall vb6_di_vb6__TrackMouseEvent(intptr_t lpEventTrack) {
    typedef BOOL(WINAPI* fnTrackMouseEvent)(LPTRACKMOUSEEVENT);
    static fnTrackMouseEvent pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) pfn = (fnTrackMouseEvent)GetProcAddress(h, "_TrackMouseEvent");
        if (!pfn) pfn = TrackMouseEvent;
    }
    if (pfn) return (intptr_t)pfn((LPTRACKMOUSEEVENT)(uintptr_t)lpEventTrack);
    return 0;
}
/* SetWindowTheme 在 uxtheme.dll (无 user32 导出), 动态解析避免引入 uxtheme.lib. */
intptr_t __stdcall vb6_di_SetWindowTheme(intptr_t hWnd, intptr_t pszSubAppName, intptr_t pszSubIdList) {
    typedef intptr_t(WINAPI* fnSetWindowTheme)(intptr_t, intptr_t, intptr_t);
    static fnSetWindowTheme pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"uxtheme.dll");
        if (!h) h = LoadLibraryW(L"uxtheme.dll");
        if (h) pfn = (fnSetWindowTheme)GetProcAddress(h, "SetWindowTheme");
    }
    if (pfn) return pfn(hWnd, pszSubAppName, pszSubIdList);
    return 0;
}

/* 枚举进程用例 (EnumProc): 三个 Declare 缺桩导致 LNK2019。放在手维护文件里,
 * 生成器识别 vb6_di_stubs.c 已定义即跳过, regen 不会丢。 */
/* LocalAlloc (kernel32) — ByVal Long(flags)/LongPtr(size): 逐槽 intptr_t */
intptr_t __stdcall vb6_di_LocalAlloc(intptr_t uFlags, intptr_t uBytes) {
    return ((intptr_t (WINAPI *)(UINT, SIZE_T))LocalAlloc)((UINT)uFlags, (SIZE_T)(uintptr_t)uBytes);
}
/* QueryDosDeviceW (kernel32) — ByVal LongPtr 名字/目标 + ByVal Long 长度 */
intptr_t __stdcall vb6_di_QueryDosDeviceW(intptr_t lpDeviceName, intptr_t lpTargetPath, intptr_t ucchMax) {
    return ((intptr_t (WINAPI *)(LPCWSTR, LPWSTR, DWORD))QueryDosDeviceW)(
        (LPCWSTR)(uintptr_t)lpDeviceName, (LPWSTR)(uintptr_t)lpTargetPath, (DWORD)(uintptr_t)ucchMax);
}
/* NtQuerySystemInformation (ntdll, 私有导出) — 动态解析, 不引 ntdll.lib。
 * 四个槽: ByVal class + byref/val 指针 + byval len + byref 出参; 均按 intptr_t 承载。 */
intptr_t __stdcall vb6_di_NtQuerySystemInformation(intptr_t SystemInformationClass, intptr_t SystemInformation, intptr_t SystemInformationLength, intptr_t ReturnLength) {
    typedef intptr_t(WINAPI* fnNtQuerySI)(intptr_t, void*, intptr_t, void*);
    static fnNtQuerySI pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"ntdll.dll");
        if (!h) h = LoadLibraryW(L"ntdll.dll");
        if (h) pfn = (fnNtQuerySI)GetProcAddress(h, "NtQuerySystemInformation");
    }
    if (pfn) return pfn(SystemInformationClass, (void*)(uintptr_t)SystemInformation, SystemInformationLength, (void*)(uintptr_t)ReturnLength);
    return (intptr_t)0xC0000001; /* STATUS_UNSUCCESSFUL */
}


/* KERNEL32 forwarding stubs */
intptr_t __stdcall vb6_di_WideCharToMultiByte(intptr_t a, intptr_t b, intptr_t c, intptr_t d, void* e, intptr_t f, intptr_t g, intptr_t h) {
    return (intptr_t)WideCharToMultiByte((UINT)a, (DWORD)b, (LPCWSTR)(uintptr_t)c, (int)d, (LPSTR)(uintptr_t)e, (int)f, (LPCSTR)(uintptr_t)g, (LPBOOL)(uintptr_t)h);
}

/* OLEAUT32 forwarding stubs */
intptr_t __stdcall vb6_di_OleCreatePictureIndirect(void* desc, void* riid, intptr_t fOwn, void** ppvObj) {
    return (intptr_t)OleCreatePictureIndirect((PICTDESC*)desc, (REFIID)riid, (BOOL)fOwn, ppvObj);
}
intptr_t __stdcall vb6_di_DispCallFunc(intptr_t pvInstance, intptr_t oVft, intptr_t lCc, int32_t vtReturn, intptr_t cActuals, void* prgVt, void* prgpVarg, void* pvargResult) {
    return (intptr_t)DispCallFunc((void*)(uintptr_t)pvInstance, (LONG_PTR)oVft, (CALLCONV)lCc, vtReturn, (UINT)cActuals, (VARTYPE*)prgVt, (VARIANTARG**)prgpVarg, pvargResult);
}

/* SHLWAPI ordinal #12 forwarding stub (SHCreateMemStream) */
void* __stdcall vb6_di_ord_12(void* a, intptr_t b) {
    typedef void* (WINAPI *fnSHCreateMemStream)(void*, int32_t);
    static fnSHCreateMemStream pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"shlwapi.dll");
        if (!h) h = LoadLibraryW(L"shlwapi.dll");
        if (h) pfn = (fnSHCreateMemStream)GetProcAddress(h, (LPCSTR)12);
    }
    if (pfn) return pfn(a, (int32_t)b);
    return NULL;
}

/* 账 #305 第49刀 (真语料 VBWebView2): 三枚**按名** Declare 转发桩。C3 对 `Declare ...
 * Lib "x" Function <name>` 发 `extern <ret> __stdcall vb6_di_<name>(...)`（Fix 076），
 * RTL 必须给实现，否则链接期 LNK2019。动态 GetProcAddress 解析目标 DLL，不新增 link 依赖。
 * 原型逐字对齐 C3 生成头（x86 装饰按参数字节 @N；x64 不装饰，按纯名匹配）。
 *   vb6_di_SHCreateMemStream(void*, int32_t)            @8   ← shlwapi  具名导出
 *   vb6_di_CreateEventW(int32_t, int32_t, int32_t, int32_t) @16 ← kernel32
 *   vb6_di_CoWaitForMultipleHandles(int32_t×3, void*, int32_t*) @20 ← ole32 */
void* __stdcall vb6_di_SHCreateMemStream(void* pInit, int32_t cbInit) {
    typedef void* (WINAPI *fnSCMS)(const void*, uint32_t);
    static fnSCMS pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"shlwapi.dll");
        if (!h) h = LoadLibraryW(L"shlwapi.dll");
        if (h) pfn = (fnSCMS)GetProcAddress(h, "SHCreateMemStream");
    }
    return pfn ? pfn((const void*)pInit, (uint32_t)cbInit) : NULL;
}
intptr_t __stdcall vb6_di_CreateEventW(int32_t lpEventAttributes, int32_t bManualReset,
                                       int32_t bInitialState, int32_t lpName) {
    /* LPSECURITY_ATTRIBUTES / LPCWSTR 在 VB6 Declare 里被写成 Long (x86 指针截断到 int32，
       与调用方 C3 交回的实际指针一致); 经由整型回 casts。CreateEventW 由 windows.h 声明。 */
    return (intptr_t)CreateEventW((LPSECURITY_ATTRIBUTES)(UINT_PTR)lpEventAttributes,
                                  (BOOL)bManualReset, (BOOL)bInitialState,
                                  (LPCWSTR)(UINT_PTR)lpName);
}
intptr_t __stdcall vb6_di_CoWaitForMultipleHandles(int32_t dwFlags, int32_t dwTimeout,
                                                   int32_t cHandles, void* pHandles,
                                                   int32_t* lpdwindex) {
    typedef int32_t (WINAPI *fnCWFMH)(int32_t, int32_t, int32_t, const void*, int32_t*);
    static fnCWFMH pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"ole32.dll");
        if (!h) h = LoadLibraryW(L"ole32.dll");
        if (h) pfn = (fnCWFMH)GetProcAddress(h, "CoWaitForMultipleHandles");
    }
    /* 解析不到: 返回 CO_E_NOTINITIALIZED (0x800401E0) 常量，调用点按 HRESULT 判定不崩。 */
    return pfn ? (intptr_t)pfn(dwFlags, dwTimeout, cHandles, (const void*)pHandles, lpdwindex)
               : (intptr_t)0x800401E0L;
}

/* Fix 093a: COMCTL32 ordinal #413 forwarding stub (DefSubclassProc).
 * VB6: Declare Function DefSubclassProc Lib "comctl32" Alias "#413" (...)
 * The SDK's comctl32.lib does not export DefSubclassProc by name, so resolve the
 * ordinal at first use (falling back to the named export on newer comctl32). */
intptr_t __stdcall vb6_di_ord_413(intptr_t hWnd, intptr_t wMsg, intptr_t wParam, intptr_t lParam) {
    typedef intptr_t (WINAPI *fnDefSubclassProc)(intptr_t, intptr_t, intptr_t, intptr_t);
    static fnDefSubclassProc pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) {
            pfn = (fnDefSubclassProc)GetProcAddress(h, (LPCSTR)413);
            if (!pfn) pfn = (fnDefSubclassProc)GetProcAddress(h, "DefSubclassProc");
        }
    }
    if (pfn) return pfn(hWnd, wMsg, wParam, lParam);
    return 0;
}

/* P6.4c: COMCTL32 ordinal #410/#411/#412 (SetWindowSubclass/GetWindowSubclass/
 * RemoveWindowSubclass). 同类序数优先 + 导出名兜底的动态解析. */
intptr_t __stdcall vb6_di_ord_410(intptr_t hWnd, intptr_t pfnSubclass, intptr_t uIdSubclass, intptr_t dwRefData) {
    typedef intptr_t (WINAPI *fnSetWindowSubclass)(intptr_t, intptr_t, intptr_t, intptr_t);
    static fnSetWindowSubclass pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) {
            pfn = (fnSetWindowSubclass)GetProcAddress(h, (LPCSTR)410);
            if (!pfn) pfn = (fnSetWindowSubclass)GetProcAddress(h, "SetWindowSubclass");
        }
    }
    if (pfn) return pfn(hWnd, pfnSubclass, uIdSubclass, dwRefData);
    return 0;
}
intptr_t __stdcall vb6_di_ord_411(intptr_t hWnd, intptr_t pfnSubclass, intptr_t uIdSubclass, int32_t* pdwRefData) {
    typedef intptr_t (WINAPI *fnGetWindowSubclass)(intptr_t, intptr_t, intptr_t, DWORD*);
    static fnGetWindowSubclass pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) {
            pfn = (fnGetWindowSubclass)GetProcAddress(h, (LPCSTR)411);
            if (!pfn) pfn = (fnGetWindowSubclass)GetProcAddress(h, "GetWindowSubclass");
        }
    }
    if (pfn) return pfn(hWnd, pfnSubclass, uIdSubclass, pdwRefData);
    return 0;
}
intptr_t __stdcall vb6_di_ord_412(intptr_t hWnd, intptr_t pfnSubclass, intptr_t uIdSubclass) {
    typedef intptr_t (WINAPI *fnRemoveWindowSubclass)(intptr_t, intptr_t, intptr_t);
    static fnRemoveWindowSubclass pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) {
            pfn = (fnRemoveWindowSubclass)GetProcAddress(h, (LPCSTR)412);
            if (!pfn) pfn = (fnRemoveWindowSubclass)GetProcAddress(h, "RemoveWindowSubclass");
        }
    }
    if (pfn) return pfn(hWnd, pfnSubclass, uIdSubclass);
    return 0;
}

/* ============================================================
 * Fix 092z-2: msvbvm60 (VB6 运行时) 原生实现
 * ------------------------------------------------------------
 * VBMAN 源码有 10 个模块 14 处 `Declare ... Lib "msvbvm60"`, 但:
 *   1. VB6 运行时只有 32 位 (SysWOW64\msvbvm60.dll), x64 下无导入库可链;
 *   2. C3 生成的引用名是内部名 vb6_di_<name>, MSVBVM60.DLL 导出表里是
 *      VarPtr / __vbaObjSetAddref / 序号 —— 二者无法互相解析。
 * 故这些符号一律在 RTL 原生实现, 不做 LoadLibrary 转发。
 * 序号对照 (dumpbin /exports C:\Windows\SysWOW64\msvbvm60.dll):
 *   644 = VarPtr             350 = __vbaObjSetAddref
 * ============================================================ */

/* ArrPtr: `Private Declare Function ArrPtr Lib "msvbvm60" Alias "VarPtr" (Ptr() As Any) As Long`
 *
 * VB6 语义: VarPtr(x) = &x —— 返回变量自身的地址。
 * 数组 ByRef 传递时, C3 传给本函数的实参已经是数组变量指针的地址
 * (生成声明为 vb6_SafeArray1D**), 即 VB6 的 &baBuffer, 故恒等返回即正确。
 *
 * 调用点语义核对 (mdTlsThunks.bas):
 *   CopyMemory(lBufPtr, ByVal ArrPtr(baBuffer), LenB(lBufPtr))
 *       -> 读出 SAFEARRAY* (数组未分配时为 0, 代码据此判断)
 *   CopyMemory(ByVal ArrPtr(baBuffer), ByVal ArrPtr(baInput), 4)
 *       -> 交换两个 SAFEARRAY*
 * 两者都要求返回「数组变量地址」而非 SAFEARRAY* 本身, 恒等返回满足。 */
intptr_t __stdcall vb6_di_VarPtr(void* Ptr) {
    return (intptr_t)Ptr;
}

/* vbaObjSetAddref:
 *   Private Declare Function vbaObjSetAddref Lib "msvbvm60" Alias "__vbaObjSetAddref"
 *       (oDest As Any, ByVal lSrcPtr As Long) As Long
 *
 * VB6 运行时语义: if (psrc) psrc->AddRef(); *ppdst = psrc; 返回 HRESULT。
 * 旧值不在此处 Release (原版 VB6 由调用侧处理), 保持同一行为以避免误 Release
 * 非持有引用而崩溃; 代价是覆盖旧值时可能泄漏一次引用, 与原版一致。
 * 调用点: vbaObjSetAddref((void*)&(oCallback), _vb6_with_60->ClientCertCallback) */
/* Fix 164x2 (fan/dev 移植): 只在来源是**真实 COM 对象**时才调用 AddRef。
 * VB6 运行时的 psrc 永远是带 lpVtbl 的 IUnknown; 但 C3 编译的类实例 (vb6_cls_*)
 * 是纯 C 结构体, 没有 vtable (VBFlexGridBase.bas 把 ObjPtr(Me) 即类结构体地址经
 * FlexObjSetAddRef 存进对象变量)。若无条件 AddRef, 会对结构体首 qword (常是窗口
 * 句柄) 解引用当 vtable 调 [vtbl+8] -> 0xC0000005。用 VirtualQuery 守卫: 仅当
 * vtable 指针落在已提交可读页且第 2 槽 (AddRef) 指向可执行代码时才视为 COM。
 * 真 COM (StdPicture 等) 的 AddRef 语义原样保留。 */
static int vb6_di_IsRealComObject(const void* p) {
    if (!p) return 0;
    const void* vtbl = *((void* const*)p);
    if (!vtbl) return 0;
    MEMORY_BASIC_INFORMATION mbi;
    if (VirtualQuery(vtbl, &mbi, sizeof(mbi)) != sizeof(mbi)) return 0;
    if (mbi.State != MEM_COMMIT) return 0;
    if (mbi.Protect & (PAGE_NOACCESS | PAGE_GUARD)) return 0;
    const void* addref = *((void* const*)vtbl + 1);
    if (!addref) return 0;
    if (VirtualQuery(addref, &mbi, sizeof(mbi)) != sizeof(mbi)) return 0;
    if (mbi.State != MEM_COMMIT) return 0;
    DWORD prot = mbi.Protect & 0xFF;  /* 剥离 PAGE_GUARD/NOCACHE/WRITECOMBINE 修饰位 */
    return (prot == PAGE_EXECUTE || prot == PAGE_EXECUTE_READ
            || prot == PAGE_EXECUTE_READWRITE || prot == PAGE_EXECUTE_WRITECOPY);
}
/* 账 #305 第四百x刀: `ObjPtr(UC 实例)` 答的是「安全 scan 桩」而不是实例本身。
 * 反方向这一族 Declare (`__vbaObjSetAddref` / `__vbaObjAddref` / `__vbaObjSet`) 必须
 * 把桩还原回真实实例 —— 否则 VBFlexGridBase.FlexSubclassProc 里的
 * `FlexObjSetAddRef This, uIdSubclass` 会把 `This` 指到桩上（字段全 0），
 * WM_PAINT → DrawGrid 读到 hWnd/Rows/Cols = 0，表格整片空白。 */
extern int vb6_VtblStubOwner(uintptr_t p, void** out);

static intptr_t vb6_di_resolveVtblStub(intptr_t p) {
    void* real = NULL;
    if (p && vb6_VtblStubOwner((uintptr_t)p, &real) && real) return (intptr_t)(uintptr_t)real;
    return p;
}

intptr_t __stdcall vb6_di_vb6___vbaObjSetAddref(void* oDest, intptr_t lSrcPtr) {
    lSrcPtr = vb6_di_resolveVtblStub(lSrcPtr);
    if (lSrcPtr && vb6_di_IsRealComObject((const void*)(uintptr_t)lSrcPtr)) {
        IUnknown* pSrc = (IUnknown*)(uintptr_t)lSrcPtr;
        pSrc->lpVtbl->AddRef(pSrc);
    }
    *(void**)oDest = (void*)(uintptr_t)lSrcPtr;
    return 0; /* S_OK */
}

/* Fix 160z (fan/dev 移植): msvbvm60 运行时 __vbaObjAddref / __vbaObjSet
 * (VBFlexGridBase 声明)。
 * __vbaObjAddref: 对已持有引用加一次引用并返回 S_OK (与 SetAddref 的存储部分
 * 不同, 本符号只增加引用, 不写回目标)。
 * __vbaObjSet: 把对象指针写入目标空位, 不加引用 (调用侧已接管所有权的场合)。 */
intptr_t __stdcall vb6_di_vb6___vbaObjAddref(intptr_t lpObject) {
    lpObject = vb6_di_resolveVtblStub(lpObject);
    if (lpObject && vb6_di_IsRealComObject((const void*)(uintptr_t)lpObject)) {
        IUnknown* pObj = (IUnknown*)(uintptr_t)lpObject;
        pObj->lpVtbl->AddRef(pObj);
    }
    return 0; /* S_OK */
}
intptr_t __stdcall vb6_di_vb6___vbaObjSet(void* Destination, intptr_t lpObject) {
    *(void**)Destination = (void*)(uintptr_t)vb6_di_resolveVtblStub(lpObject);
    return 0; /* S_OK */
}

/* Fix 160z-2 (fan/dev 移植): HtmlHelpW 由 hhctrl.ocx 导出, x64 SDK 无该导入库,
 * 故按名动态解析 (isNoImportLib 只防链接, 这里提供真实现)。 */
intptr_t __stdcall vb6_di_HtmlHelpW(intptr_t hWndCaller, intptr_t lpszFile, intptr_t uCommand, intptr_t dwData) {
    static void (WINAPI* fnHtmlHelp)() = NULL;
    if (fnHtmlHelp == NULL) {
        HMODULE m = LoadLibraryA("hhctrl.ocx");
        if (m != NULL) { fnHtmlHelp = (void (WINAPI*)())GetProcAddress(m, "HtmlHelpW"); }
    }
    if (fnHtmlHelp == NULL) { return 0; }
    return (intptr_t)((intptr_t (WINAPI*)(intptr_t, intptr_t, intptr_t, intptr_t))fnHtmlHelp)(hWndCaller, lpszFile, uCommand, dwData);
}

/* C30-10: HtmlHelpA —— 同一枚 hhctrl 导出，只是 VB6 声明里用 `Alias "HtmlHelpA"` 时
 * C3 生成的桩名不同（按 Alias 名走 vb6_di_<Alias>）⇒ 只有 W 桩时链接报
 *   Main.obj : error LNK2019: 无法解析的外部符号 HtmlHelp
 * 真实例程：江西省医保药品查询系统\Module1.bas:15
 *   Declare Function HtmlHelp Lib "hhctrl.ocx" Alias "HtmlHelpA"
 *       (ByVal hwndCaller As Long, ByVal pszFile As String,
 *        ByVal uCommand As Long, dwData As Any) As Long
 *
 * 为什么不往 A 版转发：A 版要 char*，而 C3 交进来的实参是 BSTR（宽字符），
 * 转码反而多一道错源。hhctrl 的 W/A 两枚导出在语义上只差字符串宽度，
 * 这里直接复用 W 桩 —— 缺 hhctrl.ocx 的机器上照旧返回 0（与没装 HTML Help 的 VB6 一致）。
 * 本机实测：System32\hhctrl.ocx 737,280 字节 / SysWOW64\hhctrl.ocx 619,520 字节，
 * 导出表里 HtmlHelpW 与 HtmlHelpA 都在。 */
intptr_t __stdcall vb6_di_HtmlHelpA(intptr_t hWndCaller, BSTR lpszFile, intptr_t uCommand, void* dwData) {
    return vb6_di_HtmlHelpW(hWndCaller, (intptr_t)lpszFile, uCommand, (intptr_t)dwData);
}

/* 序号 644 别名 (VBMAN cToolsArray.cls):
 *   Private Declare Function SplitLongToBytes Lib "msvbvm60" Alias "#644"
 *       (ByVal lngNum As Long) As longByteType
 * 序号 644 实测就是 VarPtr。x86 下 VarPtr 直接把入参(此处即 Long 的值)当返回值放回 EAX,
 * 而 VB6 对 4 字节 UDT 返回值同样取 EAX, 于是该声明成了「Long 按 4 字节位重解释」的技巧
 * (小端: a1 = 最低字节)。x64 下按值返回同布局的 4 字节结构。
 * 该符号在 VBMAN 中只声明未使用, 实现以保证链接并保持语义一致。 */
typedef struct vb6_di_longByteType {
    uint8_t a1;
    uint8_t a2;
    uint8_t a3;
    uint8_t a4;
} vb6_di_longByteType;

vb6_di_longByteType __stdcall vb6_di_ord_644(intptr_t lngNum) {
    vb6_di_longByteType r;
    uint32_t v = (uint32_t)lngNum;

    r.a1 = (uint8_t)(v & 0xFF);
    r.a2 = (uint8_t)((v >> 8) & 0xFF);
    r.a3 = (uint8_t)((v >> 16) & 0xFF);
    r.a4 = (uint8_t)((v >> 24) & 0xFF);
    return r;
}

/* cryptdlg.dll 无导入库 (Windows SDK 10.0.26100.0 实测不提供 cryptdlg.lib),
 * 故本符号走动态加载, 不生成 #pragma comment(lib, ...) (见 cgen_decl.cpp)。
 * 对应 VBMAN cTlsSocket.cls:
 *   Private Declare Function CertSelectCertificate Lib "cryptdlg"
 *       Alias "CertSelectCertificateW" (pCertSelectInfo As Any) As Long
 * 原型: BOOL WINAPI CertSelectCertificateW(PCCERT_SELECT_STRUCT_W pCertSelectInfo)
 * (dumpbin /exports C:\Windows\System32\cryptdlg.dll -> 15 CertSelectCertificateW) */
intptr_t __stdcall vb6_di_CertSelectCertificateW(void* pCertSelectInfo) {
    typedef BOOL(WINAPI* fnCertSelectCertificateW)(void*);
    static fnCertSelectCertificateW pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"cryptdlg.dll");
        if (!h) h = LoadLibraryW(L"cryptdlg.dll");
        if (h) pfn = (fnCertSelectCertificateW)GetProcAddress(h, "CertSelectCertificateW");
    }
    if (pfn) return (intptr_t)pfn(pCertSelectInfo);
    return 0;
}

/* Fix 174 (fan/dev 移植): COMCTL32 ordinal #383 forwarding stub (VBFlexGridBase.bas:
 *   Declare Sub DoReaderMode Lib "comctl32" Alias "#383" (lpRMI As READERMODEINFO)
 *   -> vb6_di_ord_383(vb6_type_READERMODEINFO*), C3 生成代码以
 *   `#define DoReaderMode vb6_di_ord_383` 映射 (VBFlexGridBase.h:205).
 * Standard EXE 运行期无 ReaderMode 宿主, ordinal 解析失败时安全 no-op.
 * 结构与 C3 生成的 VB6_TYPE_READERMODEINFO_DEFINED 一致. */
typedef struct vb6_di_READERMODEINFO {
    int32_t cbSize;
    intptr_t hWnd;
    int32_t dwFlags;
    intptr_t lpRC;
    intptr_t lpfnScroll;
    intptr_t lpfnDispatch;
    intptr_t lParam;
} vb6_di_READERMODEINFO;
void __stdcall vb6_di_ord_383(vb6_di_READERMODEINFO* lpRMI) {
    typedef void (WINAPI* fnDoReaderMode)(vb6_di_READERMODEINFO*);
    static fnDoReaderMode pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"comctl32.dll");
        if (!h) h = LoadLibraryW(L"comctl32.dll");
        if (h) pfn = (fnDoReaderMode)GetProcAddress(h, (LPCSTR)383);
    }
    if (pfn) pfn(lpRMI);
}

/* qsort (msvcrt) — CDecl 比较回调的转发桩。msvcrt 不在 gen_di_stubs 的家族表内,
   手写于此 (生成器对手写名做跳过检测)。cmp 实参是 C3 生成的 __cdecl 调用桩,
   必须按 cdecl 调, 故此处显式函数指针转型。 */
#include <stdlib.h>
void __stdcall vb6_di_qsort(intptr_t base, intptr_t num, intptr_t width, intptr_t cmp) {
    qsort((void*)(uintptr_t)base, (size_t)num, (size_t)width,
          (int(__cdecl*)(const void*, const void*))(uintptr_t)cmp);
}

/* EnumWindows (user32) — 手写单桩 (不重跑 gen_di_stubs, 避免其携带式全文件重写).
   回调参数按 C3 生成的 intptr_t 原型接收, 内部转成真实 WNDENUMPROC。 */
typedef int (CALLBACK* vb6_di_WNDENUMPROC)(void*, intptr_t);
intptr_t __stdcall vb6_di_EnumWindows(intptr_t lpEnumFunc, intptr_t lParam) {
    return (intptr_t)EnumWindows((vb6_di_WNDENUMPROC)(uintptr_t)lpEnumFunc, (LPARAM)lParam);
}

/* K32GetProcessMemoryInfo (kernel32) — 手写单桩 (同上, 不重跑 gen_di_stubs)。
   第二参是调用方的 UDT 指针, C3 生成的原型是 `vb6_type_<名>*`, 这里收 void* 即可
   (两份声明在不同编译单元, 链接只看符号名)。走 LoadLibrary 而不是直接调, 是为了
   不给产物新增导入库依赖 —— 本仓的 Declare 一律不要求系统 .lib。 */
typedef BOOL (WINAPI* vb6_di_K32GetProcessMemoryInfo_fn)(HANDLE, void*, DWORD);
intptr_t __stdcall vb6_di_K32GetProcessMemoryInfo(intptr_t hProcess, void* ppmc, intptr_t cb) {
    static vb6_di_K32GetProcessMemoryInfo_fn pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"kernel32.dll");
        if (!h) h = LoadLibraryW(L"kernel32.dll");
        if (h) pfn = (vb6_di_K32GetProcessMemoryInfo_fn)GetProcAddress(h, "K32GetProcessMemoryInfo");
    }
    if (pfn) return (intptr_t)pfn((HANDLE)(uintptr_t)hProcess, ppmc, (DWORD)cb);
    return 0;
}

/* 账 #201 三枚手写单桩 —— ucTreeMaps (Charts 2020 的字体内存资源) 编译面全清之后卡在链接期的
   三条 LNK2019。为什么生成器没发它们：`AddFontMemResourceEx` 那一形的第三参在真源码里写的是
   `ByRef DESIGNVECTOR`（无 As ⇒ Variant），落在生成器的"形状不定就跳过"那一档；GDI+ 那两枚
   的名字里带 Font 会被路由到 text 那一族，但当时那一次会话没引用到 ⇒ 定义集里就是没有。
   照本文件既有的规矩：**不重跑 gen_di_stubs**（它按当次会话整文件重写，会撤掉别人的桩）。

   AddFontMemResourceEx 的第三参刻意交 NULL 而不是把那个 vb6_VARIANT* 转手给 GDI：
   VB6 那一形 `AddFontMemResourceEx(.bvData(0), n, 0&, cnt)` 写 0& 的意思是"没有 design vector"，
   而 Win32 对这一意的拼法就是 NULL；把 variant 的地址当 PDWORD 交进去，GDI 读到的是
   VARIANT 的头两个字（VT_I4 那一串），比 NULL 与"真 design vector"都更像东西 —— 那是伪造。
   gdiplus 那两枚走 LoadLibrary+GetProcAddress（gdiplus.h 是 C++ only，本仓的 Declare 一律
   不要求导入库），解析不到时回 GpStatus 的 InvalidParameter=2，与 gdiplus 族生成桩同形。 */

static void* vb6_di_gdiplus_hand_proc(const char* name) {
    static HMODULE mod = NULL;
    if (mod == NULL) { mod = LoadLibraryA("gdiplus.dll"); }
    return (mod != NULL) ? (void*)GetProcAddress(mod, name) : NULL;
}

typedef HANDLE (WINAPI* vb6_di_AddFontMemResourceEx_fn)(const void*, DWORD, const DWORD*, DWORD*);
intptr_t __stdcall vb6_di_AddFontMemResourceEx(void* pFont, intptr_t cbFont, void* pdv, int32_t* pcFonts) {
    static vb6_di_AddFontMemResourceEx_fn pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"gdi32.dll");
        if (!h) h = LoadLibraryW(L"gdi32.dll");
        if (h) pfn = (vb6_di_AddFontMemResourceEx_fn)GetProcAddress(h, "AddFontMemResourceEx");
    }
    (void)pdv;                                  /* 见上：调用方那个 0& 的语义就是 NULL */
    if (!pfn) return 0;                         /* 与 VB6 一致: 失败回 0, 调用方自己判 */
    return (intptr_t)(uintptr_t)pfn((const void*)(uintptr_t)pFont, (DWORD)cbFont, NULL,
                                    (DWORD*)pcFonts);
}

typedef intptr_t (WINAPI* vb6_di_GdipNewPrivateFontCollection_fn)(void*);
intptr_t __stdcall vb6_di_GdipNewPrivateFontCollection(int32_t* mFontCollection) {
    vb6_di_GdipNewPrivateFontCollection_fn fn =
        (vb6_di_GdipNewPrivateFontCollection_fn)vb6_di_gdiplus_hand_proc("GdipNewPrivateFontCollection");
    if (fn == NULL) { return (intptr_t)2; /* GpStatus InvalidParameter */ }
    return fn((void*)mFontCollection);
}

typedef intptr_t (WINAPI* vb6_di_GdipPrivateAddMemoryFont_fn)(void*, const void*, int);
intptr_t __stdcall vb6_di_GdipPrivateAddMemoryFont(intptr_t mFontCollection, void* mMemory, intptr_t mLength) {
    vb6_di_GdipPrivateAddMemoryFont_fn fn =
        (vb6_di_GdipPrivateAddMemoryFont_fn)vb6_di_gdiplus_hand_proc("GdipPrivateAddMemoryFont");
    if (fn == NULL) { return (intptr_t)2; /* GpStatus InvalidParameter */ }
    return fn((void*)(uintptr_t)mFontCollection, (const void*)mMemory, (int)mLength);
}

/* ============================================================
 * PutMem4 (msvbvm60 运行时, 无导入库) 原生实现
 * ------------------------------------------------------------
 * 文档: https://doc.twinbasic.vb6.pro/official/Reference/VBA/HiddenModule/PutMem4.html
 *   Sub PutMem4(Address As LongPtr, Value As Long)
 * 向 Address 写入 4 字节值, 本机字节序 (x86/x64 均为小端), 不做边界/对齐检查。
 * msvbvm60.lib 在 SDK 中不存在 (x64 无, x86 亦未随 SDK 分发), 故原生实现,
 * 与同文件其余 msvbvm60 桩一致。生成器把 msvbvm60 标记当作 unknown 族, 但本符号
 * 在此手写, 生成器按 HandFile 跳过、不会去发一个链接不到的转发桩。 */
intptr_t __stdcall vb6_di_PutMem4(intptr_t Addr, intptr_t Value) {
    *(int32_t*)(uintptr_t)Addr = (int32_t)Value;
    return 0;
}

/* ============================================================
 * GetMem1/2/4/8 + PutMem1/2/8 + GetMemPtr/PutMemPtr (msvbvm60 运行时, 无导入库) 原生实现
 * ------------------------------------------------------------
 * 家族口径 (twinBASIC HiddenModule 文档, doc.twinbasic.vb6.pro/.../HiddenModule/):
 *   GetMemN(ByVal Address As LongPtr, ByRef retVal As <N 宽整型/Currency>) —— Sub 形, 结果写回出参
 *   PutMemN(ByVal Address As LongPtr, ByVal Value As <N 宽整型/Currency>)
 * ABI 是量出来的不是猜的: capstone 反汇编本机 SysWOW64\msvbvm60.dll (2026-10-14),
 * 全部具名导出 (序号 = 名字序号表索引 + base 100):
 *   GetMem1 #317 / GetMem2 #300 / GetMem4 #301 / GetMem8 #302
 *       mov _, [Address]; mov [retVal], _; ret 8 —— 第二参就是出参指针 (Sub 形)
 *   PutMem1 #318 / PutMem2 #306 / PutMem4 #307: 值写 [Address]; ret 8
 *   PutMem8 #308: 8 字节**按值** (VB6 的 Currency 形), ret 0xc
 *   VarPtr  #644 (mov eax,[esp+4]; ret 4) —— 与 Fix 092z-2 的序号对照一致 (无漂移)
 * 语义照 DLL 原样: 裸解引用, 不做 NULL/边界/对齐检查 (文档同款措辞), 非法地址同 VB6
 * 一样直接 AV —— 不在此处伪造保护。
 * GetMem8/PutMem8 的 8 字节载体: Declare 边界上的 Currency 是原始 64 位整数 (value*10000),
 *   而 C3 内部承载为 double 的**值** (Fix 126), 故桩在边界上换算: 入参按 *10000 还原成
 *   原始位, 出参按 /10000 换回值 (memcpy 保位模式, raw 即被搬运的 8 字节)。
 * GetMemPtr/PutMemPtr: msvbvm60.dll **不导出** (名字表 0 命中), 是 twinBASIC 扩展 ——
 *   指针宽度 (x86 4 / x64 8) 的读/写; C3 侧即 intptr_t, 声明形:
 *   GetMemPtr(ByVal Address As LongPtr, ByRef retVal As LongPtr)
 *   PutMemPtr(ByVal Address As LongPtr, ByVal Value As LongPtr) */
#include <string.h>

void __stdcall vb6_di_GetMem1(intptr_t Address, uint8_t* retVal) {
    *retVal = *(const uint8_t*)(uintptr_t)Address;
}
void __stdcall vb6_di_GetMem2(intptr_t Address, int16_t* retVal) {
    *retVal = *(const int16_t*)(uintptr_t)Address;
}
void __stdcall vb6_di_GetMem4(intptr_t Address, int32_t* retVal) {
    *retVal = *(const int32_t*)(uintptr_t)Address;
}
void __stdcall vb6_di_GetMem8(intptr_t Address, double* retVal) {
    int64_t raw;
    memcpy(&raw, (const void*)(uintptr_t)Address, 8);
    *retVal = (double)raw / 10000.0;
}
void __stdcall vb6_di_GetMemPtr(intptr_t Address, intptr_t* retVal) {
    *retVal = *(const intptr_t*)(uintptr_t)Address;
}
void __stdcall vb6_di_PutMem1(intptr_t Address, uint8_t Value) {
    *(uint8_t*)(uintptr_t)Address = Value;
}
void __stdcall vb6_di_PutMem2(intptr_t Address, int16_t Value) {
    *(int16_t*)(uintptr_t)Address = Value;
}
/* PutMem4 见上方 (Fix 族1, ComCtlsDemo 先加的那枚) —— 值与落点都是 4 字节, 与 #307 同语义。 */
void __stdcall vb6_di_PutMem8(intptr_t Address, double Value) {
    int64_t raw = (int64_t)(Value * 10000.0);
    memcpy((void*)(uintptr_t)Address, &raw, 8);
}
void __stdcall vb6_di_PutMemPtr(intptr_t Address, intptr_t Value) {
    *(intptr_t*)(uintptr_t)Address = Value;
}

/* ============================================================
 * shell32 序数 #740 (SHCreateFileDataObject) 转发桩
 * ------------------------------------------------------------
 * ComCtlsDemo RichTextBox.bas:
 *   Declare Function SHCreateFileDataObject Lib "shell32" Alias "#740" (...)
 * 序数导出, 按序号动态解析 (shell32.lib 不导出该符号名)。
 * 第 5 参是生成的 vb6_ComIface_IDataObject**, 此处收 void** (ABI 兼容; 链接只看
 * 符号名与调用约定)。解析不到时回 0, 调用方自行判。 */
/* ============================================================
 * IsEqualGUID (guiddef.h 内联/宏, ole32 并未导出该名) 原生实现
 * ------------------------------------------------------------
 * ucSegmentedControl 语料 mIOleInPlaceActivate.bas:135:
 *   Private Declare Function IsEqualGUID Lib "ole32" (iid1 As GUID, iid2 As GUID) As Long
 * 两个形参都是 ByRef GUID ⇒ 生成端递进来的就是两枚指向 GUID 的指针 (void*).
 * 真 DLL 里没有这个导出符号 (它是 SDK 头里的 inline), 转发桩会在 cl 阶段找
 * 不到标识符 (实测 C2065), 故这里按 VB6 的 Boolean/Long 口径原生比较:
 * 相等回 -1 (VB True), 不等回 0。GUID 16 字节逐字节比。 */
intptr_t __stdcall vb6_di_IsEqualGUID(void* iid1, void* iid2) {
    return (iid1 && iid2 && memcmp(iid1, iid2, 16) == 0) ? -1 : 0;
}

typedef intptr_t (WINAPI* vb6_di_SHCreateFileDataObject_fn)(intptr_t, intptr_t, intptr_t, void*, void**);
intptr_t __stdcall vb6_di_ord_740(intptr_t pIDLFolder, intptr_t cIDL, intptr_t apIDL, void* pDataInner, void** ppDataObject) {
    static vb6_di_SHCreateFileDataObject_fn pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"shell32.dll");
        if (!h) h = LoadLibraryW(L"shell32.dll");
        if (h) pfn = (vb6_di_SHCreateFileDataObject_fn)GetProcAddress(h, (LPCSTR)740);
    }
    if (pfn) return pfn(pIDLFolder, cIDL, apIDL, pDataInner, ppDataObject);
    return 0;
}

/* ============================================================
 * LimitInputEditUC (modLimitInput.bas): shell32 #754 转发桩
 * ------------------------------------------------------------
 *   Public Declare PtrSafe Function SHLimitInputEditWithFlags Lib "shell32" Alias "#754" _
 *       (ByVal hwndEdit As LongPtr, pil As LIMITINPUT) As Long
 * shell32 只按序号导出 (GetProcAddress by name = NULL)，运行时按序号 754 取地址；
 * 参数按 ABI 收 (intptr_t, void*)（LIMITINPUT* 指针）。 */
typedef intptr_t (WINAPI* vb6_di_SHLimitInputEditWithFlags_fn)(intptr_t, void*);
intptr_t __stdcall vb6_di_ord_754(intptr_t hwndEdit, void* pil) {
    static vb6_di_SHLimitInputEditWithFlags_fn pfn = NULL;
    if (!pfn) {
        HMODULE h = GetModuleHandleW(L"shell32.dll");
        if (!h) h = LoadLibraryW(L"shell32.dll");
        if (h) pfn = (vb6_di_SHLimitInputEditWithFlags_fn)GetProcAddress(h, (LPCSTR)754);
    }
    if (pfn) return pfn(hwndEdit, pil);
    return 0;
}

/* ------------------------------------------------------------------
 * 账 §11.286: cTaskDialog 工程（真实世界工程 cTaskDialog.vbp）用到的 Declare。
 * 每一枚都按**规范 ABI**手写：参数一律 intptr_t（x86/x64 均为指针尺寸），
 * 转发给真实平面 API；一律延迟 GetProcAddress，避免把 comctl32 v6 / gdiplus
 * 变成加载期依赖（任务对话框在没有 v6 清单的宿主里也要能起来）。
 * 这 16 枚此前不在生成面包里，链接期报 LNK2019：
 *   TaskDialogIndirect / TaskDialog / LoadImageA / ShellExecuteW /
 *   EnumChildWindows / RegOpenKeyExW / RegQueryValueExW / CreateActCtxW /
 *   ActivateActCtx / DeactivateActCtx / ReleaseActCtx / MessageBeep /
 *   CreateIconFromResource / CreateIconFromResourceEx /
 *   LookupIconIdFromDirectoryEx / GdipCreateHBITMAPFromBitmap
 * 工程里同一枚 Declare 有 x86/x64 两套声明（BSTR 与 intptr_t 之别），两种在
 * ABI 上都是"一个指针尺寸的槽"，所以这里统一 intptr_t（x86 装饰名 @字节数不变）。
 * ------------------------------------------------------------------ */
static void* vb6_di_ctd_proc(const wchar_t* dll, const char* name) {
    HMODULE m = GetModuleHandleW(dll);
    if (!m) m = LoadLibraryW(dll);
    return m ? (void*)GetProcAddress(m, name) : NULL;
}

intptr_t __stdcall vb6_di_TaskDialogIndirect(intptr_t cfg, intptr_t pnButton, intptr_t pnRadio, intptr_t pfVerify) {
    typedef HRESULT (WINAPI *fn_t)(const void*, int*, int*, BOOL*);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"comctl32.dll", "TaskDialogIndirect");
    if (!fn) return (intptr_t)0x80004001L;   /* E_NOTIMPL: comctl32 v5 没有这一枚 */
    return (intptr_t)fn((const void*)cfg, (int*)pnButton, (int*)pnRadio, (BOOL*)pfVerify);
}
intptr_t __stdcall vb6_di_TaskDialog(intptr_t hParent, intptr_t hInst, intptr_t title, intptr_t mainInstr,
                                     intptr_t content, intptr_t buttons, intptr_t icon, intptr_t pnButton) {
    typedef HRESULT (WINAPI *fn_t)(HWND, HINSTANCE, LPCWSTR, LPCWSTR, LPCWSTR, int, LPCWSTR, int*);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"comctl32.dll", "TaskDialog");
    if (!fn) return (intptr_t)0x80004001L;
    return (intptr_t)fn((HWND)hParent, (HINSTANCE)hInst, (LPCWSTR)title, (LPCWSTR)mainInstr,
                        (LPCWSTR)content, (int)buttons, (LPCWSTR)icon, (int*)pnButton);
}
intptr_t __stdcall vb6_di_LoadImageA(intptr_t hInst, intptr_t lpsz, intptr_t type,
                                     intptr_t cx, intptr_t cy, intptr_t flags) {
    typedef HANDLE (WINAPI *fn_t)(HINSTANCE, LPCSTR, UINT, int, int, UINT);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "LoadImageA");
    if (!fn) return 0;
    return (intptr_t)(uintptr_t)fn((HINSTANCE)hInst, (LPCSTR)lpsz, (UINT)type, (int)cx, (int)cy, (UINT)flags);
}
intptr_t __stdcall vb6_di_ShellExecuteW(intptr_t hWnd, intptr_t lpOperation, intptr_t lpFile,
                                        intptr_t lpParameters, intptr_t lpDirectory, intptr_t nShowCmd) {
    typedef HINSTANCE (WINAPI *fn_t)(HWND, LPCWSTR, LPCWSTR, LPCWSTR, LPCWSTR, INT);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"shell32.dll", "ShellExecuteW");
    if (!fn) return 0;
    return (intptr_t)(uintptr_t)fn((HWND)hWnd, (LPCWSTR)lpOperation, (LPCWSTR)lpFile,
                                   (LPCWSTR)lpParameters, (LPCWSTR)lpDirectory, (INT)nShowCmd);
}
intptr_t __stdcall vb6_di_EnumChildWindows(intptr_t hwndParent, intptr_t lpEnumFunc, intptr_t lParam) {
    typedef BOOL (WINAPI *fn_t)(HWND, WNDENUMPROC, LPARAM);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "EnumChildWindows");
    if (!fn) return 0;
    return (intptr_t)fn((HWND)hwndParent, (WNDENUMPROC)lpEnumFunc, (LPARAM)lParam);
}
intptr_t __stdcall vb6_di_RegOpenKeyExW(intptr_t hKey, intptr_t lpSubKey, intptr_t ulOptions,
                                        intptr_t samDesired, intptr_t phkResult) {
    typedef LONG (WINAPI *fn_t)(HKEY, LPCWSTR, DWORD, REGSAM, PHKEY);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"advapi32.dll", "RegOpenKeyExW");
    if (!fn) return (intptr_t)ERROR_PROC_NOT_FOUND;
    return (intptr_t)fn((HKEY)hKey, (LPCWSTR)lpSubKey, (DWORD)ulOptions, (REGSAM)samDesired, (PHKEY)phkResult);
}
intptr_t __stdcall vb6_di_RegQueryValueExW(intptr_t hKey, intptr_t lpValueName, intptr_t lpReserved,
                                           intptr_t lpType, intptr_t lpData, intptr_t lpcbData) {
    typedef LONG (WINAPI *fn_t)(HKEY, LPCWSTR, LPDWORD, LPDWORD, LPBYTE, LPDWORD);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"advapi32.dll", "RegQueryValueExW");
    if (!fn) return (intptr_t)ERROR_PROC_NOT_FOUND;
    return (intptr_t)fn((HKEY)hKey, (LPCWSTR)lpValueName, (LPDWORD)lpReserved, (LPDWORD)lpType,
                        (LPBYTE)lpData, (LPDWORD)lpcbData);
}
intptr_t __stdcall vb6_di_CreateActCtxW(intptr_t pActCtx) {
    typedef HANDLE (WINAPI *fn_t)(const void*);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"kernel32.dll", "CreateActCtxW");
    if (!fn) return (intptr_t)(uintptr_t)INVALID_HANDLE_VALUE;
    return (intptr_t)(uintptr_t)fn((const void*)pActCtx);
}
intptr_t __stdcall vb6_di_ActivateActCtx(intptr_t hActCtx, intptr_t lpCookie) {
    typedef BOOL (WINAPI *fn_t)(HANDLE, ULONG_PTR*);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"kernel32.dll", "ActivateActCtx");
    if (!fn) return 0;
    return (intptr_t)fn((HANDLE)hActCtx, (ULONG_PTR*)lpCookie);
}
intptr_t __stdcall vb6_di_DeactivateActCtx(intptr_t dwFlags, intptr_t lpCookie) {
    typedef BOOL (WINAPI *fn_t)(DWORD, ULONG_PTR);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"kernel32.dll", "DeactivateActCtx");
    if (!fn) return 0;
    return (intptr_t)fn((DWORD)dwFlags, (ULONG_PTR)lpCookie);
}
void __stdcall vb6_di_ReleaseActCtx(intptr_t hActCtx) {
    typedef void (WINAPI *fn_t)(HANDLE);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"kernel32.dll", "ReleaseActCtx");
    if (fn) fn((HANDLE)hActCtx);
}
intptr_t __stdcall vb6_di_MessageBeep(intptr_t wType) {
    typedef BOOL (WINAPI *fn_t)(UINT);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "MessageBeep");
    if (!fn) return 0;
    return (intptr_t)fn((UINT)wType);
}
intptr_t __stdcall vb6_di_CreateIconFromResourceEx(intptr_t presbits, intptr_t dwResSize, intptr_t fIcon,
                                                   intptr_t dwVer, intptr_t cxDesired, intptr_t cyDesired,
                                                   intptr_t Flags) {
    typedef HICON (WINAPI *fn_t)(PBYTE, DWORD, BOOL, DWORD, int, int, UINT);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "CreateIconFromResourceEx");
    if (!fn) return 0;
    return (intptr_t)(uintptr_t)fn((PBYTE)presbits, (DWORD)dwResSize, (BOOL)fIcon, (DWORD)dwVer,
                                   (int)cxDesired, (int)cyDesired, (UINT)Flags);
}
intptr_t __stdcall vb6_di_CreateIconFromResource(intptr_t presbits, intptr_t dwResSize, intptr_t fIcon, intptr_t dwVer) {
    typedef HICON (WINAPI *fn_t)(PBYTE, DWORD, BOOL, DWORD);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "CreateIconFromResource");
    if (!fn) return 0;
    return (intptr_t)(uintptr_t)fn((PBYTE)presbits, (DWORD)dwResSize, (BOOL)fIcon, (DWORD)dwVer);
}
intptr_t __stdcall vb6_di_LookupIconIdFromDirectoryEx(intptr_t presbits, intptr_t fIcon, intptr_t cxDesired,
                                                      intptr_t cyDesired, intptr_t Flags) {
    typedef int (WINAPI *fn_t)(PBYTE, BOOL, int, int, UINT);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"user32.dll", "LookupIconIdFromDirectoryEx");
    if (!fn) return 0;
    return (intptr_t)fn((PBYTE)presbits, (BOOL)fIcon, (int)cxDesired, (int)cyDesired, (UINT)Flags);
}
intptr_t __stdcall vb6_di_GdipCreateHBITMAPFromBitmap(intptr_t bitmap, intptr_t hbmReturn, intptr_t background) {
    typedef int (WINAPI *fn_t)(void*, HBITMAP*, DWORD);
    fn_t fn = (fn_t)vb6_di_ctd_proc(L"gdiplus.dll", "GdipCreateHBITMAPFromBitmap");
    if (!fn) return 2;   /* GdiplusNotInitialized 同档 */
    return (intptr_t)fn((void*)bitmap, (HBITMAP*)hbmReturn, (DWORD)background);
}
/* ---- vbman-demo ZipArchive\vbzip 暴露出的缺桩（2026-12-06 第407格附2） ----
 * 这五枚此前没有会话用到，生成器表里就没有；按 C3 本会话交出的原型逐字补。
 * 参数类型是调用方 ABI（ByVal Long → intptr_t / BSTR / int32_t*），转发用函数指针。 */
intptr_t __stdcall vb6_di_DeleteFileW(intptr_t lpFileName) {
    typedef BOOL (WINAPI* fn_t)(LPCWSTR);
    fn_t fn = (fn_t)DeleteFileW;
    return (intptr_t)fn((LPCWSTR)lpFileName);
}
intptr_t __stdcall vb6_di_OemToCharBuffA(void* lpszSrc, BSTR lpszDst, intptr_t cchDstLength) {
    typedef BOOL (WINAPI* fn_t)(LPCSTR, LPSTR, DWORD);
    fn_t fn = (fn_t)OemToCharBuffA;
    return (intptr_t)fn((LPCSTR)lpszSrc, (LPSTR)lpszDst, (DWORD)cchDstLength);
}
intptr_t __stdcall vb6_di_CommandLineToArgvW(intptr_t lpCmdLine, int32_t* pNumArgs) {
    typedef LPWSTR* (WINAPI* fn_t)(LPCWSTR, int*);
    fn_t fn = (fn_t)CommandLineToArgvW;
    return (intptr_t)fn((LPCWSTR)lpCmdLine, (int*)pNumArgs);
}
void __stdcall vb6_di_ExitProcess(intptr_t uExitCode) {
    ExitProcess((UINT)uExitCode);
}
intptr_t __stdcall vb6_di_WriteConsoleW(intptr_t hConsoleOutput, void* lpBuffer,
                                        intptr_t nNumberOfCharsToWrite,
                                        int32_t* lpNumberOfCharsWritten, intptr_t lpReserved) {
    typedef BOOL (WINAPI* fn_t)(HANDLE, const VOID*, DWORD, LPDWORD, LPVOID);
    fn_t fn = (fn_t)WriteConsoleW;
    return (intptr_t)fn((HANDLE)hConsoleOutput, lpBuffer, (DWORD)nNumberOfCharsToWrite,
                        (LPDWORD)lpNumberOfCharsWritten, (LPVOID)lpReserved);
}
/* 账 #305 第384刀: VB6 `Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA"
   (ByVal idHook&, ByVal lpfn&, ByVal hmod&, ByVal dwThreadId&) As Long` (CheckBoxCombo 的键盘/鼠标
   钩子)。C3 为这枚 Declare 生成的直接引用是 `extern intptr_t __stdcall vb6_di_SetWindowsHookExA
   (int32_t idHook, int32_t lpfn, int32_t hmod, int32_t dwThreadId)` + 一个 `vb6_lw_*` 转发器, 但当初
   冻结 DI 桩集的 canonical 生成 session 只声明过 W 变体 (生成族文件只有 vb6_di_SetWindowsHookExW)
   → A 无定义 → demo LNK2019。此为"canonical 全量语料 session 不含 build-gated demo"的漏网桩, 故补到
   手写档 vb6_di_stubs.c (生成器跳过此文件, 既不重复也不被覆盖)。
   签名**逐字对齐 C3 当前生成的原型**: 四枚 ByVal Long 形参 = int32_t (遵守 VB/TwinBASIC "Long 恒
   32 位"语义), 返回 = intptr_t (容纳 HHOOK)。
   ⚠ 约定注记: 旧 Fix 081e 把 Declare 里 `ByVal As Long`/`As Long` 返回值"自动加宽为 intptr_t"的约定
   已作废 (它违反 VBA7/TwinBASIC: 句柄/指针完整性应由源码显式 `As LongPtr` 获得, 而非在 Declare 边界
   暗中加宽 Long)。本桩不据加宽约定, 而是**照 C3 实际生成的原型签名**写, 保证 stdcall @N 与形参宽度
   逐位吻合; 若后续按新约定调整 C3 的 Declare→C 类型映射 (Long 恒 int32_t、LongPtr=intptr_t), 生成器
   会据新原型重出此桩, 手写档需同步。*/
intptr_t __stdcall vb6_di_SetWindowsHookExA(int32_t idHook, int32_t lpfn, int32_t hmod, int32_t dwThreadId) {
    return ((intptr_t (WINAPI *)(int, HOOKPROC, HINSTANCE, DWORD))SetWindowsHookExA)
           (idHook, (HOOKPROC)(UINT_PTR)lpfn, (HINSTANCE)(UINT_PTR)hmod, (DWORD)dwThreadId);
}

/* ================= VBA IDE 互操作 (EbMode) =================
 * 编译版 VB6 EXE 进程里没有加载 vba6.dll，`GetModuleHandleA("vba6")` 返回 0，
 * 于是 `GetProcAddress(GetModuleHandle("vba6"), "EbMode")` 也返回 0。
 * cSubclasser/Subclasser 一类 thunk 就是靠这个 0 走“无 IDE 保护”的正常路径；
 * 若此处伪造非零模块句柄 + EbMode 桩，thunk 会把 EbMode()==0 误判成“IDE 已停止”，
 * 在第一条消息上就自动还原 WndProc 并 VirtualFree 自身，Terminate 再 UnSubclass
 * 时访问已释放/被复用的 thunk 地址 → 关闭窗口 0xC0000005（见 b948）。
 * 真需要 IDE 判定的代码在编译版里本来就应当得到 0；保留 vb6_vba_EbMode 符号仅为
 * 兼容旧 manifest/夹具引用。 */
int __stdcall vb6_vba_EbMode(void) { return 0; }

/* 名字比较要同时吃 ANSI 与 Unicode 两种实参：VB6 的 Declare 走 A 版 API 时
 * ByVal String 交的是窄串，但同一条桩也可能被 Unicode 调用侧用到。 */
static int vb6_di_nameIs(const void* n, const char* want) {
    const unsigned char* b = (const unsigned char*)n;
    if (!b || !b[0]) return 0;
    if (b[1] == 0) {
        const wchar_t* w = (const wchar_t*)n;
        int i = 0;
        for (; want[i] && i < 63; i++) {
            wchar_t c = w[i];
            if (c == 0) return 0;
            if (c >= L'A' && c <= L'Z') c = (wchar_t)(c - L'A' + L'a');
            if (c != (wchar_t)want[i]) return 0;
        }
        return w[i] == 0;
    } else {
        int i = 0;
        for (; want[i] && i < 63; i++) {
            unsigned char c = b[i];
            if (c == 0) return 0;
            if (c >= 'A' && c <= 'Z') c = (unsigned char)(c - 'A' + 'a');
            if (c != (unsigned char)want[i]) return 0;
        }
        return b[i] == 0;
    }
}

static int vb6_di_isVbaModule(const void* n) {
    return vb6_di_nameIs(n, "vba6") || vb6_di_nameIs(n, "vba6.dll") ||
           vb6_di_nameIs(n, "vba5") || vb6_di_nameIs(n, "vba5.dll");
}

intptr_t __stdcall vb6_di_GetModuleHandleA(BSTR lpModuleName) {
    if (getenv("C3_GF_TRACE") && lpModuleName) {
        const unsigned char* b = (const unsigned char*)lpModuleName;
        fprintf(stderr, "[GMA] raw=%02x %02x %02x %02x %02x %02x %02x %02x\n",
                b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7]);
        fflush(stderr);
        if (vb6_di_isVbaModule(lpModuleName)) {
            fprintf(stderr, "[VBA] GetModuleHandleA(vba) -> real lookup (compiled exe: 0)\n");
            fflush(stderr);
        }
    }
    return ((intptr_t (WINAPI *)(BSTR))GetModuleHandleA)(lpModuleName);
}

/* GetProcAddress */
intptr_t __stdcall vb6_di_GetProcAddress(intptr_t hModule, BSTR lpProcName) {
    return ((intptr_t (WINAPI *)(intptr_t, BSTR))GetProcAddress)(hModule, lpProcName);
}

/* ---- Beta 1.3 VBDX9BAS / VBDX9.TLB 用到的 Declare 与 typelib [dllimport] ----
 * mouse_event / joyGet* 是普通 Declare (user32/winmm)，旧会话生成的桩族里没有这两组，
 * 这里按手写符号补齐 (gen_di_stubs.ps1 见本文件已有定义会跳过)。
 * D3DX 系列与 Direct3DCreate9 来自 VBDX9.TLB 的 TKIND_MODULE [dllimport] (d3d9.dll /
 * d3dx9_39.dll)。项目不链接 DirectX SDK 的 import lib，故按 DLL 名动态取地址转发。 */
#include <mmsystem.h>
#pragma comment(lib, "winmm.lib")

void __stdcall vb6_di_mouse_event(int32_t dwFlags, int32_t dx, int32_t dy,
                                  int32_t cButtons, int32_t dwExtraInfo) {
    ((void (WINAPI *)(DWORD, DWORD, DWORD, DWORD, ULONG_PTR))mouse_event)(
        (DWORD)dwFlags, (DWORD)dx, (DWORD)dy, (DWORD)cButtons, (ULONG_PTR)(intptr_t)dwExtraInfo);
}

intptr_t __stdcall vb6_di_joyGetNumDevs(void) {
    return ((intptr_t (WINAPI *)(void))joyGetNumDevs)();
}

intptr_t __stdcall vb6_di_joyGetPosEx(intptr_t uJoyID, void* pji) {
    return ((intptr_t (WINAPI *)(intptr_t, void*))joyGetPosEx)(uJoyID, pji);
}

static FARPROC vb6_di_d3dx_proc(const char* name) {
    static HMODULE mod = NULL;
    if (!mod) {
        static const char* const kDlls[] = {
            "d3dx9_39.dll", "d3dx9_43.dll", "d3dx9_42.dll", "d3dx9_41.dll",
            "d3dx9_40.dll", "d3dx9_38.dll", "d3dx9_36.dll", "d3dx9.dll"
        };
        for (size_t i = 0; i < sizeof(kDlls) / sizeof(kDlls[0]) && !mod; i++) {
            mod = LoadLibraryA(kDlls[i]);
        }
    }
    return mod ? GetProcAddress(mod, name) : NULL;
}

intptr_t __stdcall vb6_di_D3DXCreateFontW(void* p1, intptr_t p2, intptr_t p3, intptr_t p4,
                                          intptr_t p5, intptr_t p6, intptr_t p7, intptr_t p8,
                                          intptr_t p9, intptr_t p10, intptr_t p11, void* p12) {
    typedef intptr_t (WINAPI *Fn)(void*, intptr_t, intptr_t, intptr_t, intptr_t, intptr_t,
                                  intptr_t, intptr_t, intptr_t, intptr_t, intptr_t, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXCreateFontW");
    return fn ? fn(p1, p2, p3, p4, p5, p6, p7, p8, p9, p10, p11, p12) : (intptr_t)0x8876086C;
}

intptr_t __stdcall vb6_di_D3DXSaveSurfaceToFileW(intptr_t p1, intptr_t p2, void* p3,
                                                 void* p4, void* p5) {
    typedef intptr_t (WINAPI *Fn)(intptr_t, intptr_t, void*, void*, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXSaveSurfaceToFileW");
    return fn ? fn(p1, p2, p3, p4, p5) : (intptr_t)0x8876086C;
}

void* __stdcall vb6_di_Direct3DCreate9(intptr_t sdkVersion) {
    typedef void* (WINAPI *Fn)(intptr_t);
    static HMODULE mod = NULL;
    static Fn fn = NULL;
    if (!mod) mod = LoadLibraryA("d3d9.dll");
    if (!fn && mod) fn = (Fn)GetProcAddress(mod, "Direct3DCreate9");
    return fn ? fn(sdkVersion) : NULL;
}

intptr_t __stdcall vb6_di_D3DXCreateTexture(void* p1, intptr_t p2, intptr_t p3, intptr_t p4,
                                            intptr_t p5, intptr_t p6, intptr_t p7, void* p8) {
    typedef intptr_t (WINAPI *Fn)(void*, intptr_t, intptr_t, intptr_t, intptr_t, intptr_t,
                                  intptr_t, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXCreateTexture");
    return fn ? fn(p1, p2, p3, p4, p5, p6, p7, p8) : (intptr_t)0x8876086C;
}

intptr_t __stdcall vb6_di_D3DXCreateSprite(void* p1, void* p2) {
    typedef intptr_t (WINAPI *Fn)(void*, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXCreateSprite");
    return fn ? fn(p1, p2) : (intptr_t)0x8876086C;
}

void __stdcall vb6_di_D3DXMatrixTransformation2D(void* p1, void* p2, float p3, void* p4,
                                                 void* p5, float p6, void* p7) {
    typedef void (WINAPI *Fn)(void*, void*, float, void*, void*, float, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXMatrixTransformation2D");
    if (fn) fn(p1, p2, p3, p4, p5, p6, p7);
}

intptr_t __stdcall vb6_di_D3DXCreateLine(void* p1, void* p2) {
    typedef intptr_t (WINAPI *Fn)(void*, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXCreateLine");
    return fn ? fn(p1, p2) : (intptr_t)0x8876086C;
}

intptr_t __stdcall vb6_di_D3DXCreateTextureFromFileExW(
    void* p1, intptr_t p2, intptr_t p3, intptr_t p4, intptr_t p5, intptr_t p6,
    intptr_t p7, intptr_t p8, intptr_t p9, intptr_t p10, intptr_t p11,
    void* p12, void* p13, void* p14) {
    typedef intptr_t (WINAPI *Fn)(void*, intptr_t, intptr_t, intptr_t, intptr_t, intptr_t,
                                  intptr_t, intptr_t, intptr_t, intptr_t, intptr_t,
                                  void*, void*, void*);
    static Fn fn = NULL;
    if (!fn) fn = (Fn)vb6_di_d3dx_proc("D3DXCreateTextureFromFileExW");
    return fn ? fn(p1, p2, p3, p4, p5, p6, p7, p8, p9, p10, p11, p12, p13, p14)
              : (intptr_t)0x8876086C;
}

/* ---- Additional GDI/User32 Declare stubs used by APIBible ----
 * A-version String parameters are delivered by generated code as char* ANSI
 * buffers (vb6_BSTR_ToANSI_cap); keep the incoming pointer verbatim. */
intptr_t __stdcall vb6_di_SetWindowTextA(intptr_t hwnd, void* lpString) {
    return ((intptr_t (WINAPI *)(intptr_t, const char*))SetWindowTextA)(
        hwnd, (const char*)lpString);
}
intptr_t __stdcall vb6_di_GetWindowTextA(intptr_t hwnd, void* lpString, intptr_t cch) {
    return ((intptr_t (WINAPI *)(intptr_t, char*, int))GetWindowTextA)(
        hwnd, (char*)lpString, (int)cch);
}
intptr_t __stdcall vb6_di_FrameRect(intptr_t hDC, void* lpRect, intptr_t hBrush) {
    return ((intptr_t (WINAPI *)(intptr_t, const RECT*, intptr_t))FrameRect)(
        hDC, (const RECT*)lpRect, hBrush);
}
intptr_t __stdcall vb6_di_SetPixelV(intptr_t hDC, intptr_t X, intptr_t Y, intptr_t crColor) {
    return ((intptr_t (WINAPI *)(intptr_t, int, int, COLORREF))SetPixelV)(
        hDC, (int)X, (int)Y, (COLORREF)crColor);
}
intptr_t __stdcall vb6_di_CreatePolygonRgn(void* lpPoint, intptr_t nCount, intptr_t nPolyFillMode) {
    return ((intptr_t (WINAPI *)(const POINT*, int, int))CreatePolygonRgn)(
        (const POINT*)lpPoint, (int)nCount, (int)nPolyFillMode);
}
intptr_t __stdcall vb6_di_GetNearestColor(intptr_t hDC, intptr_t crColor) {
    return ((intptr_t (WINAPI *)(intptr_t, COLORREF))GetNearestColor)(
        hDC, (COLORREF)crColor);
}
intptr_t __stdcall vb6_di_SaveDC(intptr_t hDC) {
    return ((intptr_t (WINAPI *)(intptr_t))SaveDC)(hDC);
}
intptr_t __stdcall vb6_di_RestoreDC(intptr_t hDC, intptr_t nSavedDC) {
    return ((intptr_t (WINAPI *)(intptr_t, int))RestoreDC)(hDC, (int)nSavedDC);
}