// vb6rtl_misc.c - VB6 运行时库: 杂项家族：P18 补充函数（CCur/RGB/QBColor/FileDateTime/SendKeys/AppActivate/CDec/MidSet） + IIf/InputBox
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 954~1271 行
//   原第 2512~2567 行

#include "vb6rtl.h"
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <math.h>
#include <stdarg.h>
#include <wchar.h>
#include <wctype.h>
#include <time.h>
#ifdef _WIN32
#include <direct.h>
#include <io.h>
#include <oleauto.h>
#include <olectl.h>
#include <windows.h>
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// P18: Missing RTL functions (CCur/RGB/QBColor/FileDateTime/FileLen/SendKeys/AppActivate)
// ============================================================

// Fix 126: CCur 返回 Currency 的**值** (生成代码里 Currency 按 double 承载, 与 Date
// 一致), 保留 4 位小数精度。放大整数 (值×10000) 只出现在 VT_CY 变体的 cyVal 里。
//
// 账 #305 §11.159 (第一百七十六刀): **不要两次舍入**。改前是
//   `round(v * 10000.0) / 10000.0`
// 乘积本身先被舍进 double —— 探针 `.temp/k176/p1` 实测 `3.00005 * 10000.0`
// 正好落在 30000.5 上, round 再往上抬 ⇒ 3.0001; 真 VB6 交 3.0000 (A5)。
// 同一个病在 A8/A10/A12/A13 上各偏一个单位, 而 A7 (真值本来就在半分之上的)
// 两边相同 —— 所以这不是「取整方向变了一半」, 而是**舍的是乘积而不是原值**。
//
// 改法 = 拆开缩放 (整数部分精确×10000 + 小数部分唯一一次 round)，主人是
// vb6rtl_base.h 的 vb6_CurrencyScale —— 这里只负责把定标整数除回去。
#ifdef vb6_CCur
#undef vb6_CCur   // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭
#endif
double vb6_CCur(double v) {
    if (!isfinite(v)) return v;
    // §11.165 (第一百八十二刀): 越界报 Err 6 (真机 P188 的 O2/O3)。
    // 未装 On Error 时直接投向调用方；`On Error Resume Next` 下 vb6_RaiseError
    // 提前返回，本函数给饱和值 —— “目标保持原值”那半句做不到（同一个已知取舍：
    // 本项目 vb6_ChkXxx 一族都只能检查不能阻止存值，见 vb6rtl_conv.c 头的口径 (2)）。
    if (vb6_CurrencyOverflows(v)) {
        vb6_RaiseError(6, vb6_BSTR_FromStr(L"Overflow"));
    }
    // 账 #305 §11.296: 回换走 vb6_CurrencyUnscale (旧的 / 10000.0 在 ≥ 9.0e11 时丢第 4 位小数)。
    return vb6_CurrencyUnscale(vb6_CurrencyScale(v));
}

long vb6_RGB(int32_t r, int32_t g, int32_t b) {
    /* RGB: combine red/green/blue into OLE color */
    if (r < 0) r = 0; if (r > 255) r = 255;
    if (g < 0) g = 0; if (g > 255) g = 255;
    if (b < 0) b = 0; if (b > 255) b = 255;
    return (long)(r | (g << 8) | (b << 16));
}

long vb6_QBColor(int32_t n) {
    /* QBColor: return RGB for 16 QB colors (0-15) */
    static const long qbc[16] = {
        0x000000, 0x800000, 0x008000, 0x808000,
        0x000080, 0x800080, 0x008080, 0xC0C0C0,
        0x808080, 0xFF0000, 0x00FF00, 0xFFFF00,
        0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF
    };
    if (n >= 0 && n < 16) return qbc[n];
    return 0;
}

double vb6_FileDateTime(BSTR path) {
    /* FileDateTime: return VB6 date serial for file modification time */
    if (!path) return 0.0;
    WIN32_FILE_ATTRIBUTE_DATA fad;
    if (!GetFileAttributesExW(path, GetFileExInfoStandard, &fad)) return 0.0;
    /* Convert FILETIME to VB6 date serial */
    SYSTEMTIME st;
    FileTimeToSystemTime(&fad.ftLastWriteTime, &st);
    /* Build date: days since 1899-12-30 */
    struct tm t = {0};
    t.tm_year = st.wYear - 1900;
    t.tm_mon = st.wMonth - 1;
    t.tm_mday = st.wDay;
    t.tm_hour = st.wHour;
    t.tm_min = st.wMinute;
    t.tm_sec = st.wSecond;
    t.tm_isdst = -1;
    /* VB6 serial = days from 1899-12-30 + time fraction */
    /* 1899-12-30 is day -1, 1900-01-01 is day 2 in VB6 serial system */
    /* Use difftime from 1899-12-30 00:00:00 */
    struct tm epoch = {0};
    epoch.tm_year = -1;  /* 1899 */
    epoch.tm_mon = 11;   /* December */
    epoch.tm_mday = 30;
    double secs = difftime(mktime(&t), mktime(&epoch));
    return secs / 86400.0;
}

int32_t vb6_FileLen(BSTR path) {
    /* FileLen: return file size in bytes */
    if (!path) return 0;
    WIN32_FILE_ATTRIBUTE_DATA fad;
    if (!GetFileAttributesExW(path, GetFileExInfoStandard, &fad)) return 0;
    ULARGE_INTEGER size;
    size.LowPart = fad.nFileSizeLow;
    size.HighPart = fad.nFileSizeHigh;
    return (int32_t)size.QuadPart;  /* Truncate to Long for VB6 compatibility */
}
// P21-11: GetAttr — return file attributes
int32_t vb6_GetAttr(BSTR pathname) {
    if (!pathname) return 0;
    DWORD attrs = GetFileAttributesW(pathname);
    if (attrs == INVALID_FILE_ATTRIBUTES) return 0;
    return (int32_t)attrs;
}

// P21-12: SetAttr — set file attributes
void vb6_SetAttr(BSTR pathname, int32_t attributes) {
    if (!pathname) return;
    SetFileAttributesW(pathname, (DWORD)attributes);
}


/* Helper: send a single virtual key press+release */
static void vb6_SendKeyVk(WORD vk) {
    INPUT inputs[2] = {0};
    inputs[0].type = INPUT_KEYBOARD;
    inputs[0].ki.wVk = vk;
    inputs[1].type = INPUT_KEYBOARD;
    inputs[1].ki.wVk = vk;
    inputs[1].ki.dwFlags = KEYEVENTF_KEYUP;
    SendInput(2, inputs, sizeof(INPUT));
}

/* Helper: lookup VB6 SendKeys special key name to VK code */
static WORD vb6_SendKeysLookup(const wchar_t* name, size_t len) {
    /* F1-F24 */
    if ((len == 2 || len == 3) && (name[0]|0x20) == L'f') {
        int fnum = 0;
        for (size_t i = 1; i < len; i++) {
            if (name[i] >= L'0' && name[i] <= L'9') fnum = fnum * 10 + (name[i] - L'0');
            else { fnum = 0; break; }
        }
        if (fnum >= 1 && fnum <= 24) return (WORD)(VK_F1 + fnum - 1);
    }
    if (len == 3 && _wcsnicmp(name, L"TAB", 3) == 0) return VK_TAB;
    if (len == 5 && _wcsnicmp(name, L"ENTER", 5) == 0) return VK_RETURN;
    if (len == 3 && _wcsnicmp(name, L"ESC", 3) == 0) return VK_ESCAPE;
    if (len == 4 && _wcsnicmp(name, L"BACK", 4) == 0) return VK_BACK;
    if (len == 3 && _wcsnicmp(name, L"DEL", 3) == 0) return VK_DELETE;
    if (len == 6 && _wcsnicmp(name, L"DELETE", 6) == 0) return VK_DELETE;
    if (len == 3 && _wcsnicmp(name, L"INS", 3) == 0) return VK_INSERT;
    if (len == 4 && _wcsnicmp(name, L"HOME", 4) == 0) return VK_HOME;
    if (len == 3 && _wcsnicmp(name, L"END", 3) == 0) return VK_END;
    if (len == 4 && _wcsnicmp(name, L"PGUP", 4) == 0) return VK_PRIOR;
    if (len == 4 && _wcsnicmp(name, L"PGDN", 4) == 0) return VK_NEXT;
    if (len == 2 && _wcsnicmp(name, L"UP", 2) == 0) return VK_UP;
    if (len == 4 && _wcsnicmp(name, L"DOWN", 4) == 0) return VK_DOWN;
    if (len == 4 && _wcsnicmp(name, L"LEFT", 4) == 0) return VK_LEFT;
    if (len == 5 && _wcsnicmp(name, L"RIGHT", 5) == 0) return VK_RIGHT;
    if (len == 8 && _wcsnicmp(name, L"CAPSLOCK", 8) == 0) return VK_CAPITAL;
    if (len == 7 && _wcsnicmp(name, L"NUMLOCK", 7) == 0) return VK_NUMLOCK;
    if (len == 10 && _wcsnicmp(name, L"SCROLLLOCK", 10) == 0) return VK_SCROLL;
    if (len == 5 && _wcsnicmp(name, L"BREAK", 5) == 0) return VK_CANCEL;
    if (len == 4 && _wcsnicmp(name, L"HELP", 4) == 0) return VK_HELP;
    if (len == 6 && _wcsnicmp(name, L"PRTSC", 5) == 0) return VK_SNAPSHOT;
    if (len == 11 && _wcsnicmp(name, L"PRINTSCREEN", 11) == 0) return VK_SNAPSHOT;
    if (len == 5 && _wcsnicmp(name, L"SPACE", 5) == 0) return VK_SPACE;
    if (len == 8 && _wcsnicmp(name, L"BACKSPACE", 9) == 0) return VK_BACK;
    if (len == 8 && _wcsnicmp(name, L"CLEAR", 5) == 0) return VK_CLEAR;
    return 0;
}

void vb6_SendKeys(BSTR keys, int32_t wait) {
    /* SendKeys: supports single chars, {ENTER}/{TAB}/{ESC}/{F1}-{F24} etc., +^% modifiers */
    (void)wait;
    if (!keys) return;
    size_t len = vb6_BSTR_Len(keys);
    size_t i = 0;
    while (i < len) {
        int modShift = 0, modCtrl = 0, modAlt = 0;
        while (i < len && (keys[i] == L'+' || keys[i] == L'^' || keys[i] == L'%')) {
            if (keys[i] == L'+') modShift = 1;
            else if (keys[i] == L'^') modCtrl = 1;
            else if (keys[i] == L'%') modAlt = 1;
            i++;
        }
        if (i >= len) break;
        WORD vk = 0;
        int isUnicode = 0;
        wchar_t ch = 0;
        if (keys[i] == L'{') {
            size_t start = i + 1;
            size_t end = start;
            while (end < len && keys[end] != L'}') end++;
            if (end < len) {
                size_t klen = end - start;
                if (klen == 1 && keys[start] == L'~') {
                    vk = VK_RETURN;
                } else {
                    vk = vb6_SendKeysLookup(&keys[start], klen);
                }
            }
            i = end + 1;
        } else {
            isUnicode = 1;
            ch = keys[i];
            i++;
        }
        /* Press modifier keys */
        if (modShift) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_SHIFT; SendInput(1, &mi, sizeof(INPUT)); }
        if (modCtrl) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_CONTROL; SendInput(1, &mi, sizeof(INPUT)); }
        if (modAlt) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_MENU; SendInput(1, &mi, sizeof(INPUT)); }
        if (isUnicode) {
            INPUT inputs[2] = {0};
            inputs[0].type = INPUT_KEYBOARD;
            inputs[0].ki.wScan = ch;
            inputs[0].ki.dwFlags = KEYEVENTF_UNICODE;
            inputs[1].type = INPUT_KEYBOARD;
            inputs[1].ki.wScan = ch;
            inputs[1].ki.dwFlags = KEYEVENTF_UNICODE | KEYEVENTF_KEYUP;
            SendInput(2, inputs, sizeof(INPUT));
        } else if (vk) {
            vb6_SendKeyVk(vk);
        }
        /* Release modifier keys */
        if (modAlt) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_MENU; mi.ki.dwFlags = KEYEVENTF_KEYUP; SendInput(1, &mi, sizeof(INPUT)); }
        if (modCtrl) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_CONTROL; mi.ki.dwFlags = KEYEVENTF_KEYUP; SendInput(1, &mi, sizeof(INPUT)); }
        if (modShift) { INPUT mi = {0}; mi.type = INPUT_KEYBOARD; mi.ki.wVk = VK_SHIFT; mi.ki.dwFlags = KEYEVENTF_KEYUP; SendInput(1, &mi, sizeof(INPUT)); }
    }
}

/* AppActivate EnumWindows callback context */
typedef struct { DWORD pid; HWND result; } vb6_AppActivateCtx;
static BOOL CALLBACK vb6_AppActivateEnumProc(HWND hwnd, LPARAM lParam) {
    vb6_AppActivateCtx* ctx = (vb6_AppActivateCtx*)lParam;
    DWORD winPid = 0;
    GetWindowThreadProcessId(hwnd, &winPid);
    if (winPid == ctx->pid && IsWindowVisible(hwnd) && GetParent(hwnd) == NULL) {
        ctx->result = hwnd;
        return FALSE;
    }
    return TRUE;
}
void vb6_AppActivate(BSTR title, int32_t wait) {
    /* AppActivate: activate window by title or processID */
    (void)wait;
    if (!title) return;
    
    /* Check if title is a numeric processID (pure digits) */
    int32_t isPid = 1;
    int32_t pidVal = 0;
    size_t tLen = vb6_BSTR_Len(title);
    if (tLen == 0) return;
    for (size_t i = 0; i < tLen; i++) {
        if (title[i] >= L'0' && title[i] <= L'9') {
            pidVal = pidVal * 10 + (title[i] - L'0');
        } else {
            isPid = 0;
            break;
        }
    }
    
    if (isPid && pidVal > 0) {
        vb6_AppActivateCtx ctx = { (DWORD)pidVal, NULL };
        EnumWindows(vb6_AppActivateEnumProc, (LPARAM)&ctx);
        if (ctx.result) SetForegroundWindow(ctx.result);
    } else {
        HWND hwnd = FindWindowW(NULL, title);
        if (hwnd) SetForegroundWindow(hwnd);
    }
}

void vb6_AppActivateByPid(int32_t pid, int32_t wait) {
    /* AppActivate by processID */
    (void)wait;
    if (pid <= 0) return;
    vb6_AppActivateCtx ctx = { (DWORD)pid, NULL };
    EnumWindows(vb6_AppActivateEnumProc, (LPARAM)&ctx);
    if (ctx.result) SetForegroundWindow(ctx.result);
}
vb6_VARIANT vb6_CDec(vb6_VARIANT v) {
    /* P20-07: CDec - convert to Decimal (VT_DECIMAL=14) */
    vb6_VARIANT result;
    memset(&result, 0, sizeof(result));
    result.vt = vb6_vtDecimal;
#ifndef _WIN64
    /* Fix <vbeclipse> rev11: x86 的 union 只 8 字节 (对齐 OLE VARIANT), DECIMAL
     * 以指针形式存放; 释放由 vb6_VariantClear 负责。 */
    result.pdecVal = (DECIMAL*)CoTaskMemAlloc(sizeof(DECIMAL));
    if (!result.pdecVal) return vb6_VariantEmpty();
    memset(result.pdecVal, 0, sizeof(DECIMAL));
#endif
    switch (v.vt) {
        case vb6_vtInteger: case vb6_vtLong: case vb6_vtByte: {
            int32_t ival = (v.vt == vb6_vtInteger) ? v.iVal : (v.vt == vb6_vtByte) ? (int32_t)v.bVal : v.lVal;
            vb6_VARIANT_DECVAL(result).Lo32 = (uint32_t)(ival < 0 ? -ival : ival);
            vb6_VARIANT_DECVAL(result).Mid32 = 0;
            vb6_VARIANT_DECVAL(result).Hi32 = 0;
            vb6_VARIANT_DECVAL(result).scale = 0;
            vb6_VARIANT_DECVAL(result).sign = (ival < 0) ? 0x80 : 0;
            break;
        }
        /* ai/032 §6.6: 64 位整数与无符号两档按整数进 DECIMAL (以前整段落 default → 0)。
         * 负数取绝对值用补码技巧 (INT64_MIN 的 -i64 是 UB)。 */
        case (vb6_vartype)VT_I8:
        /* ai/032 §6.9: 小整型两档也走这条(8/16 位, 直接扩宽即可, 位模式不截断)。 */
        case (vb6_vartype)VT_I1:
        case (vb6_vartype)VT_UI2:
        case (vb6_vartype)VT_UI4:
        case (vb6_vartype)VT_UI8: {
            uint64_t mag; int neg = 0;
            if (v.vt == (vb6_vartype)VT_UI4)      { mag = (uint64_t)v.ulVal; }
            else if (v.vt == (vb6_vartype)VT_UI8) { mag = v.ullVal; }
            else if (v.vt == (vb6_vartype)VT_I1)  { int64_t s8 = (int64_t)v.sbVal; neg = (s8 < 0); mag = neg ? ~(uint64_t)s8 + 1u : (uint64_t)s8; }
            else if (v.vt == (vb6_vartype)VT_UI2) { mag = (uint64_t)v.usVal; }
            else { int64_t i64 = v.llVal; neg = (i64 < 0); mag = neg ? ~(uint64_t)i64 + 1u : (uint64_t)i64; }
            vb6_VARIANT_DECVAL(result).Lo32  = (uint32_t)(mag & 0xFFFFFFFF);
            vb6_VARIANT_DECVAL(result).Mid32 = (uint32_t)((mag >> 32) & 0xFFFFFFFF);
            vb6_VARIANT_DECVAL(result).Hi32  = 0;
            vb6_VARIANT_DECVAL(result).scale = 0;
            vb6_VARIANT_DECVAL(result).sign  = neg ? 0x80 : 0;
            break;
        }
        case vb6_vtSingle: case vb6_vtDouble: case vb6_vtCurrency: {
            double dval = (v.vt == vb6_vtSingle) ? (double)v.fltVal :
                          (v.vt == vb6_vtCurrency) ? vb6_CurrencyUnscale(v.cyVal) : v.dblVal;
            DECIMAL winDec;
            if (VarDecFromR8(dval, &winDec) == S_OK) {
                memcpy(&vb6_VARIANT_DECVAL(result), &winDec, sizeof(winDec));
            } else {
                int64_t i64 = (int64_t)dval;
                vb6_VARIANT_DECVAL(result).Lo32 = (uint32_t)(i64 & 0xFFFFFFFF);
                vb6_VARIANT_DECVAL(result).Mid32 = (uint32_t)((i64 >> 32) & 0xFFFFFFFF);
                vb6_VARIANT_DECVAL(result).Hi32 = 0;
                vb6_VARIANT_DECVAL(result).scale = 0;
                vb6_VARIANT_DECVAL(result).sign = (dval < 0) ? 0x80 : 0;
            }
            break;
        }
        case vb6_vtBSTR: {
            DECIMAL winDec;
            if (v.bstrVal && VarDecFromStr(v.bstrVal, LOCALE_USER_DEFAULT, 0, &winDec) == S_OK) {
                memcpy(&vb6_VARIANT_DECVAL(result), &winDec, sizeof(winDec));
            }
            break;
        }
        case vb6_vtDecimal: {
#ifndef _WIN64
            if (result.pdecVal) { CoTaskMemFree(result.pdecVal); result.pdecVal = NULL; }
#endif
            result = v;
            break;
        }
        default: {
#ifndef _WIN64
            if (result.pdecVal) { CoTaskMemFree(result.pdecVal); result.pdecVal = NULL; }
#endif
            break;
        }
    }
    /* 账 #305 §B142(第三十五刀): 标签在这里统一补，不再散在各臂里。浮点臂走的是 `VarDecFromR8`，
     * 它给的那枚 wReserved 是 0，以前没人管 ⇒ x64 上 `CStr(CDec(2.5))` 交空串、`CDbl` 交 0；
     * 两个手填臂那两行因此撤掉：凡是本函数交回的 Decimal，标签只能在这里决定一次。 */
    vb6_DecSetTag(result);
    return result;
}

/* §11.230 (第二百四十八刀): Mid$ 语句的边角按真机 P359 收口。
 * 真机读数（P359，Err 逐格记）：
 *   M1  Mid("",1)=""      ⇒ 5，目标不变      | 零长串目标一律 5（M2/M3/M14 同）
 *   M4  Mid("abc",2)=""   ⇒ 0，"abc"        | 缺省长度 + 空替换 = 不动作
 *   M5  Mid("abc",2,0)="z"⇒ 0，"abc"        | **显式长度 0 = 不动作、不报错**
 *   M6  Mid("abc",0)="z"  ⇒ 5              | start < 1
 *   M7  Mid("abc",5)="z"  ⇒ 5              | start > Len(s)
 *   M8  Mid("abc",4)=""   ⇒ 5              | start = Len+1 也是 5（与替换串长无关）
 *   M11 Mid("abc",-1)="z" ⇒ 5
 *   M12 Mid("abc",2,-1)="z"⇒ 5             | **负长度 = 5 且不动作**
 *   M10 Mid("abc",2,5)="z"⇒ "azc"          | 长度向剩余字符夹紧（不改长度）
 * 返回值：0 = 已处理（含无动作），非 0 = 报错号（已 vb6_RaiseError，Resume Next 下返回
 * 时调用方不能再写回目标 —— 真机的目标保持原值）。
 * hasLen 区分「省略长度」与「显式长度 0」：早期用 len=0 兼表两者，M5 因此 错。 */
int32_t vb6_MidSet(BSTR* target, int32_t start, int32_t len, int32_t hasLen, BSTR replacement) {
    if (!target) return 0;
    int32_t tLen = (*target) ? vb6_BSTR_Len(*target) : 0;
    /* 零长串目标：无论起点/长度/替换串如何都是 5 */
    if (tLen == 0) {
        vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return 5;
    }
    if (start < 1 || start > tLen) {
        vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return 5;
    }
    if (hasLen && len < 0) {
        vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return 5;
    }
    /* 显式长度 0：不动作，也不报错（真机 M5） */
    if (hasLen && len == 0) return 0;
    int32_t rLen = replacement ? vb6_BSTR_Len(replacement) : 0;
    /* 省略长度：按替换串长（到末尾夹紧） */
    if (!hasLen) len = rLen;
    /* Clamp to available characters */
    int32_t avail = tLen - start + 1;
    if (len > avail) len = avail;
    if (len > rLen) len = rLen;
    if (len <= 0) return 0;
    /* Build new string: prefix + replacement[0..len-1] + suffix */
    int32_t newLen = tLen;  /* Mid$ doesn't change length, only replaces in-place */
    BSTR result = SysAllocStringLen(NULL, newLen);
    if (!result) return;
    /* Copy prefix (before start) */
    if (start > 1) memcpy(result, *target, (start - 1) * sizeof(wchar_t));
    /* Copy replacement */
    if (replacement && len > 0) memcpy(result + start - 1, replacement, len * sizeof(wchar_t));
    /* Copy suffix (after start+len-1) */
    int32_t afterStart = start - 1 + len;
    if (afterStart < tLen) memcpy(result + afterStart, *target + afterStart, (tLen - afterStart) * sizeof(wchar_t));
    result[newLen] = L'\0';
    /* Replace target */
    SysFreeString(*target);
    *target = result;
    return 0;
}

/* §11.230: Variant 目标那一档 —— 真机 M13 `Mid(Null,1)="z"` ⇒ **94**（目标仍是 Null）；
 * M14 `v = ""` ⇒ 5，v 仍是 ""。字符串档在 M1..M12 已收口，这里只负责
 * 1) Null 先报 94；2) 拿一份工作拷贝去改，成功了才写回（失败时目标原值不动）。 */
void vb6_MidSetV(vb6_VARIANT* target, int32_t start, int32_t len, int32_t hasLen, BSTR replacement) {
    if (!target) return;
    if (target->vt == VT_NULL) {
        vb6_RaiseError(94, vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;
    }
    /* §11.231 (第二百四十九刀): 真机 F5 —— Variant **Empty** 目标报 5 之后，槽里变成
     * `""`（vt=8, IsEmpty=False）：VB6 把 Empty 当串读时已经物化成空串，报错不改这一点。
     * 物化必须放在**调用 vb6_MidSet 之前** —— 它会 vb6_RaiseError，Resume Next 下是 longjmp，
     * 报错后的代码根本跑不到（本刀第一版就是这么漏的）。对照 M14 `v = ""` 报 5 后仍是 `""`。 */
    if (target->vt == VT_EMPTY) {
        vb6_VariantClear(target);
        *target = vb6_VariantString(vb6_BSTR_FromStr(L""));
    }
    BSTR work = vb6_VariantToString(*target);   /* vb6_CStr: 新 BSTR, 归本函数 */
    if (!work) work = vb6_BSTR_FromStr(L"");
    if (vb6_MidSet(&work, start, len, hasLen, replacement) != 0) {
        vb6_BSTR_Free(work);
        return;                                  /* 报错已发生: 目标保持原值（Empty 已物化） */
    }
    vb6_VariantClear(target);
    *target = vb6_VariantString(work);            /* 直接接管 work */
}

// ============================================================
// P14.2.4: IIf / InputBox
// ============================================================

/* IIf: VB6内联条件函数 - 通过函数调用确保两个分支都求值(C函数参数求值顺序不影响"都求值")
 * VB6 IIf 不短路，两个分支都必须计算，然后按条件选一个
 * 通过函数调用而非C三元运算符实现，保证VB6语义正确 */
BSTR vb6_IIfBSTR(int32_t cond, BSTR truepart, BSTR falsepart) {
    BSTR result = cond ? truepart : falsepart;
    /* 释放未被选中的分支(防止BSTR泄漏) */
    if (cond) { vb6_BSTR_Free(falsepart); }
    else      { vb6_BSTR_Free(truepart); }
    return result;
}
int32_t vb6_IIfLong(int32_t cond, int32_t truepart, int32_t falsepart) {
    (void)falsepart;
    return cond ? truepart : falsepart;
}
double vb6_IIfDouble(int32_t cond, double truepart, double falsepart) {
    (void)falsepart;
    return cond ? truepart : falsepart;
}
vb6_VARIANT vb6_IIfVariant(int32_t cond, vb6_VARIANT truepart, vb6_VARIANT falsepart) {
    if (cond) { vb6_VariantClear(&falsepart); return truepart; }
    else      { vb6_VariantClear(&truepart);  return falsepart; }
}

/* ============================================================
 * Fix 161: 控制台输入原语 (stdin 侧的多语言/多来源正确处理)
 *
 * 背景 —— 输出侧 vb6_ConWriteHandle 早已按"控制台 vs 管道"分流:
 *   控制台 → WriteConsoleW (宽字符直通, 与 chcp 无关)
 *   管道   → 按 GetConsoleOutputCP() 转字节
 * 输入侧此前只有 vb6_InputBox 的裸 fgetws(stdin): CRT 一律按 UTF-16 解析,
 * 于是**管道/重定向输入的字节被当 UTF-16 码元拼接** ⇒ ASCII 'AB'(0x41,0x42)
 * 读成 U+4241, GBK/UTF-8 中文同样全错。这不是"显示乱码", 是真读错。
 *
 * 本组函数把输出侧同一判据 (GetConsoleMode) 用到 stdin:
 *   真控制台 → ReadConsoleW   (键盘本就是 UTF-16)
 *   管道/重定向 → ReadFile 拿字节 → MultiByteToWideChar(GetConsoleCP() ?: ACP)
 *                装不下 (如 437 要读中文) 退回 UTF-8
 * 与输出侧口径对称。
 * ============================================================ */

/* 判别 stdin 是否为真控制台 (键盘)。返回 1=控制台, 0=管道/重定向/无效。 */
int32_t vb6_ConInputIsConsole(void) {
#ifdef _WIN32
    DWORD mode = 0;
    HANDLE h = GetStdHandle(STD_INPUT_HANDLE);
    if (h == NULL || h == INVALID_HANDLE_VALUE) return 0;
    return GetConsoleMode(h, &mode) ? 1 : 0;
#else
    return isatty(0) ? 1 : 0;
#endif
}

/* 从 stdin 读一行: 返回不含行尾符的 BSTR; EOF 且无内容时返回空 BSTR。
 * 控制台与管道两条路径都收敛到"宽字符结果"。 */
BSTR vb6_ConReadLine(void) {
#ifdef _WIN32
    HANDLE hIn = GetStdHandle(STD_INPUT_HANDLE);
    DWORD mode = 0;
    if (hIn == NULL || hIn == INVALID_HANDLE_VALUE) return vb6_BSTR_Empty();

    /* 可增长宽字符缓冲 (动态拼接, 覆盖长行) */
    size_t cap = 128, len = 0;
    wchar_t* out = (wchar_t*)malloc(cap * sizeof(wchar_t));
    if (!out) return vb6_BSTR_Empty();

    if (GetConsoleMode(hIn, &mode)) {
        /* ---- 真控制台: 键盘输入本就是 UTF-16 码元 ---- */
        for (;;) {
            wchar_t wc = 0;
            DWORD got = 0;
            if (!ReadConsoleW(hIn, &wc, 1, &got, NULL) || got == 0) break; /* EOF */
            if (wc == L'\n' || wc == L'\r') break;                        /* 行尾 */
            if (len + 1 >= cap) {
                cap *= 2;
                wchar_t* nb = (wchar_t*)realloc(out, cap * sizeof(wchar_t));
                if (!nb) break;
                out = nb;
            }
            out[len++] = wc;
        }
    } else {
        /* ---- 管道/重定向: 字节流, 按控制台输入代码页解码 ----
         * 逐块读入原始字节, 行尾 LF 结束; 最后整体转宽字符 (避免多字节
         * 序列被块边界切断)。 */
        size_t bcap = 256, blen = 0;
        char* bytes = (char*)malloc(bcap);
        if (!bytes) { free(out); return vb6_BSTR_Empty(); }
        for (;;) {
            char c = 0;
            DWORD got = 0;
            if (!ReadFile(hIn, &c, 1, &got, NULL) || got == 0) break; /* EOF */
            if (c == '\n') break;
            if (c == '\r') continue;                                   /* 兼容 CRLF */
            if (blen + 1 >= bcap) {
                bcap *= 2;
                char* nb = (char*)realloc(bytes, bcap);
                if (!nb) break;
                bytes = nb;
            }
            bytes[blen++] = c;
        }
        if (blen > 0) {
            UINT cp = GetConsoleCP();
            int need;
            if (!cp) cp = GetACP();
            need = MultiByteToWideChar(cp, 0, bytes, (int)blen, NULL, 0);
            if (need <= 0) {
                /* 代码页装不下 → 退 UTF-8, 不丢字 */
                cp = CP_UTF8;
                need = MultiByteToWideChar(cp, 0, bytes, (int)blen, NULL, 0);
            }
            if (need > 0) {
                if ((size_t)need + 1 > cap) {
                    cap = (size_t)need + 1;
                    wchar_t* nb = (wchar_t*)realloc(out, cap * sizeof(wchar_t));
                    if (nb) out = nb; else need = 0;
                }
                if (need > 0) {
                    MultiByteToWideChar(cp, 0, bytes, (int)blen, out, need);
                    len = (size_t)need;
                }
            }
        }
        free(bytes);
    }

    out[len] = L'\0';
    BSTR result = vb6_BSTR_FromStr(out);
    free(out);
    return result;
#else
    /* 非 Windows: CRT 窄字节 + 按 locale, 走 fgetws 亦可; 保持简单 */
    wchar_t buf[1024];
    if (fgetws(buf, 1024, stdin)) {
        int32_t l = (int32_t)wcslen(buf);
        while (l > 0 && (buf[l-1] == L'\n' || buf[l-1] == L'\r')) buf[--l] = L'\0';
        return vb6_BSTR_FromStr(buf);
    }
    return vb6_BSTR_Empty();
#endif
}

/* 从 stdin 读一个字符 (键盘/管道同一路径, 取首字符)。EOF 返回空 BSTR。 */
BSTR vb6_ConReadKey(void) {
    BSTR line = vb6_ConReadLine();
    BSTR result;
    if (!line || vb6_BSTR_Len(line) == 0) {
        if (line) vb6_BSTR_Free(line);
        return vb6_BSTR_Empty();
    }
    /* 取首个字符 (宽字符安全的左截断) */
    result = vb6_Left(line, 1);
    vb6_BSTR_Free(line);
    return result;
}

/* ============================================================
 * Fix 161: Console 对象 (对齐 twinBASIC)
 *   Console.WriteLine / Console.Write  → 输出 (复用 vb6_ConWriteOutW)
 *   Console.ReadLine / .ReadKey / .Read → 输入 (复用 vb6_ConReadLine/ConReadKey)
 * 输出走控制台/管道分流 (WriteConsoleW vs 代码页字节), 输入同理 (ReadConsoleW
 * vs ReadFile+代码页), 与 DEB.PRINT / InputBox 同一口径, 中文不乱。
 * ============================================================ */

void vb6_Console_Write(BSTR s) {
    if (s) vb6_ConWriteOutW((const wchar_t*)s, (int)vb6_BSTR_Len(s));
}

void vb6_Console_WriteLine(BSTR s) {
    if (s) vb6_ConWriteOutW((const wchar_t*)s, (int)vb6_BSTR_Len(s));
    vb6_ConWriteOutW(L"\r\n", 2);
}

BSTR vb6_Console_ReadLine(void) {
    return vb6_ConReadLine();
}

BSTR vb6_Console_ReadKey(void) {
    return vb6_ConReadKey();
}

/* InputBox: VB6 语义 = 真·GUI 模态对话框。
 *
 * 账 #305 第395刀: 此前是"输出 prompt + 从 stdin 读一行"的控制台简化实现 (Fix 161 让它走
 * vb6_ConReadLine 管道正确解码)。可 GUI 程序 (窗体子系统工程) 根本没有控制台 stdin → 读到 EOF
 * → 静默返回 defaultstr, 调用方 (如 CheckBoxCombo demo 点 cmdSelectList / cmdAdd / cmdRemove)
 * 看不到任何对话框 = 用户报的"点了没反应"。VB6 的 InputBox 是与 MsgBox 同族的真模态框 (提示 +
 * 预填默认值的编辑框 + OK/Cancel), 这里照此实现。
 *
 * 与 vb6_MsgBox (已无条件 MessageBoxW) 同口径: blessed 语料里 InputBox 全是 emit-only witness
 * (b175/b176/test_builtin_arity 把调用放进恒假分支, CI 不执行), 故弹模态框不影响任何 CI 运行。
 * 发码调用形状 (vb6_InputBox 七参) 一字未动 → 纯 RTL 改动, emit-manifest 不变。
 *
 * 实现取舍: 手写 DLGTEMPLATE + DialogBoxIndirectParamW 打包易错, 这里用自注册窗口类 + 子控件
 * (STATIC 提示 / EDIT / OK / Cancel) + 嵌套模态消息循环; 用 PostMessage(WM_NULL) 唤醒循环在
 * done 置位后立刻退出, 且刻意**不** PostQuitMessage (那会把 WM_QUIT 泄给外层主消息循环)。 */

#define VB6_IB_IDC_EDIT   1001
#define VB6_IB_CLASS      L"VB6_InputBox395"

typedef struct {
    HWND hDlg;
    HWND hEdit;
    int  done;
    int  ok;         /* 1 = OK, 0 = Cancel/关闭 */
    wchar_t* out;    /* OK 时 LocalAlloc 的输入文本; Cancel 时空串 */
} VB6_IB_CTX;

static void vb6_ib_capture(VB6_IB_CTX* ctx, int ok) {
    if (ctx->ok != 0 || ctx->done) return;   /* 防重入 */
    ctx->done = 1;
    ctx->ok   = ok;
    if (ok) {
        int n = GetWindowTextLengthW(ctx->hEdit);
        wchar_t* buf = (wchar_t*)LocalAlloc(LPTR, (size_t)(n + 1) * sizeof(wchar_t));
        if (buf) { GetWindowTextW(ctx->hEdit, buf, n + 1); ctx->out = buf; }
        else     { ctx->out = (wchar_t*)LocalAlloc(LPTR, sizeof(wchar_t)); }
    } else {
        ctx->out = (wchar_t*)LocalAlloc(LPTR, sizeof(wchar_t));   /* 空串 */
    }
    ShowWindow(ctx->hDlg, SW_HIDE);
    PostMessageW(ctx->hDlg, WM_NULL, 0, 0);   /* 唤醒嵌套循环立即退出 */
}

static LRESULT CALLBACK vb6_ib_proc(HWND h, UINT m, WPARAM w, LPARAM l) {
    VB6_IB_CTX* ctx = (VB6_IB_CTX*)GetWindowLongPtrW(h, GWLP_USERDATA);
    switch (m) {
    case WM_CREATE: {
        CREATESTRUCTW* cs = (CREATESTRUCTW*)l;
        SetWindowLongPtrW(h, GWLP_USERDATA, (LONG_PTR)cs->lpCreateParams);
        return 0;
    }
    case WM_COMMAND:
        switch (LOWORD(w)) {
        case IDOK:     if (ctx) vb6_ib_capture(ctx, 1); return 0;
        case IDCANCEL: if (ctx) vb6_ib_capture(ctx, 0); return 0;
        }
        break;
    case WM_CLOSE:
        if (ctx) vb6_ib_capture(ctx, 0);
        return 0;   /* 我们自己管销毁 (SW_HIDE + 退出循环后 DestroyWindow), 不让默认立即 destroy */
    default:
        break;
    }
    return DefWindowProcW(h, m, w, l);
}

static void vb6_ib_ensure_class(HINSTANCE hi) {
    static int registered = 0;
    if (registered) return;
    WNDCLASSEXW wc = {0};
    wc.cbSize        = sizeof(wc);
    wc.lpfnWndProc   = vb6_ib_proc;
    wc.hInstance     = hi;
    wc.hCursor       = LoadCursorW(NULL, IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
    wc.lpszClassName = VB6_IB_CLASS;
    if (RegisterClassExW(&wc)) registered = 1;
}

BSTR vb6_InputBox(BSTR prompt, BSTR title, BSTR defaultstr, int32_t xpos, int32_t ypos, BSTR helpfile, int32_t context) {
    (void)helpfile; (void)context; (void)xpos; (void)ypos;   /* VB6 里默认居中; 保留参数签名不动 */

    /* 账 #305 第395刀: 控制台程序与 GUI 程序分模式 (用户明确要求把两种效果分开)。
     *   · 有控制台 (GetConsoleWindow()!=NULL) = 控制台子系统程序 / CI 用管道喂值 → 沿用旧的
     *     "prompt 打到控制台 + 从 stdin 读一行" 语义 (Fix 161 的管道正确解码原样保留)。
     *   · 无控制台 (纯 GUI 子系统工程, GetConsoleWindow()==NULL) → VB6 式真模态对话框。
     * 判据用 GetConsoleWindow 而非 _isatty: 管道重定向时 _isatty=0, 与"GUI 无 stdin"不可分,
     * 会把 CI 里跑的控制台管道用例误判成 GUI 弹框 (模态框没人点 → 挂)。有无可分配的控制台窗口
     * 恰好区分"控制台子系统进程" vs "窗体子系统进程"。 */
    if (GetConsoleWindow() != NULL) {
        if (prompt) {
            vb6_ConWriteOutW((const wchar_t*)prompt, (int)vb6_BSTR_Len(prompt));
            vb6_ConWriteOutW(L"\r\n", 2);
        }
        if (defaultstr && vb6_BSTR_Len(defaultstr) > 0) {
            vb6_ConWriteOutW(L"[", 1);
            vb6_ConWriteOutW((const wchar_t*)defaultstr, (int)vb6_BSTR_Len(defaultstr));
            vb6_ConWriteOutW(L"] ", 2);
        }
        vb6_ConWriteOutW(L"> ", 2);
        BSTR line = vb6_ConReadLine();
        if (line && vb6_BSTR_Len(line) > 0) return line;
        if (line) vb6_BSTR_Free(line);
        if (defaultstr) return vb6_BSTR_FromStr(defaultstr);
        return vb6_BSTR_Empty();
    }

    HINSTANCE hi = GetModuleHandleW(NULL);
    vb6_ib_ensure_class(hi);

    const wchar_t* pTxt = prompt ? (const wchar_t*)prompt : L"";
    const wchar_t* tTxt = (title && *title) ? (const wchar_t*)title : L"Input";  /* VB6 空标题回落应用名, 这里用 "Input" */
    const wchar_t* dTxt = defaultstr ? (const wchar_t*)defaultstr : L"";

    /* 对话框字体: 取系统非客户区消息字体 (VB6 InputBox 用对话框字体)。刻意**不**裸取 stock 默认
     * GUI 字体 —— 那是这台机器的 GDI 缺省, 且 control_dc 哨兵 D14 钉 src/rtl 里那句只许出现在
     * 唯一主人 vb6_Vb6DefaultGuiFont 的兜底行 (账 #305 第32刀)。先建字体, 好量提示文字高度。 */
    HFONT hFont = NULL;
    {
        NONCLIENTMETRICSW ncm; ZeroMemory(&ncm, sizeof(ncm)); ncm.cbSize = sizeof(ncm);
        if (SystemParametersInfoW(SPI_GETNONCLIENTMETRICS, sizeof(ncm), &ncm, 0))
            hFont = CreateFontIndirectW(&ncm.lfMessageFont);
    }

    /* 布局 (像素)。VB6 InputBox 真实布局 (账 #305 第397刀, 用户对照参考截图): 提示文字在**左上多行**,
     * OK/Cancel **竖排在右上**(OK 上 / Cancel 下, 靠右), 输入框在**底部整宽**。
     * 提示高度用 DrawTextW(DT_CALCRECT|DT_WORDBREAK) 按字体**量出换行后的真实像素高度** —— 只数显式
     * '\n' 会低估长提示 (demo 那句要折成好几行), 静态框不够高 → 末行字形被裁 = 输入框上方那排"黑点"
     * (账 #305 第398刀)。再 AdjustWindowRectEx 折算含标题栏的窗口外框 (否则标题栏吃掉 ~31px, 底部输入框被裁)。 */
    int btnW = 75, btnH = 23, pad = 8;
    int contentW = 340; if (contentW < 220) contentW = 220;
    int wPrompt = contentW - 2 * pad - btnW - 8;
    int promptH = 18;   /* 至少一行 */
    {
        HDC hdc = GetDC(NULL);
        HFONT old = (hdc && hFont) ? (HFONT)SelectObject(hdc, hFont) : NULL;
        RECT calc = { 0, 0, wPrompt, 100000 };
        if (hdc) DrawTextW(hdc, pTxt, -1, &calc, DT_CALCRECT | DT_WORDBREAK | DT_LEFT | DT_EDITCONTROL);
        if (hdc && old) SelectObject(hdc, old);
        if (hdc) ReleaseDC(NULL, hdc);
        if (calc.bottom > promptH) promptH = calc.bottom;
    }
    int btnStackH = btnH * 2 + 6;               /* 右上竖排两按钮 (约 52) */
    int midH = promptH > btnStackH ? promptH : btnStackH;   /* 上半区取提示与按钮列的较高者 */
    int contentH = 8 /*top*/ + midH + 8 + 22 /*edit*/ + 8 /*bottom*/;
    DWORD dlgStyle = WS_POPUP | WS_CAPTION | WS_SYSMENU;

    HWND hOwner = GetActiveWindow();
    if (!hOwner) hOwner = GetAncestor(GetForegroundWindow(), GA_ROOT);

    RECT wrc = { 0, 0, contentW, contentH };
    AdjustWindowRectEx(&wrc, dlgStyle, FALSE, WS_EX_DLGMODALFRAME);
    int W = wrc.right - wrc.left;
    int H = wrc.bottom - wrc.top;

    VB6_IB_CTX ctx; ZeroMemory(&ctx, sizeof(ctx));

    HWND hDlg = CreateWindowExW(
        WS_EX_DLGMODALFRAME,
        VB6_IB_CLASS, tTxt,
        dlgStyle,
        CW_USEDEFAULT, CW_USEDEFAULT, W, H,
        hOwner, NULL, hi, &ctx);
    if (!hDlg) {
        /* 建窗失败兜底: 退回返回默认值, 不崩 (与旧控制台空 EOF 行为一致) */
        if (defaultstr) return vb6_BSTR_FromStr(defaultstr);
        if (hFont) DeleteObject(hFont);
        return vb6_BSTR_Empty();
    }
    ctx.hDlg = hDlg;

    RECT rcD; GetClientRect(hDlg, &rcD);
    /* pad/btnW/btnH/midH 已在上方尺寸块定义 */
    int xBtn = rcD.right - pad - btnW;                    /* 右列按钮的 x */
    wPrompt = rcD.right - 2 * pad - btnW - 8;             /* 提示宽度 = 去掉右列按钮 (按真实客户宽) */
    HWND hStatic = CreateWindowExW(0, L"STATIC", pTxt,
        WS_CHILD | WS_VISIBLE | SS_LEFT,
        pad, pad, wPrompt, midH, hDlg, NULL, hi, NULL);
    HWND hOK = CreateWindowExW(0, L"BUTTON", L"OK",
        WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON,
        xBtn, pad, btnW, btnH, hDlg, (HMENU)(INT_PTR)IDOK, hi, NULL);
    HWND hCancel = CreateWindowExW(0, L"BUTTON", L"Cancel",
        WS_CHILD | WS_VISIBLE | WS_TABSTOP,
        xBtn, pad + btnH + 6, btnW, btnH, hDlg, (HMENU)(INT_PTR)IDCANCEL, hi, NULL);
    int yEdit = pad + midH + 8;
    HWND hEdit = CreateWindowExW(WS_EX_CLIENTEDGE, L"EDIT", dTxt,
        WS_CHILD | WS_VISIBLE | WS_TABSTOP | ES_AUTOHSCROLL | ES_WANTRETURN,
        pad, yEdit, rcD.right - 2 * pad, 22, hDlg, (HMENU)(INT_PTR)VB6_IB_IDC_EDIT, hi, NULL);
    ctx.hEdit = hEdit;

    /* 统一字体 (VB6 InputBox 用系统对话框字体) */
    SendMessageW(hStatic, WM_SETFONT, (WPARAM)hFont, TRUE);
    SendMessageW(hEdit,   WM_SETFONT, (WPARAM)hFont, TRUE);
    SendMessageW(hOK,     WM_SETFONT, (WPARAM)hFont, TRUE);
    SendMessageW(hCancel, WM_SETFONT, (WPARAM)hFont, TRUE);

    /* 居中到 owner (无 owner 则屏幕), 然后显示并置顶 —— 建窗时没带 WS_VISIBLE, 必须显式 ShowWindow,
     * 否则窗口存在却隐藏 → owner 被禁用 → 主窗体阻塞但看不到对话框 (账 #305 第395刀 用户实测)。 */
    {
        int sx = 0, sy = 0, sw = GetSystemMetrics(SM_CXSCREEN), sh = GetSystemMetrics(SM_CYSCREEN);
        if (hOwner) { RECT ro; GetWindowRect(hOwner, &ro); sx = ro.left; sy = ro.top; sw = ro.right - ro.left; sh = ro.bottom - ro.top; }
        int x = sx + (sw - W) / 2, y = sy + (sh - H) / 2;
        if (x < 0) x = 0; if (y < 0) y = 0;
        ShowWindow(hDlg, SW_SHOW);
        SetWindowPos(hDlg, HWND_TOP, x, y, 0, 0, SWP_NOSIZE | SWP_SHOWWINDOW);
        BringWindowToTop(hDlg);
        UpdateWindow(hDlg);
    }

    /* 预填 + 全选 + 聚焦编辑框 (VB6 InputBox 打开即编辑框有焦点、默认值选中) */
    SendMessageW(hEdit, EM_SETSEL, 0, (LPARAM)-1);
    SetForegroundWindow(hDlg);
    SetFocus(hEdit);

    HWND hPrevOwner = hOwner;
    if (hPrevOwner) EnableWindow(hPrevOwner, FALSE);

    /* 嵌套模态循环: 靠 IsDialogMessage 处理 Tab/Enter/Esc; done 置位后 PostMessage(WM_NULL) 唤醒退出 */
    MSG msg;
    while (!ctx.done) {
        int r = GetMessageW(&msg, NULL, 0, 0);
        if (r == 0) break;           /* WM_QUIT (罕见) */
        if (r == -1) break;          /* 出错 */
        if (IsWindow(hDlg) && IsDialogMessageW(hDlg, &msg)) continue;
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }

    if (hPrevOwner) EnableWindow(hPrevOwner, TRUE);
    DestroyWindow(hDlg);
    if (hFont) DeleteObject(hFont);   /* 自造的对话框字体用完即弃 (WM_SETFONT 不接管所有权) */

    BSTR result;
    if (ctx.ok && ctx.out) result = vb6_BSTR_FromStr(ctx.out);
    else                   result = vb6_BSTR_Empty();   /* Cancel → VB6 返回空串 */
    if (ctx.out) LocalFree(ctx.out);
    return result;
}

// Fix 133: 把 int32 写回 Variant 变量 (Declare 标量 ByRef 出参回写用)
void vb6_VariantSetI4(vb6_VARIANT* v, int32_t x) {
    if (!v) return;
    v->vt = (vb6_vartype)VT_I4;
    v->lVal = x;
}

// Fix 133x: 把 intptr_t (LongPtr 64位指针/句柄) 写回 Variant 变量,
// 存为 VT_I8 保持 64 位完整 (Charts 2020 x64: GdipCreateFont ByRef mFont
// As LongPtr 出参, 变体 hFont = GDI+ Font 对象指针不能截断为 32 位).
void vb6_VariantSetI8(vb6_VARIANT* v, intptr_t x) {
    if (!v) return;
    v->vt = (vb6_vartype)VT_I8;
    v->llVal = (int64_t)x;
}

// ============================================================
// b988: VBA type library (msvbvm60 TYPELIB resource #1) additions
// ============================================================

// VBA.Information.IMEStatus() — returns the current IME conversion status as
// VbIMEStatus (0 = vbIMENoOp when no IME context / foreground window). imm32 is
// resolved dynamically so no import-library dependency is added to the RTL.
int32_t vb6_IMEStatus(void) {
#ifdef _WIN32
    typedef void* (WINAPI *PFN_ImmGetContext)(HWND);
    typedef BOOL  (WINAPI *PFN_ImmGetConversionStatus)(void*, LPDWORD, LPDWORD);
    typedef BOOL  (WINAPI *PFN_ImmReleaseContext)(HWND, void*);
    HMODULE hImm = GetModuleHandleW(L"imm32.dll");
    if (!hImm) return 0;
    PFN_ImmGetContext pGet = (PFN_ImmGetContext)(void*)GetProcAddress(hImm, "ImmGetContext");
    PFN_ImmGetConversionStatus pStatus = (PFN_ImmGetConversionStatus)(void*)GetProcAddress(hImm, "ImmGetConversionStatus");
    PFN_ImmReleaseContext pRelease = (PFN_ImmReleaseContext)(void*)GetProcAddress(hImm, "ImmReleaseContext");
    if (!pGet || !pStatus || !pRelease) return 0;
    HWND hwnd = GetForegroundWindow();
    if (!hwnd) return 0;
    void* himc = pGet(hwnd);
    if (!himc) return 0;
    DWORD conv = 0, sent = 0;
    BOOL ok = pStatus(himc, &conv, &sent);
    pRelease(hwnd, himc);
    if (!ok) return 0;
    /* IME_CMODE_NATIVE=0x0001, IME_CMODE_KATAKANA=0x0002, IME_CMODE_FULLSHAPE=0x0008 */
    if (conv & 0x0001) {
        if (conv & 0x0002) return (conv & 0x0008) ? 5 : 6;  /* vbIMEKatakanaDbl / Sng */
        return 4;                                           /* vbIMEHiragana */
    }
    return (conv & 0x0008) ? 7 : 8;                         /* vbIMEAlphaDbl / Sng */
#else
    return 0;
#endif
}

// VBA.Conversion.MacID(constant) — Macintosh 4-char resource/type code.
// On Windows the value has no special meaning for Dir/Kill/Shell (same as
// twinBASIC's compatibility implementation); return the big-endian FourCC.
int32_t vb6_MacID(BSTR constant) {
    if (!constant) return 0;
    int32_t v = 0;
    int n = 0;
    for (const wchar_t* p = constant; *p && n < 4; ++p, ++n) {
        v = (v << 8) | (int32_t)(((uint32_t)*p) & 0xFFu);
    }
    return v;
}

// VBA.Interaction.MacScript(script) — AppleScript is unavailable on Windows;
// expose the same symbol and return an empty string.
BSTR vb6_MacScript(BSTR script) {
    (void)script;
    return vb6_BSTR_Empty();
}
