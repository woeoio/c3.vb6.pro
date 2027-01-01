// vb6rtl_string.c - VB6 运行时库: 字符串家族：BSTR 操作 + 内置字符串函数 + 字符串补充 + Like + Partition
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 40~64 行
//   原第 65~283 行
//   原第 1606~1728 行
//   原第 1729~1789 行
//   原第 4667~4698 行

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

// §11.250 (第二百六十八刀): 文本**折叠**的唯一口径 —— 单字符简单大小写映射。
// 真机 .temp/k250p P258（全 ChrW，无字面量）: `Option Compare Text` 的搜索面 / 大小写面 / Like 面
//   都是「逐字符折成大写再比小写不动」:
//     S1 `InStr(1,"A"&ChrW(&HC4)&"BC", ChrW(&HE4))` = 2（文本档）；S2 二进制档 = 0
//     S4/S5 Split 文本档切、二进制档不切；S6 Replace 文本档两处都替（Ä 与 ä）、S7 二进制只替小写
//     S11 UCase(ä) = Ä、S13 UCase(ß) = ß（不动）
//   旧 towlower/towupper 是 C 区域映射，**只认 ASCII**，非 ASCII 一律不动 —— 这就是全部差异。
//   ⚠ 比较面（StrComp / = / <）**不在这里**：它仍走 CompareStringW 区域语言序
//     （重测: StrComp(ChrW(&HDF),"SS")=0、ChrW(&HE4) vs "z" = -1）。
//   已知差异: 不可映射字符被 VB6 压成 ANSI 的那几格（ﬁ vs FI、标题体、İ vs j）归 Unicode/编码族，
//   按 MEMORY 的口径以 TwinBASIC 为准，本刀不改。
wchar_t vb6_FoldUpper(wchar_t c) {
    if (c >= L'a' && c <= L'z') return (wchar_t)(c - 32);
    if (c < 0x80) return c;
#ifdef _WIN32
    {
        // RtlUpcaseUnicodeChar 是 Windows 的朴素 Unicode 大小写表（与 CharUpperBuff 同源，
        // 但不受当前语言驱动影响）；LCMapStringEx 只作退路。标题体（ǅ U+01C5）在这张表里
        // 是不动的，那几格真机读数是 ANSI 压缩伪影，不追。
        typedef wchar_t(WINAPI* vb6_RtlUpcase1)(wchar_t);
        static vb6_RtlUpcase1 pUp = NULL;
        static int triedUp = 0;
        if (!triedUp) {
            triedUp = 1;
            HMODULE hNt = GetModuleHandleW(L"ntdll.dll");
            if (hNt) pUp = (vb6_RtlUpcase1)(void*)GetProcAddress(hNt, "RtlUpcaseUnicodeChar");
        }
        if (pUp) return (wchar_t)pUp(c);
        wchar_t o = c;
        if (LCMapStringEx(LOCALE_NAME_INVARIANT, LCMAP_UPPERCASE, &c, 1, &o, 1, NULL, NULL, 0) == 1)
            return o;
    }
#endif
    return (wchar_t)towupper(c);
}

wchar_t vb6_FoldLower(wchar_t c) {
    if (c >= L'A' && c <= L'Z') return (wchar_t)(c + 32);
    if (c < 0x80) return c;
#ifdef _WIN32
    {
        typedef wchar_t(WINAPI* vb6_RtlDowncase1)(wchar_t);
        static vb6_RtlDowncase1 pDn = NULL;
        static int triedDn = 0;
        if (!triedDn) {
            triedDn = 1;
            HMODULE hNt = GetModuleHandleW(L"ntdll.dll");
            if (hNt) pDn = (vb6_RtlDowncase1)(void*)GetProcAddress(hNt, "RtlDowncaseUnicodeChar");
        }
        if (pDn) return (wchar_t)pDn(c);
        wchar_t o = c;
        if (LCMapStringEx(LOCALE_NAME_INVARIANT, LCMAP_LOWERCASE, &c, 1, &o, 1, NULL, NULL, 0) == 1)
            return o;
    }
#endif
    return (wchar_t)towlower(c);
}

// ============================================================
// BSTR 操作
// ============================================================

BSTR vb6_BSTR_Concat(BSTR a, BSTR b) {
    int32_t lenA = vb6_BSTR_Len(a);
    int32_t lenB = vb6_BSTR_Len(b);
    int32_t total = lenA + lenB;

    BSTR result = SysAllocStringLen(NULL, total);
    if (!result) return NULL;

    if (a) memcpy(result, a, lenA * sizeof(wchar_t));
    if (b) memcpy(result + lenA, b, lenB * sizeof(wchar_t));
    result[total] = L'\0';

    return result;
}

BSTR vb6_BSTR_ConcatFree(BSTR a, BSTR b) {
    BSTR result = vb6_BSTR_Concat(a, b);
    vb6_BSTR_Free(a);  /* 释放中间临时BSTR */
    return result;
}

// ============================================================
// 内置函数实现
// ============================================================

int32_t vb6_Len(BSTR s) {
    return vb6_BSTR_Len(s);
}

int32_t vb6_LenB_BSTR(BSTR s) {  // Fix 048: LenB for BSTR — byte length (wchar count * 2)
    return vb6_BSTR_Len(s) * (int32_t)sizeof(wchar_t);
}

BSTR vb6_Left(BSTR s, int32_t n) {
    // C30-11 第八十六刀: `Left(s, -1)` 在 VB6 里报 5 (Invalid procedure call or argument)，
    // 旧实现把 n<=0 一律当空串 —— 于是「该 raise 没 raise」，赋值站也就不会中止语句。
    if (!s) return vb6_BSTR_Empty();
    if (n < 0) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    if (n > len) n = len;
    /* 账 §39 (C:/D: 少两行): 取子串必须按**定长**建结果 —— vb6_BSTR_FromStr 走
       wcslen, 会把 VB6 串里的内嵌 NUL 当串尾。GetLogicalDriveStrings 写回
       "C:\0D:\0" 之后 `Left$(s, 7)` 只剩 "C:\", Split 少一个盘符。 */
    return vb6_BSTR_FromStrN(s, n);
}

BSTR vb6_Right(BSTR s, int32_t n) {
    // C30-11 第八十六刀: 与 Left 同口径 —— 负长度报 5，0 才是空串。
    if (!s) return vb6_BSTR_Empty();
    if (n < 0) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    if (n > len) n = len;
    return vb6_BSTR_FromStrN(s + len - n, n);
}

BSTR vb6_Mid(BSTR s, int32_t start, int32_t len) {
    // C30-11 第八十六刀: 起点 < 1 ⇒ 5 (VB6 的 Mid("abc", 0) 报 5)。
    // §11.252 (第二百七十刀): 省略 length 走 VB6_MID_LEN_OMITTED；
    //   **显式负数**是 5（真机 P270 N10: `Mid("abc",2,-1)` ⇒ 5、目标不动）。
    //   旧写法把两者都当哨兵 ⇒ 值回了 "bc" 且不报错。
    if (!s) return vb6_BSTR_Empty();
    if (start < 1) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    int32_t slen = vb6_BSTR_Len(s);
    int32_t offset = start - 1;  // VB6是1-based
    if (offset >= slen) return vb6_BSTR_Empty();
    if (len == VB6_MID_LEN_OMITTED) {
        len = slen - offset;                       // 省略: 取到结尾
    } else if (len < 0) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }
    if (offset + len > slen) len = slen - offset;
    return vb6_BSTR_FromStrN(s + offset, len);
}

// ============================================================
// Fix <vbeclipse>: B 族字节串函数 — LeftB / RightB / MidB / InputB
// 此前 RTL 只有 AscB/ChrB/LenB/InStrB, LeftB/RightB/MidB/InputB 连实现带
// builtin 分派表登记全无, 用到即 LNK2019 / C3861。
// 字节载体口径与 AscB/ChrB 既有约定一致: BSTR 的一个 wchar 存一个字节
// (0-255), 所以"按字节"就是"按 wchar 计数"。InStrB 的 BSTR 路另按 UTF-16
// 真*2 字节偏移回值, 那是它自己的口径, 不影响这一族的取子串行为。
// ============================================================

// 账 §39: 与上面 Left/Right/Mid 同口径 —— 取子串按**定长**建结果, 不许走
// vb6_BSTR_FromStr (wcslen 会把内嵌 NUL 当串尾)。
BSTR vb6_LeftB(BSTR s, int32_t n) {
    // C30-11 第八十六刀: 与 vb6_Left 同口径。
    if (!s) return vb6_BSTR_Empty();
    if (n < 0) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    if (n > len) n = len;
    return vb6_BSTR_FromStrN(s, n);
}

BSTR vb6_RightB(BSTR s, int32_t n) {
    // C30-11 第八十六刀: 与 vb6_Right 同口径。
    if (!s) return vb6_BSTR_Empty();
    if (n < 0) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    if (n > len) n = len;
    return vb6_BSTR_FromStrN(s + len - n, n);
}

BSTR vb6_MidB(BSTR s, int32_t start, int32_t len) {
    // C30-11 第八十六刀: 与 vb6_Mid 同口径（起点 < 1 ⇒ 5）。
    // §11.252: 省略 length = VB6_MID_LEN_OMITTED；显式负数 ⇒ 5。
    if (!s) return vb6_BSTR_Empty();
    if (start < 1) { if (vb6_ArgConvertFailed()) return vb6_BSTR_Empty(); vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    int32_t slen = vb6_BSTR_Len(s);
    int32_t offset = start - 1;  // VB6 是 1-based 字节下标
    if (offset >= slen) return vb6_BSTR_Empty();
    if (len == VB6_MID_LEN_OMITTED) {
        len = slen - offset;
    } else if (len < 0) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }
    if (offset + len > slen) len = slen - offset;
    return vb6_BSTR_FromStrN(s + offset, len);
}

// ============================================================
// <vbeclipse>: vbTextCompare 共用核 —— InStr/InStrRev/Replace/Split/Filter/StrComp 共用
// ============================================================
// VB6 的 compare 形参此前在 6 个入口被静默丢掉: RTL 里 5 处 (void)compare, 加上
// InStr 的第 4 参被 codegen 截成 3 参 (Fix 041)。查找类按"大小写折叠后逐字符相等"
// 实现 (与 RTL 自身的 LCase/UCase 同为 towlower); StrComp 走 CompareStringW 的区域
// 语言序 (那才是 VB6 的 vbTextCompare)。compare: 0 = vbBinaryCompare, 非 0 = 文本。
// 判据载荷保持纯 ASCII 时结果与码页/区域无关 (ai/029 那条 ASCII 载荷纪律)。

// 在 haystack 的 [from0, len-nlen] 区间找 needle, 命中返回 0 基下标, 否则 -1。
int32_t vb6_TextFind(BSTR haystack, BSTR needle, int32_t from0, int32_t compare) {
    if (!haystack || !needle) return -1;
    int32_t hlen = vb6_BSTR_Len(haystack);
    int32_t nlen = vb6_BSTR_Len(needle);
    if (nlen == 0) return (from0 >= 0 && from0 <= hlen) ? from0 : -1;
    if (from0 < 0) from0 = 0;
    if (compare == 0) {
        for (int32_t i = from0; i <= hlen - nlen; i++) {
            if (memcmp(haystack + i, needle, (size_t)nlen * sizeof(wchar_t)) == 0) return i;
        }
        return -1;
    }
    for (int32_t i = from0; i <= hlen - nlen; i++) {
        int32_t k = 0;
        while (k < nlen && vb6_FoldUpper(haystack[i + k]) == vb6_FoldUpper(needle[k])) k++;
        if (k == nlen) return i;
    }
    return -1;
}

// 判定 needle 是否**正好**出现在 haystack 的 at0 处 (Split 的分隔符扫描那一形)。
int32_t vb6_TextMatchAt(BSTR haystack, int32_t at0, BSTR needle, int32_t compare) {
    if (!haystack || !needle) return 0;
    int32_t hlen = vb6_BSTR_Len(haystack);
    int32_t nlen = vb6_BSTR_Len(needle);
    if (nlen == 0 || at0 < 0 || at0 + nlen > hlen) return 0;
    if (compare == 0)
        return memcmp(haystack + at0, needle, (size_t)nlen * sizeof(wchar_t)) == 0;
    for (int32_t k = 0; k < nlen; k++)
        if (vb6_FoldUpper(haystack[at0 + k]) != vb6_FoldUpper(needle[k])) return 0;
    return 1;
}

// 同 vb6_TextFind, 但返回 <= from0 的**最大**命中下标 (InStrRev 那一形)。
int32_t vb6_TextFindRev(BSTR haystack, BSTR needle, int32_t from0, int32_t compare) {
    if (!haystack || !needle) return -1;
    int32_t hlen = vb6_BSTR_Len(haystack);
    int32_t nlen = vb6_BSTR_Len(needle);
    if (from0 > hlen - nlen) from0 = hlen - nlen;
    if (nlen == 0) return (from0 >= 0) ? from0 : -1;
    if (from0 < 0) return -1;
    for (int32_t i = from0; i >= 0; i--) {
        if (compare == 0) {
            if (memcmp(haystack + i, needle, (size_t)nlen * sizeof(wchar_t)) == 0) return i;
        } else {
            int32_t k = 0;
            while (k < nlen && vb6_FoldUpper(haystack[i + k]) == vb6_FoldUpper(needle[k])) k++;
            if (k == nlen) return i;
        }
    }
    return -1;
}

#ifdef vb6_InStr
#undef vb6_InStr   // vb6rtl_builtin.h 的 _Generic 宏在定义处必须关闭, 否则本函数定义被改写
#endif
#ifdef vb6_InStrC
#undef vb6_InStrC  // 同上 (<vbeclipse>: 4 参形的 _Generic 分派宏)
#endif

// compare 版实现 (vbBinaryCompare = 0 走原 memcmp 路, 行为逐字不变)。
int32_t vb6_InStrC(int32_t start, BSTR haystack, BSTR needle, int32_t compare) {
    // C30-11 第八十七刀: 起点 < 1 ⇒ 5。真机读数（.temp/k87/oracle_instr.vbs）：
    //   InStr(0,"abc","b") / InStr(-1,…) => 5 且目标不动；
    //   InStr(0,"abc","") 也是先校起点（=> 5），所以这道校验必须在“空 needle”之前。
    // 旧写法把 start 悄悄夹成 1 —— 于是 `n = InStr(0,h,s)` 既不报错、还把 n 写成 2。
    if (start < 1) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return 0;
    }
    // §11.263 (第二百八十一刀): compare 只认 0 / 1（vbBinaryCompare / vbTextCompare）。
    //   真机 P299 B21：`InStr(1,"abab","B",2)` = **5**（Invalid procedure call），旧写法把
    //   任何非零都当文本比、静默答出 2 —— vbDatabaseCompare(2) 在 InStr 上不是合法值。
    //   与起点校验同一条写法（转换已失败时不再叠一声错）。
    if (compare != 0 && compare != 1) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return 0;
    }
    if (!haystack || !needle) return 0;
    int32_t nlen = vb6_BSTR_Len(needle);
    int32_t hlen252 = vb6_BSTR_Len(haystack);
    // C30-11 第八十八刀: 空 needle 交回的是**查找起点**。
    // §11.252 (第二百七十刀): 起点**超过 Len 也照交起点**（真机 P270 N1/N2:
    //   `InStr(4,"abc","")` = 4、`InStr(5,"abc","")` = 5）—— 旧写法在那里答 0。
    //   唯一的例外是**空 haystack**：真机 `InStr(1,"","")` / `InStr(2,"","")` 都是 0。
    if (nlen == 0) return (hlen252 == 0) ? 0 : start;
    int32_t i = vb6_TextFind(haystack, needle, start - 1, compare);
    return (i < 0) ? 0 : i + 1;   // VB6 的 InStr 返回 1 基
}

int32_t vb6_InStr(int32_t start, BSTR haystack, BSTR needle) {
    return vb6_InStrC(start, haystack, needle, 0);
}

// Fix 158s: InStr 的 needle 实参是 vb6_VARIANT 时 (For 循环里拿 Variant 判定包含
// 关系, 如 VBFlexGrid DecStr/ExportString 一系) → 生成代码裸发
// vb6_InStr(1, Buffer, Value), Value 是 vb6_VARIANT 结构体 → MSVC C2440
// "无法从 vb6_VARIANT 转换到 BSTR"。vb6rtl_builtin.h 用 _Generic 在调用点分派到
// 这里, 先 vb6_VariantToString 解包再走标准 InStr。返回类型同为 int32_t, 与
// vb6_InStr 一致 (这一点与 158t 的 vb6_Mid 提案不同 —— 那里分派目标返回
// int32_t 却被用作 BSTR, 语义不成立, 已弃用并在 codegen 侧另修)。
int32_t vb6_InStrVar(int32_t start, BSTR haystack, vb6_VARIANT needle) {
    BSTR s = vb6_VariantToString(needle);
    int32_t r = vb6_InStrC(start, haystack, s, 0);
    vb6_BSTR_Free(s);
    return r;
}

// <vbeclipse>: 4 参形的同款 Variant 解包 (InStr 的字符串优先三参形与四参形都走这里)。
int32_t vb6_InStrVarC(int32_t start, BSTR haystack, vb6_VARIANT needle, int32_t compare) {
    BSTR s = vb6_VariantToString(needle);
    int32_t r = vb6_InStrC(start, haystack, s, compare);
    vb6_BSTR_Free(s);
    return r;
}

vb6_VARIANT vb6_InStrV(int32_t start, vb6_VARIANT haystack, vb6_VARIANT needle, int32_t compare) {
    if (haystack.vt == vb6_vtNull || needle.vt == vb6_vtNull) return vb6_VariantNull();
    BSTR h = vb6_CStrStrict(haystack);
    BSTR n = vb6_CStrStrict(needle);
    int32_t r = vb6_InStrC(start, h, n, compare);
    vb6_BSTR_Free(h);
    vb6_BSTR_Free(n);
    return vb6_VariantLong(r);
}


// Fix 093a: InStrB — VB6 字节版 InStr, 支持两种实参形态:
//  · Byte() 一维数组 (vb6_SafeArray1D*) — VB6 允许 InStrB(ByteArray1, ByteArray2)
//    做字节流查找 (类里常写成 `InStrB(a, b) = 1` 判两个字节数组相等);
//  · BSTR — 返回字节偏移 (VB6 InStrB 语义: 宽字符下标 * 2 + 1).
// 用 1D 描述符判定 (cDims==1 + fFeatures 标记, 见 vb6rtl_array.h) 区分两种载体,
// 避免在 RTL 里区分运行时指针类型. 旧写法是比 signature == 0x5A1D.
int32_t vb6_InStrB(int32_t start, void* haystack, void* needle) {
    // C30-11 第八十七刀: 与 vb6_InStr 同口径（起点 < 1 ⇒ 5）。“先校起点再判空 needle”
    // 这一点两边一致（真机 InStrB 是 InStr 的字节版，缺省起点也是 1）。
    if (start < 1) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return 0;
    }
    if (!haystack || !needle) return 0;
    {
        const vb6_SafeArray1D* ha = (const vb6_SafeArray1D*)haystack;
        const vb6_SafeArray1D* ne = (const vb6_SafeArray1D*)needle;
        if (vb6_SaIs1D(ha) && vb6_SaIs1D(ne)) {
            int32_t hlen = ha->count * ha->elemSize;
            int32_t nlen = ne->count * ne->elemSize;
            // 第八十八刀: 与 vb6_InStr 同口径（空 needle ⇒ 起点，起点 > Len ⇒ 0）。
            if (nlen == 0) return (start > hlen) ? 0 : start;
            if (!ha->data || !ne->data) return 0;
            for (int32_t i = start - 1; i <= hlen - nlen; i++) {
                if (memcmp((const uint8_t*)ha->data + i, ne->data, (size_t)nlen) == 0) {
                    return i + 1;  // 1-based
                }
            }
            return 0;
        }
    }
    {
        BSTR h = (BSTR)haystack;
        BSTR n = (BSTR)needle;
        int32_t hlen = vb6_BSTR_Len(h);
        int32_t nlen = vb6_BSTR_Len(n);
        if (nlen == 0) return (start > hlen) ? 0 : start;
        for (int32_t i = start - 1; i <= hlen - nlen; i++) {
            if (memcmp(h + i, n, (size_t)nlen * sizeof(wchar_t)) == 0) {
                return i * 2 + 1;  // 字节偏移
            }
        }
        return 0;
    }
}

BSTR vb6_UCase(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    wchar_t* buf = (wchar_t*)malloc((len + 1) * sizeof(wchar_t));
    for (int32_t i = 0; i < len; i++) {
        buf[i] = vb6_FoldUpper(s[i]);
    }
    buf[len] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

BSTR vb6_LCase(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    wchar_t* buf = (wchar_t*)malloc((len + 1) * sizeof(wchar_t));
    for (int32_t i = 0; i < len; i++) {
        buf[i] = vb6_FoldLower(s[i]);
    }
    buf[len] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

BSTR vb6_Trim(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    int32_t start = 0, end = len;
    while (start < len && iswspace(s[start])) start++;
    while (end > start && iswspace(s[end - 1])) end--;
    int32_t trimmed = end - start;
    // Keep embedded NUL bytes (binary strings from Get # / SND_MEMORY WAV data):
    // vb6_BSTR_FromStr uses wcslen and would truncate at the first NUL.
    return vb6_BSTR_FromStrN(s + start, trimmed);
}

// Fix 160w: 定义真函数, 宏展开时 default: 分支经 _Generic 后又展开成同名宏的
// 保护方式同 InStr: 宏在自身展开期间被禁用, 这里显式 #undef 关闭分派 (同下方
// vb6_LTrimVar 定义). 改真函数与其子串拷贝语义.
#undef vb6_LTrim
BSTR vb6_LTrim(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    int32_t start = 0;
    while (start < len && iswspace(s[start])) start++;
    return vb6_BSTR_FromStrN(s + start, len - start);
}

// Fix 160w: LTrim(<Variant>) — 先 vb6_VariantToString 解包再走真函数.
BSTR vb6_LTrimVar(vb6_VARIANT s) {
    return vb6_LTrim(vb6_VariantToString(s));
}

BSTR vb6_RTrim(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    while (len > 0 && iswspace(s[len - 1])) len--;
    return vb6_BSTR_FromStrN(s, len);
}

// §11.267 (第二百八十五刀): `Chr(n)` 是 **ANSI 口径** —— 按 CP_ACP 映到 Unicode。
// 真机判据族走 twinBASIC（MEMORY 的纪律；本机 ACP=936，读数在 .temp/k266p/tb）：
//   Chr(128) ⇒ U+8364 (€)、Chr(255) ⇒ U+F8F5、Chr(165) ⇒ '?'(63，孤立首字节)、
//   ChrW(128) ⇒ U+0080、ChrW(255) ⇒ U+00FF、ChrW(65536) ⇒ Err 5、ChrW(-1) ⇒ U+FFFF。
// 所以 `Chr` 与 `ChrW` 必须是两条路：前者经代码页，后者直给码位。
// §11.268: 供 `vb6_ChrB` 复用（同一份 ACP 映射，不再各写一份）。
wchar_t vb6_AcpByteToWchar(unsigned char b) {
#ifdef _WIN32
    wchar_t w = L'?';
    if (MultiByteToWideChar(CP_ACP, 0, (const char*)&b, 1, &w, 1) != 1) return L'?';
    return w;
#else
    return (wchar_t)b;
#endif
}

BSTR vb6_Chr(int32_t code) {
    // §11.267: 合法域改成 0..255（ANSI 单字节），越界 ⇒ 5；不再直接当码位用。
    if (code < 0 || code > 255) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }
    // 账 #118 续: Chr$(0) 在 VB6 里是**长度 1** 的字符串 (内容为 NUL), 不是空串。
    // 原实现走 vb6_BSTR_FromStr → wcslen 见到首字符 NUL 就返回 0, 于是
    // `Len(Chr$(0))=0`、`InStr(sPath, Chr$(0))` 命中空 needle 规则返回 1、
    // `Left$(sPath, InStr(...)-1)` 得到 "" —— 真机 ClsTreeExplorer 的
    // GetSpecialFolder 因此恒为 ""(NormalizePath 补成 "\"), 文件系统树全空。
    BSTR r = SysAllocStringLen(NULL, 1);
    if (!r) return vb6_BSTR_Empty();
    r[0] = vb6_AcpByteToWchar((unsigned char)code);
    r[1] = L'\0';
    return r;
}

int32_t vb6_Asc(BSTR s) {
    // C30-11 第八十一刀: 空串 / NULL ⇒ 错误 5 (Invalid procedure call or argument)。
    // 第七十八刀试过又撤的那一版 (台账 §11.55) 会把上游 `vb6_CStrStrict(Null)` 已报的
    // 94 盖成 5 —— 现在不会再发生: 赋值站的**语句级中止**守卫 (第七十九刀) 把
    // `n = Asc(<Variant>)` 发成 `if (_eN == vb6_ErrSerial()) n = vb6_Asc(...)`,
    // 转换一 raise, 这一发调用根本不跑 (台账 §11.56 二)。而 `n = Asc("")` 这一格
    // 本刀把 Asc 族也纳入守卫判据 ⇒ 报 5 之后目标不写, 与真机同形。
    // 目标不是整型标量的形 (`nc = Asc(nv2)`, nc 是 Variant) 发不出那条守卫 —— 那一路
    // 靠 `vb6_conv_fail_serial`: 这只空串是刚才那次转换失败交回来的 ⇒ 不再报 5。
    // `Err.Clear` 清标记 (vb6_ErrClear)，旧痕迹不会无限期流传。
    if (!s || vb6_BSTR_Len(s) == 0) {
        if (vb6_conv_fail_serial >= 0 && vb6_conv_fail_serial == vb6_err_serial) return 0;
        vb6_ErrRaiseNumber(5);
        return 0;
    }
    // §11.267 (第二百八十五刀): `Asc` 是 **ANSI 口径** —— 回 CP_ACP 的字节，不是宽字符码。
    // twinBASIC 读数：Asc(Chr(255)) = 255（而 AscW(Chr(255)) = -1803/63733）；
    // 映射不回去（如孤立私用区字符）⇒ '?'(63)，与 Chr 那一侧的反向口径对称。
    {
        const wchar_t w0 = s[0];
        if (w0 == 0) return 0;
        if (w0 < 0x80) return (int32_t)w0;
#ifdef _WIN32
        {
            char bytes[4] = { 0, 0, 0, 0 };
            int nbytes = WideCharToMultiByte(CP_ACP, 0, &w0, 1, bytes, 4, NULL, NULL);
            if (nbytes <= 0) return 63;
            return (int32_t)(unsigned char)bytes[0];
        }
#else
        return (int32_t)w0;
#endif
    }
}

double vb6_Val(BSTR s) {
    if (!s) return 0.0;
    // §11.253 (第二百七十一刀): 与真机对表后的三段口径。
    //   ① `&H`/`&h` 是十六进制，`&O`/`&o` 与**裸 `&`** 都是八进制。裸 & 这一形以前没认，
    //      `Val("&17")` 答 0（真机 15）、`Val("&8")` 答 0（真机也 0，首位非法八进制）。
    //   ② 这两个整数字面量档按 **32 位** 收：超过 32 位 ⇒ 0 （`Val("&H100000000")` 真机 0），
    //      恰好 32 位则按**有符号**回绕（`&HFFFFFFFF` ⇒ -1、`&H80000000` ⇒ -2147483648）。
    //      旧写法交 `unsigned long long` 原值 ⇒ 4294967295 / 2147483648 / 4294967296。
    //   ③ 指数标记 `D`/`d` 与 `E`/`e` 同档（`Val("1.5D2")` 真机 150、`Val("1d3")` 真机 1000），
    //      strtod 只认 E ⇒ 旧写法在 D 那里就停。
    const wchar_t* pw;
    // 声明与赋值分两句写: KEEPS 的分类器把「指针声明 + 同一句赋成形参」读成「解引用写出去」（false positive）,
    // 拆开以后仍是「局部复制 ⇒ 无逃逸」。
    pw = s;
    while (*pw == L' ' || *pw == L'\t') pw++;
    if (*pw == L'&') {
        int base;
        const wchar_t* q;
        const wchar_t c1 = pw[1];
        if (c1 == L'H' || c1 == L'h') { base = 16; q = pw + 2; }
        else if (c1 == L'O' || c1 == L'o') { base = 8; q = pw + 2; }
        else { base = 8; q = pw + 1; }          /* 裸 & = 八进制 */
        unsigned long long v = 0;
        int any = 0, over = 0, ndig = 0;
        for (;; q++) {
            int d;
            if (*q >= L'0' && *q <= L'9') d = (int)(*q - L'0');
            else if (*q >= L'A' && *q <= L'F') d = (int)(*q - L'A') + 10;
            else if (*q >= L'a' && *q <= L'f') d = (int)(*q - L'a') + 10;
            else break;
            if (d >= base) break;               /* "&8" 的首位就是停点 */
            any = 1;
            ndig++;
            /* ② 的边界是真机 M4/M5: 17 个 F / 22 个七 ⇒ **Err 6**（溢出），
               而 10 个 F / 11 个七（值 < 2^64）只是 mod 2^32 后的结果。 */
            if (v > (0xFFFFFFFFFFFFFFFFull - (unsigned)d) / (unsigned)base) over = 1;
            v = v * (unsigned)base + (unsigned)d;
        }
        if (over) {
            vb6_ErrRaiseNumber(6);              /* 溢出 */
            return 0.0;
        }
        if (!any) return 0.0;
        /* 账 #AnimatedChart: VB6 手册 Val 示例 `Val("&HFFFF")` 返回 -1（不是 65535）——
           整数字面量档先按**位数**定宽：&H ≤4 位 / &O ≤6 位落 Integer，16 位有符号回绕；
           5~8 位十六进制（或 >6 位八进制）才落 Long，32 位有符号回绕。
           AnimatedChart 的 DoGradient 正是靠 `Val("&h" & Hex(r) & "00")` 拿到
           &HCA00 ⇒ -13824 再写进 TRIVERTEX.Red(Integer)；旧写法给 51712 触发 Err 6。 */
        if (base == 16 && ndig <= 4) return (double)(int16_t)(uint16_t)v;
        if (base == 8 && ndig <= 6 && v <= 0xFFFFull) return (double)(int16_t)(uint16_t)v;
        return (double)(int32_t)(uint32_t)v;    /* ③ mod 2^32 再按有符号看 */
    }
    // 简化: 转为窄字符串用strtod
    char narrow[256];
    size_t len = vb6_BSTR_Len(s);
    if (len > 255) len = 255;
    for (size_t i = 0; i < len; i++) {
        char c = (char)s[i];
        if (c == 'D' || c == 'd') c = 'E';   /* ③ D 指数与 E 同档 */
        narrow[i] = c;
    }
    narrow[len] = '\0';
    return strtod(narrow, NULL);
}

// 账 #416 = VB6 手册 §类型转换函数 那三句话的落地：`必要的 expression 可以是任何字符串
// 表达式`、`超过目标数据类型范围将发生错误`、`应该用转换函数代替 Val, 国际版的分隔符按
// 国别设置识别`。改前这一枚自己写解析 (wcstod + 手抄的 &H/&O 两档)，注释里那句「尾部无效
// 字符忽略」是一条**从没跟 VB6 对过表**的自选口径：`CInt("abc")` 静默给 0、`CInt("123abc")`
// 吞掉尾巴、`CInt("")` 给 0 —— VB6 三句全是 13 Type mismatch。越界那一支本来就对 (6)，
// 因为窄档的范围检查另有唯一主人 (vb6_OvfChk)，本函数不参与。
//
// 取舍政策交给 oleaut32，不自己写第二遍 (§B142 同口径)。尺 = .build/k205_oleconv.c 的
// 读数 (.build/k205_out.txt)：被 VarR8FromStr 收的写法 = 十进制 / "&H"/"&O" 前缀 / 前后空格 /
// "+7" / ".5" / "5." / "1e3" / 区域千分位；被它拒的 (DISP_E_TYPEMISMATCH) = 非数字、空串、
// 纯空格、尾部垃圾、"0x10" 那种 C 式十六进制、"1 2"、日期串。参数位次按本机实测：这一族的
// **slot2 是 LCID、slot3 是 dwFlags** (尺 .build/k207_olearg.c —— ULONG 与 LCID 同型，cl
// 抓不到写反，只能这样验)。
double vb6_NumVal(BSTR s) {
    double d = 0.0;
    if (!vb6_NumTryParse(s, &d)) {
        vb6_RaiseError(13, vb6_BSTR_FromStr(L"Type mismatch"));
        return 0.0;
    }
    return d;
}

// 账 #418 (§B192): 上面那一句「认不认作一个数」本来直接长在 vb6_NumVal 里，于是
// `IsNumeric` 这一问没处可问 —— 它只看 Variant 的 vt 标签，对文本一律答否（VB6 实测
// IsNumeric("123") = True、IsNumeric("123abc") = False，尺 .build/k253_isfam.vbs）。
// 拆成「问一句」+「答一个值/报一声错」两层之后，这一位主人仍只有一条 oleaut32 站点，
// 而 IsNumeric 问的是**成功与否**、不许报错（它是一问判据，不是一次转换）。
int32_t vb6_NumTryParse(BSTR s, double* out) {
    return (s && SUCCEEDED(VarR8FromStr(s, LOCALE_USER_DEFAULT, 0, out))) ? -1 : 0;
}

// 与 vb6_DateCanParse 同一条形状：IsNumeric 的文本档 = vb6_NumTryParse 的成功本身。
int32_t vb6_IsNumericText(BSTR s) {
    double d = 0.0;
    return vb6_NumTryParse(s, &d);
}

// 账 #416 的第二问：Boolean 那一档问的不是数值。尺同 k205：VarBoolFromStr 收 "True"/"False"
// (大小写都收) 和一切数值串，拒非数字文本 ⇒ VB6 的 CBool(Text) 认 "True" 而 CInt(Text) 报 13，
// 所以发码那侧 (cgen_expr_call_conv_numeric.inc) 对 CBool 发这一枚桥，不再共用 vb6_NumVal。
int16_t vb6_BoolVal(BSTR s) {
    VARIANT_BOOL b = VARIANT_FALSE;
    if (!s || FAILED(VarBoolFromStr(s, LOCALE_USER_DEFAULT, 0, &b))) {
        vb6_RaiseError(13, vb6_BSTR_FromStr(L"Type mismatch"));
        return 0;
    }
    return b ? -1 : 0;   /* VB6 True = -1，与 vb6_CBool 同一个答法 */
}

// C30-10 第五十六刀: Str$(整数档) 的正数前导空格。
// 真 VB6 读数（第二轮探针 A0 段）: Str$(12345678&) = " 12345678"、Str$(0&) = " 0"、
// Str$(12345%) = " 12345"、Str$(200B) = " 200"，而 Str$(-5&) = "-5"（负数不加）。
// 这是 Str$ 与 CStr 的唯一分歧点: CStr(0) = "0"，Str$(0) = " 0"。
BSTR vb6_Str(int32_t n) {
    wchar_t buf[32];
    swprintf(buf, 32, n >= 0 ? L" %d" : L"%d", n);
    return vb6_BSTR_FromStr(buf);
}

// C30-10 第五十六刀: Str$ 数值档的**唯一**尾巴 —— 「非负数前一个空格 + |x| < 1 去掉前导 0」。
// 三个出口 (Single / Double / Boolean 另计) 共用这一份，别在别处抄第二遍:
//   Str$(0.1)   = " .1"      Str$(-0.00001) = "-.00001"
//   Str$(1.5)   = " 1.5"     Str$(1E+15)    = " 1E+15"
// 入参 num 是 CStr 口径的纯数字文本 (vb6_CStrSingle / vb6_CStrDbl)，本函数接管它。
static BSTR vb6_StrFromNumText(BSTR num) {
    if (!num) return vb6_BSTR_FromStr(L" ");
    const wchar_t* p = num;
    wchar_t buf[160];
    size_t n = 0;
    if (p[0] == L'-') {
        if (p[1] == L'0' && p[2] == L'.') { buf[n++] = L'-'; p += 2; }
    } else {
        buf[n++] = L' ';
        if (p[0] == L'0' && p[1] == L'.') p += 1;
    }
    while (*p && n < 158) buf[n++] = *p++;
    buf[n] = 0;
    SysFreeString(num);
    return vb6_BSTR_FromStr(buf);
}

// C30-10 第四十九刀: Str$(Single) 的浮点出口。
// vb6_Str 的形参是 int32_t —— 浮点实参在 C 侧就被截断（探针 H01 `Str$(1.5!)` 打 "1"、
// H10 `Str$(0.00001!)` 打 "0"、H14 `Str$(3.4E+38!)` 打 "-2147483648"，而真 VB6 是
// " 1.5" / " .00001" / " 3.4E+38"）。
// VB6 的 Str$ 口径 = CStr 的数字口径（直接复用 vb6_CStrSingle 的 7 位规则）
//                  + 非负数前一个空格（负数不加）
//                  + |x| < 1 时去掉前导 "0"（"0.1" → " .1"、"-0.00001" → "-.00001"）。
BSTR vb6_StrSng(float x) {
    return vb6_StrFromNumText(vb6_CStrSingle(x));
}

// C30-10 第五十六刀: Str$(Double)。真 VB6 第二轮读数 (A/B/C 段) 给的口径:
//   Str$(0.000001) = " .000001"（1e-15 都还是定点）  Str$(1E-16) = " 1E-16"
//   Str$(1234567.5) = " 1234567.5"                  Str$(1E+15) = " 1E+15"
// 数值那一半完全复用 CStr 的 Double 口径 (vb6_CStrDbl ⇒ vb6_NumToBSTRDefault)，
// 所以 CStr/Format/Str$ 三处不会各写一套阈值。
BSTR vb6_StrDbl(double x) {
    return vb6_StrFromNumText(vb6_CStrDbl(x));
}

// 账 #305 §11.296 (第四百五十九刀): Str$(Currency)。数值那一半问 Currency 的主人
// vb6_CStrCur (定点 4 位, 不受 15 位约束; 真机 G29: 123456789012345.6719), 前导空格 /
// 去前导零仍由 vb6_StrFromNumText 统一负责 (真机 E04: Str(123.4567@ 变量) = " 123.4567")。
// 改前与 Double 共用 vb6_StrDbl: 大值打成 " 1E+14"、123456789012.3456 打成 " 123456789012.346"。
BSTR vb6_StrCur(double x) {
    return vb6_StrFromNumText(vb6_CStrCur(x));
}

// 账 #305 §11.297 (第四百六十刀): Str$ 的 64 位整数档。改前这两档在发码侧落
// vb6_Str(int32_t) 被截成 32 位 (探针 .temp/numprobe C76/C78: Str(999999999999999) 打
// "-1530494977"、Str(123456789012345) 打 "-2045911175", 而同值的 CStr 是对的)。
// VB6 没有 LongLong, 这里对齐的是本仓自己的 64 位整数语义: 十进制全位 + 非负数前一个空格,
// 与变体位 vb6_StrV 的 VT_I8 一格 (vb6_StrFromNumText(vb6_CStrLongLong(...))) 同文。
BSTR vb6_StrLongLong(int64_t x) {
    return vb6_StrFromNumText(vb6_CStrLongLong(x));
}
BSTR vb6_StrULongLong(uint64_t x) {
    return vb6_StrFromNumText(vb6_CStrULongLong(x));
}

// C30-10 第五十六刀: Str$(Boolean)。
// §11.264 (第二百八十二刀) 按真机 P300 S09/S25 改口径：`Str(True)` = **"True"**、
// `Str(False)` = **"False"**，**没有**前导空格（第五十六刀那张 A06 表把它记成 " True"，
// 与 P300 首轮读数不符，以 P300 为准；与 CStr(True) = "True" 同一口径，也与变体槽
// vb6_StrV 的 Boolean 那一臂一致）。
BSTR vb6_StrBool(int16_t x) {
    return vb6_BSTR_FromStr(x ? L"True" : L"False");
}

// §11.264 (第二百八十二刀): `Str(<字符串>)` 的串槽。
// 真机 P300（.temp/k264p/real/p300.txt）:
//   Str("5") = " 5"、Str("5.5") = " 5.5"、Str(" 5 ") = " 5"、Str(" -5 ") = "-5"、
//   Str("1e3") = " 1000"、Str("&H10") = " 16"；
//   Str("abc") / Str("") / Str("  ") / Str("5x") 全是 **13**，且目标变量不动。
// 所以这一格不是 `vb6_Val` 的宽松口径（旧写法把 BSTR 指针当号打，发码到 C 里 `wchar_t*`
// 与 `int32_t` 同宽就静默出一串地址值）：串 ⇒ 数值的唯一主人是 vb6_NumVal（oleaut32 的
// VarR8FromStr，账 #416），13 的判据、&H/&O/指数/前后空格全在它那里；格式化那一半复用
// Double 口径（与 Str$(Double) 同一条尾巴，见 vb6_StrFromNumText）。
BSTR vb6_StrStr(BSTR s) {
    // 拆成两行不是为了好看：KEEPS 那道推导（scripts/check_owned_temp_keeps.ps1 第 (4) 条）
    // 是把「形参名出现在某通调用的实参里」当成转手，写成一行嵌套调用时 `s` 会跟着
    // `vb6_StrFromNumText(...)` 一起被看见（而那一枚是**消费**方，自己 SysFreeString）
    // ⇒ 推导会把本格判成 keeps=1/store，发码侧随即不敢提名现造的串（每调用漏一枚）。
    // 先把数取出来，转手那一笔就只剩「s 交给 vb6_NumVal 读」这一条真路径。
    double d = vb6_NumVal(s);
    return vb6_StrFromNumText(vb6_CStrDbl(d));
}

// ============================================================
// 字符串函数 (补充)
// ============================================================

BSTR vb6_Replace(BSTR expr, BSTR find, BSTR rep, int32_t start, int32_t count, int32_t compare) {
    // §11.238/§11.247: 原样返回按显式长度复制；后缀指针不是 BSTR 头，不能问 SysStringLen。
    if (!expr || !find) return expr ? vb6_BSTR_FromBSTR(expr) : vb6_BSTR_Empty();
    if (start < 1 || count < -1) {
        vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return NULL;
    }
    int32_t exprLen = vb6_BSTR_Len(expr);
    int32_t findLen = vb6_BSTR_Len(find);
    int32_t repLen = rep ? vb6_BSTR_Len(rep) : 0;

    if (start > exprLen) return vb6_BSTR_Empty();   // VB6: start 超出长度 -> 空串
    // VB6 Replace 只处理 start 起的后缀；count=0 也返回这份后缀。
    int32_t from0 = start - 1;
    int32_t suffixLen = exprLen - from0;
    if (findLen == 0 || suffixLen == 0) return vb6_BSTR_FromStrN(expr + from0, suffixLen);
    int32_t maxCount = (count == -1) ? INT32_MAX : count;

    // 计算结果长度
    // <vbeclipse>: 原用 wcsstr ⇒ compare 形参被丢掉 (vbTextCompare 静默按二进制比)。
    // 改走 vb6_TextFind, 它按 compare 分流且二进制形与 wcsstr 同结果。
    int32_t matches = 0;
    int32_t pos = from0;
    while (matches < maxCount) {
        int32_t found = vb6_TextFind(expr, find, pos, compare);
        if (found < 0) break;
        matches++;
        pos = found + findLen;
    }
    if (matches == 0) return vb6_BSTR_FromStrN(expr + from0, suffixLen);

    // Fix 195: 结果必须按 BSTR 的既有约定构造 —— 长度前缀是**字节数**且由 OLE
    // 分配器管理。原实现无条件 malloc + 写字符数, 在 Windows 上撞两个坑:
    //   ① vb6_BSTR_Len 走 SysStringLen (字节/2), 于是结果被读成一半长度
    //      (Replace("abc","b","") 得 "a" 而非 "ac");
    //   ② 这块内存之后会被 vb6_BSTR_Free -> SysFreeString 释放, 不是 OLE 分配的
    //      指针 -> 堆损坏。
    int32_t resultLen = suffixLen + matches * (repLen - findLen);
#ifdef _WIN32
    BSTR result = SysAllocStringLen(NULL, (UINT)resultLen);
    if (!result) return NULL;
#else
    uint32_t* p = (uint32_t*)malloc(sizeof(uint32_t) + (resultLen + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    *p = (uint32_t)resultLen;
    BSTR result = (BSTR)(p + 1);
    result[resultLen] = L'\0';
#endif

    // 执行替换: VB6 只返回 start 起的后缀，start 之前的字符不进入结果。
    int32_t outPos = 0;
    pos = from0;
    int32_t done = 0;
    while (done < matches) {
        // <vbeclipse>: 构造段必须与上面的计数段用**同一个**查找核, 否则
        // vbTextCompare 下两处命中位置不一致 → 结果长度与实际写入错位。
        int32_t foundIdx = vb6_TextFind(expr, find, pos, compare);
        if (foundIdx < 0) break;
        int32_t beforeLen = foundIdx - pos;
        if (beforeLen > 0) {
            memcpy(result + outPos, expr + pos, beforeLen * sizeof(wchar_t));
            outPos += beforeLen;
        }
        if (repLen > 0) {
            memcpy(result + outPos, rep, repLen * sizeof(wchar_t));
            outPos += repLen;
        }
        pos = foundIdx + findLen;
        done++;
    }
    // 剩余部分
    int32_t remain = exprLen - pos;
    if (remain > 0) {
        memcpy(result + outPos, expr + pos, remain * sizeof(wchar_t));
        outPos += remain;
    }
    // 防御: 任何长度不一致都不许把未初始化的堆内存当字符串吐出去
    if (outPos < resultLen) {
        memset(result + outPos, 0, (size_t)(resultLen - outPos) * sizeof(wchar_t));
    }
    result[resultLen] = L'\0';
    return result;
}

// §11.266 (第二百八十四刀): `String(n, charCode)` 的 charCode 位收到变体时的唯一判据。
// 真机 P305 (.temp/k266p/real/p305.txt, VB6Mini /make):
//   S09 vs="x"   ⇒ len=3 code=120 err=0   （取首字符，而不是把变体当数值折成 0）
//   S12 vs=""    ⇒ err=5                  （空串无效调用，与 vb6_AscW 同口径）
//   S13 vs=Null  ⇒ err=94
//   S20 vs=Empty ⇒ len=3 code=0 err=0
//   S11 vs=65.9  ⇒ code=66                 （CInt 半到偶，不截断）
//   S22 70000    ⇒ err=6                   （超出 Integer 域；静态数值档由发码处的 vb6_CInt 报）
int32_t vb6_VariantCharCode(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(94);
        return 0;
    }
    if (v.vt == vb6_vtEmpty) return 0;
    if (v.vt == vb6_vtBSTR) return vb6_AscW(v.bstrVal);
    return (int32_t)vb6_CIntV(v);
}

BSTR vb6_Space(int32_t n) {
    // §11.252 (第二百七十刀): 负数 ⇒ 5，0 才是空串（真机 P271 X1/X2: Space(-1) 报 5 且目标不动）。
    if (n < 0) { if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    wchar_t* buf = (wchar_t*)malloc((n + 1) * sizeof(wchar_t));
    for (int32_t i = 0; i < n; i++) buf[i] = L' ';
    buf[n] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

BSTR vb6_String(int32_t n, int32_t charCode) {
    // §11.252 (第二百七十刀): 负数 ⇒ 5（真机 P270 N13 `String(-1,65)`、P271 X1 同口径）。
    if (n < 0) { if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5); return vb6_BSTR_Empty(); }
    if (n == 0) return vb6_BSTR_Empty();
    // §11.267 (第二百八十五刀): charCode 与 Chr 同口径 —— 0..255 经 CP_ACP 映到 Unicode，
    // 越界 ⇒ 5。twinBASIC 读数：String(3,255) = 3 × U+F8F5（本机 ACP=936）；
    // 而 String(3,300) / String(3,-1) 在 VB6 台账里本来就没有稳定读数（两个参照实现都自相矛盾），
    // 按手册的「0-255」域收成 Err 5。
    if (charCode < 0 || charCode > 255) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }
    const wchar_t wcFill = vb6_AcpByteToWchar((unsigned char)charCode);
#ifdef _WIN32
    // Fix 161b-decl-out: 必须用 SysAllocStringLen 造**定长** BSTR, 不能走
    // vb6_BSTR_FromStr (= SysAllocString)。后者按 NUL 定长 —— `String$(260, 0)`
    // (VB6 里声明 Declare 出参缓冲的标准写法) 首字符就是 L'\0', SysAllocString
    // 会返回**长度 0** 的 BSTR。此后 Declare A 版 API (GetUserNameA/
    // GetModuleFileNameA) 按 nSize 往缓冲里写十几~几十字节 ⇒ 堆越界写 ⇒
    // STATUS_HEAP_CORRUPTION (0xC0000374), 且崩溃点漂移 (实测缓冲越小越易命中)。
    // 注意 charCode 可以是 0 —— 定长语义必须保住这 n 个 L'\0' (VB6 里 String$(n,0)
    // 是"n 个 NUL 的字符串", Len() 也是 n)。
    {
        BSTR result = SysAllocStringLen(NULL, (UINT)n);
        if (!result) return vb6_BSTR_Empty();
        for (int32_t i = 0; i < n; i++) result[i] = wcFill;
        result[n] = L'\0';
        return result;
    }
#else
    wchar_t* buf = (wchar_t*)malloc((n + 1) * sizeof(wchar_t));
    for (int32_t i = 0; i < n; i++) buf[i] = wcFill;
    buf[n] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
#endif
}

// P21-29: Spc — 打印定位函数 (VB6: Print #1, Spc(5); "x"), 返回 n 个空格
// 声明见 vb6rtl_class_com.h. 此前只有声明没有定义 → 用到即 LNK2019.
BSTR vb6_Spc(int32_t count) {
    return vb6_Space(count);
}

// P21-28: Tab — 打印定位函数 (VB6: Print #1, Tab(10); "x"), 定位到第 column 列 (1-based)
// 当前无打印列位置跟踪, 按"从第 1 列起算"补 column-1 个空格; VB6 中 column 不大于
// 当前列时会先换行, 该行为未建模。
BSTR vb6_Tab(int32_t column) {
    if (column <= 1) return vb6_BSTR_Empty();
    return vb6_Space(column - 1);
}

// <vbeclipse>: 文本比较的**唯一**实现口径 —— VB6 的 vbTextCompare 与
// `Option Compare Text` 是同一种比较, 必须走同一条路 (否则 `a = b` 与
// `StrComp(a,b,vbTextCompare)=0` 会给出不同答案)。
// §11.250 (第二百六十八刀): **折叠只改"大小写", 不改"排序"**。
//   重测后 (真机 .temp/k250p P257 X1/X2 直调 + b273) 的口径:
//     `StrComp(ChrW(&HDF),"SS",vbTextCompare)` = 0、`ChrW(&HDF)="SS"` = True
//     `StrComp(ChrW(&HE4),"z")` = -1 —— 比较仍是区域语言序 (CompareStringW):
//     ß 与 SS 判等、ä 排在 z 前。P257 P01..P03 报 1 是**探针形状伪影**
//     (经 ByVal String 形参转一手时走了另一条比较路径), 直调三格全部回到 0;
//     P256/P257 里的非 ASCII **字面量**是被按 ANSI 读成的双字节, O01..O03 已废。
//   所以本函数保留 CompareStringW, 只把**退路**的 towlower 换成 vb6_FoldUpper。
// §11.234 (第二百五十二刀): 文本档的同一族口径 —— 真机 (.temp/k234p/P368+P369, 29 格)
// 与 Binary 档**不同**:
//   T3 `"a" = "a" & Chr$(0)` **True**   (文本档把 NUL **剔掉**再比, 不是当普通字符)
//   U6 `"ab" = "a" & Chr$(0) & "b"` True   (中段 NUL 也不挡)
//   U5 `"ab" = "a" & Chr$(0)` False        (剔完长度不同)
//   U2/U7 `z = ""` / `"" = z & z` False、U8/U9 StrComp = -1/+1
//        ⇒ 一侧长度 0 而另一侧非 0 一律"不等且空的小", 连剔 NUL 之后相等也不认
//   T2/T6 `"a" = "a "` False / `"a" < "a "` True  (空格不补)
static int vb6_TextCmpSpan(const wchar_t* a, int32_t la, const wchar_t* b, int32_t lb) {
#ifdef _WIN32
    int r = CompareStringW(LOCALE_USER_DEFAULT, NORM_IGNORECASE,
                           (LPCWCH)a, (int)la, (LPCWCH)b, (int)lb);
    if (r >= 1) return (int)r - 2;   // 1=小于 2=相等 3=大于 → -1/0/1
#endif
    int32_t n = la < lb ? la : lb;
    for (int32_t i = 0; i < n; i++) {
        wchar_t ca = vb6_FoldUpper(a[i]), cb = vb6_FoldUpper(b[i]);
        if (ca != cb) return (ca < cb) ? -1 : 1;
    }
    if (la == lb) return 0;
    return la < lb ? -1 : 1;
}

int vb6_TextCmp(const wchar_t* a, const wchar_t* b) {
    if (!a) a = L"";
    if (!b) b = L"";
    int32_t la = vb6_BSTR_Len((BSTR)a);
    int32_t lb = vb6_BSTR_Len((BSTR)b);
    // 空 vs 非空: 先判, 且不看内容 (真机 U2 `Chr$(0) = ""` False / U7 `"" = Chr$(0) & Chr$(0)`
    // False —— 若只按"剔 NUL 后比", 这两格会错成相等)。
    if (la == 0 || lb == 0) {
        if (la == lb) return 0;
        return la == 0 ? -1 : 1;
    }
    int hasNulA = wmemchr(a, L'\0', (size_t)la) != NULL;
    int hasNulB = wmemchr(b, L'\0', (size_t)lb) != NULL;
    if (!hasNulA && !hasNulB) return vb6_TextCmpSpan(a, la, b, lb);
    // 文本档剔掉所有内嵌 NUL 再比 (CompareStringW 要连续缓冲, 只能落临时缓冲; 有 NUL 才走)。
    wchar_t* sa = (wchar_t*)malloc(((size_t)la + 1) * sizeof(wchar_t));
    wchar_t* sb = (wchar_t*)malloc(((size_t)lb + 1) * sizeof(wchar_t));
    if (!sa || !sb) {
        free(sa); free(sb);
        return vb6_TextCmpSpan(a, la, b, lb);
    }
    int32_t ka = 0, kb = 0;
    for (int32_t i = 0; i < la; i++) if (a[i] != L'\0') sa[ka++] = a[i];
    for (int32_t i = 0; i < lb; i++) if (b[i] != L'\0') sb[kb++] = b[i];
    int r = vb6_TextCmpSpan(sa, ka, sb, kb);
    free(sa); free(sb);
    return r;
}

int32_t vb6_StrComp(BSTR s1, BSTR s2, int32_t compare) {
    // Fix 173: NULL BSTR (vbNullString / 未赋值的 String) 与 L"" 等价 —— 原来对
    // 单边 NULL 直接返回 ±1, 于是 `StrComp("", vbNullString)` 报"不等"。
    if (getenv("C3_STRCMP_TRACE")) {
        int32_t tl1 = s1 ? vb6_BSTR_Len(s1) : -1;
        int32_t tl2 = s2 ? vb6_BSTR_Len(s2) : -1;
        fprintf(stderr, "[SC] s1=%p len=%d <%ls> | s2=%p len=%d <%ls> cmp=%d\n",
                (void*)s1, tl1, s1 ? s1 : L"(null)",
                (void*)s2, tl2, s2 ? s2 : L"(null)", (int)compare);
    }
    if (!s1) s1 = L"";
    if (!s2) s2 = L"";
    int32_t len1 = vb6_BSTR_Len(s1);
    int32_t len2 = vb6_BSTR_Len(s2);
    // <vbeclipse>: vbTextCompare 此前被 (void)compare 丢掉 ⇒
    //   StrComp("a","B",vbTextCompare) 答"大于"(ASCII 97>66), 而 VB6 答"小于"。
    if (compare != 0) return vb6_TextCmp(s1, s2);
    int32_t minLen = (len1 < len2) ? len1 : len2;
    int cmp = memcmp(s1, s2, minLen * sizeof(wchar_t));
    if (cmp != 0) return (cmp < 0) ? -1 : 1;
    if (len1 < len2) return -1;
    if (len1 > len2) return 1;
    return 0;
}

BSTR vb6_StrReverse(BSTR s) {
    if (!s) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(s);
    wchar_t* buf = (wchar_t*)malloc((len + 1) * sizeof(wchar_t));
    for (int32_t i = 0; i < len; i++) buf[i] = s[len - 1 - i];
    buf[len] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

int32_t vb6_InStrRev(BSTR haystack, BSTR needle, int32_t start, int32_t compare) {
    if (!haystack || !needle) return 0;
    int32_t hLen = vb6_BSTR_Len(haystack);
    int32_t nLen = vb6_BSTR_Len(needle);
    // C30-11 第八十七刀: start 的合法档只有 -1（从尾部，等同省略）与 >= 1。
    // 真机读数: InStrRev(…,0) / InStrRev(…,-2) => 5 且目标不动；-1 与省略 => 2。
    // 旧写法把 <=0 一律夹成 hLen —— 0 与 -2 因此既不报错还答了 2。
    if (start == -1) {
        start = hLen;
    } else if (start < 1) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return 0;
    }
    // C30-11 第八十八刀: 起点 > Len 真机交 0（oracle: InStrRev("abc","b",4/99) => 0 且无错），
    // 且这条**先于空 needle**（InStrRev("abc","",4) => 0，InStrRev("","",1) => 0）。
    // 旧写法把它夹成 hLen 继续查 —— 于是 4 与 99 都答 2。
    if (start > hLen) return 0;
    // 空 needle 交回查找起点（oracle: InStrRev("abc","",2) => 2、省略 => 3 = hLen）。
    if (nLen == 0) return start;
    if (nLen > hLen) return 0;
    // <vbeclipse>: compare 形参此前被 (void) 丢掉; 改走共用查找核 (二进制形逐字不变)。
    int32_t i = vb6_TextFindRev(haystack, needle, start - nLen, compare);
    return (i < 0) ? 0 : i + 1;   // VB6 的 1 基
}

BSTR vb6_LCase_str(BSTR s) { return vb6_LCase(s); }  // 别名
BSTR vb6_UCase_str(BSTR s) { return vb6_UCase(s); }

// ============================================================
// P14.2.1: Like运算符 - 通配符模式匹配
// 支持: ? (单字符), * (零或多个字符), # (单个数字),
//       [charlist] (字符列表), [!charlist] (排除字符列表)
// ============================================================

// <vbeclipse>: mode != 0 ⇒ 文本形 (Option Compare Text / vbTextCompare 同口径):
// 逐字符比较与字符区间都按大小写折叠取。旧实现只有二进制一形, 于是
// "abc" Like "[A-Z]*" 在 Option Compare Text 模块里 VB6 答 True 而 C3 答 False。
// §11.235 (第二百五十三刀): 源串与模式都按**真实长度**走 —— 内嵌 NUL 是普通字符,
// 不是串尾。真机读数 (.temp/k235p/P370 V9 / P371 W1..W12):
//   `("a" & Chr$(0)) Like "a?"` True    `("a" & Chr$(0) & "b") Like "a?b"` True
//   `("a" & Chr$(0)) Like "a"` False    `("a" & Chr$(0)) Like "a" & Chr$(0)` True
//   `Chr$(0) Like "?"` True             `Chr$(0) & "5" Like "#5"` False
// 旧实现逐指针扫到 L'\0' 为止 ⇒ `?` 在 NUL 处答不匹配, 模式里的 NUL 直接当结束。
static int likeMatchSpan(const wchar_t* src, int32_t sn, const wchar_t* pat, int32_t pn,
                         int mode) {
    int32_t si = 0, pi = 0;
    while (pi < pn) {
        wchar_t pc = pat[pi];
        if (pc == L'*') {
            while (pi < pn && pat[pi] == L'*') pi++;
            if (pi >= pn) return 1;
            for (int32_t k = si; k <= sn; k++) {
                if (likeMatchSpan(src + k, sn - k, pat + pi, pn - pi, mode)) return 1;
            }
            return 0;
        }
        if (pc == L'?') {
            if (si >= sn) return 0;
            si++; pi++; continue;
        }
        if (pc == L'#') {
            if (si >= sn) return 0;
            if (src[si] < L'0' || src[si] > L'9') return 0;
            si++; pi++; continue;
        }
        if (pc == L'[') {
            pi++;
            int negate = 0;
            if (pi < pn && pat[pi] == L'!') { negate = 1; pi++; }
            int hit = 0, members = 0, closed = 0, badRange = 0;
            int have = (si < sn);
            wchar_t sc = have ? (mode ? vb6_FoldUpper(src[si]) : src[si]) : L'\0';
            // §11.241: `]` 的两种身份由紧跟其后的字符决定（真机 P385/P386/P387）：
            //   `[]]` / `[!]]` —— `]` 是字面成员，第二个 `]` 才收组（`("]" Like "[]]")` = True）；
            //   `[]` / `[]a]` / `[]-a]` —— 空组，**零宽**（§11.242：`("" Like "[]")` = True、
            //   `("ab" Like "a[]b")` = True；取反的空组 `[!]` 谁也不匹配）。
            // 其余位置里的 `]` 一律是收组符（`[a]]` 的 `]` 属于收组后的字面符）。
            if (pi + 1 < pn && pat[pi] == L']' && pat[pi + 1] == L']') {
                if (have && sc == L']') hit = 1;
                pi += 2;
                members = 1;
                closed = 1;
            } else {
                while (pi < pn && pat[pi] != L']') {
                    if (pi + 2 < pn && pat[pi + 1] == L'-' && pat[pi + 2] != L']') {
                        wchar_t lo = pat[pi], hi = pat[pi + 2];
                        if (mode) { lo = vb6_FoldUpper(lo); hi = vb6_FoldUpper(hi); }
                        // §11.242: 反向区间在真机上是 Err 93 (Invalid pattern string)，不是"恒假"
                        // （P388 F1..F4 / P391 V8 / P392 W3/W4）。抛点在**组被求值**时，输入已尽
                        // 或前面的字面量先失配时不抛（P391 V1/V2）。
                        if (lo > hi) badRange = 1;
                        if (have && sc >= lo && sc <= hi) hit = 1;
                        pi += 3;
                    } else {
                        wchar_t pcc = mode ? vb6_FoldUpper(pat[pi]) : pat[pi];
                        if (have && sc == pcc) hit = 1;
                        pi++;
                    }
                    members = 1;
                }
                if (pi < pn && pat[pi] == L']') { closed = 1; pi++; }
            }
            if (!members) {
                if (closed) {
                    if (negate) return 0;   // `[!]`：空组取反谁也不匹配（P391 V4/V5、P392 W5）
                    continue;               // `[]`：零宽成功（P390 E1/E4/E5/E9/E10、P392 W1）
                }
            }
            if (si >= sn) return 0;         // 组要吃一个字符而输入已尽 ⇒ 不匹配，且不抛错
            if (!closed) {
                // §11.242: 未闭合组是 Err 93（`"[abc"` / `"[a-c"` / `"[!"`），但取反组在
                // **已命中**时先答不匹配（`("a" Like "[!abc")` = False，P389 G5/U2/U9）。
                if (negate && hit) return 0;
                vb6_RaiseError(93, vb6_BSTR_FromStr(L"Invalid pattern string"));
                return 0;   /* 不可达: 有帧时 longjmp, 无帧时 ExitProcess */
            }
            if (badRange) {
                vb6_RaiseError(93, vb6_BSTR_FromStr(L"Invalid pattern string"));
                return 0;   /* 不可达: 有帧时 longjmp, 无帧时 ExitProcess */
            }
            if (negate) hit = !hit;
            if (!hit) return 0;
            si++;
            continue;
        }
        if (si >= sn) return 0;
        {
            wchar_t pcc = mode ? vb6_FoldUpper(pc) : pc;
            wchar_t cc = mode ? vb6_FoldUpper(src[si]) : src[si];
            if (cc != pcc) return 0;
        }
        si++; pi++;
    }
    return si >= sn;
}

int16_t vb6_LikeC(BSTR source, BSTR pattern, int32_t mode) {
    const wchar_t* s = source ? source : L"";
    const wchar_t* p = pattern ? pattern : L"";
    int32_t sn = source ? vb6_BSTR_Len(source) : 0;
    int32_t pn = pattern ? vb6_BSTR_Len(pattern) : 0;
    return likeMatchSpan(s, sn, p, pn, mode ? 1 : 0) ? -1 : 0;
}

int16_t vb6_Like(BSTR source, BSTR pattern) {
    return vb6_LikeC(source, pattern, 0);
}

// §11.236: 带所有权的入口 —— ownSrc/ownPat 为真时比完收回对应那枚临时串。
// 只为「非字符串操作数」发 (发码侧 wrapToBSTR 现造的 CStr 临时值)；两侧都是常量/变量时
// 仍走 vb6_Like / vb6_LikeC，发码形状不变。
int16_t vb6_LikeX(BSTR source, BSTR pattern, int32_t mode, int32_t ownSrc, int32_t ownPat) {
    int16_t r = vb6_LikeC(source, pattern, mode);
    if (ownSrc) vb6_BSTR_Free(source);
    if (ownPat) vb6_BSTR_Free(pattern);
    return r;
}

// ============================================================
// P18-E: Partition Function
// ============================================================

BSTR vb6_Partition(int64_t number, int64_t start, int64_t stop, int64_t interval) {
    int64_t rangeStart = 0, rangeEnd = 0;
    int leftBlank = 0, rightBlank = 0;

    if (number < start) {
        leftBlank = 1;
        rangeEnd = start - 1;
    } else if (number > stop) {
        rightBlank = 1;
        rangeStart = stop + 1;
    } else {
        int64_t idx = (number - start) / interval;
        rangeStart = start + idx * interval;
        rangeEnd = rangeStart + interval - 1;
        if (rangeEnd > stop) rangeEnd = stop;
    }

    wchar_t buf[64];
    if (leftBlank) {
        swprintf(buf, 64, L"%10ls: %10lld", L"", (long long)rangeEnd);
    } else if (rightBlank) {
        swprintf(buf, 64, L"%10lld: %10ls", (long long)rangeStart, L"");
    } else {
        swprintf(buf, 64, L"%10lld: %10lld", (long long)rangeStart, (long long)rangeEnd);
    }
    return vb6_BSTR_FromStr(buf);
}


// ============================================================
// C30-11 第七十一刀: Len/Trim/LTrim/RTrim/UCase/LCase 的「Null 进、Null 出」变体位
//
// 真 VB6 IDE 读数 (tests/vb6probe/NullFamilyProbe.bas, 2026-11-19 复量):
//   A1 Len(Null)  / B1 Trim(Null) / B4 LTrim(Null) / B5 RTrim(Null) /
//   B6 UCase(Null) / B7 LCase(Null) —— 六格全是 **Null**、Err **0**。
// C3 改前这六格都报 94: 实参站把它们当成「String 形参收 Variant」的通用格,
// 先折 vb6_CStrStrict(Null) ⇒ 94 (第六十二刀的口径), 而那一条对 Asc/Replace/
// Join/Split 是对的, 对 Len/Trim 这一族不是 —— 它们**不把 Null 折成串**, 而是
// 把 Null 原样交回去。字节/数值口径 (Len(Empty)=0 等) 仍走 base 函数。
//
// 交付档: Len 答 Variant(Long) —— 与 AbsV/IntV 同档; Trim 一族答 Variant(String)。
// 发码侧只在实参是整只 Variant 槽时走这里 (见 cgen_expr_call_arg_variant.inc),
// 所以 BSTR 形参那条老路 (含它自己的 94) 一字未动。
// ============================================================
// §11.283 (第三百零一刀): 宿主伪对象识别（定义在 vb6forms_controls.c 的宿主模型里）。
extern int32_t vb6_Host_IsHostObject(void* obj);

vb6_VARIANT vb6_LenV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    // §11.283: 真机 P339 E04/E16 —— Len 收到装对象的 Variant 时**不是** "Object" 的
    // 长度 6：活对象（含 Collection 这枚宿主伪对象）⇒ **450**，Nothing ⇒ **91**，
    // 目标一字不动。旧形走 vb6_VariantToString ⇒ "Object" ⇒ 静默答 6。
    if (v.vt == vb6_vtDispatch) {
        if (!v.pdispVal) vb6_ErrRaise(91, NULL, NULL);
        else vb6_ErrRaise(450, NULL, NULL);
        return vb6_VariantLong(0);
    }
    return vb6_VariantLong(vb6_Len(vb6_VariantToString(v)));
}

// C30-11 第九十一刀: LenB 的变体位。口径与 vb6_LenV 同一句（手册: Len/LenB 收到
// Variant 都按 String 看 ⇒ Null 原样交出），差别只在字节数那一档: 串实参走
// vb6_LenB_BSTR（宽字符 ×2），**不是** `sizeof(vb6_VARIANT)` —— 后者是 vb6_LenB 宏
// 对非 BSTR 实参的默认臂，拿它答 Variant 槽会答成 24/20。
vb6_VARIANT vb6_LenBV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    // §11.283: LenB 与 Len 同一口径（对象 ⇒ 450 / Nothing ⇒ 91）。
    if (v.vt == vb6_vtDispatch) {
        if (!v.pdispVal) vb6_ErrRaise(91, NULL, NULL);
        else vb6_ErrRaise(450, NULL, NULL);
        return vb6_VariantLong(0);
    }
    BSTR s = vb6_VariantToString(v);
    int32_t n = vb6_LenB_BSTR(s);
    vb6_BSTR_Free(s);          // VariantToString 现造一枚；只读长度，就地收回
    return vb6_VariantLong(n);
}

vb6_VARIANT vb6_TrimV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_Trim(vb6_VariantToString(v)));
}

vb6_VARIANT vb6_LTrimV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_LTrim(vb6_VariantToString(v)));
}

vb6_VARIANT vb6_RTrimV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_RTrim(vb6_VariantToString(v)));
}

vb6_VARIANT vb6_UCaseV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_UCase(vb6_VariantToString(v)));
}

vb6_VARIANT vb6_LCaseV(vb6_VARIANT v) {
    if (v.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_LCase(vb6_VariantToString(v)));
}

// §11.259 (第二百七十七刀): 取子串一族的变体位 —— 与上面五枚同一条口径（Null 进 Null 出）。
// 真机 (.temp/k259p 的 P291/P292): `Mid(Null,2)` / `Left(Null,2)` / `Right(Null,2)` /
// `Mid(Null,2,1)` / `Left(Null,0)` 全是 **Null、Err 0**。改前 C3 是 94 —— 那些形在实参站
// 被折成 `vb6_CStrStrict(槽)`，94 在造临时量那一步就抛了，`vb6_Left` 等根本见不到 Null。
// 起点/长度仍是已折好的整数：`Mid(Null, Null)` 的 94 在实参站就抛（真机 P292 F17），
// 所以这里只审串那一枚，不碰其余位的口径。
vb6_VARIANT vb6_LeftV(vb6_VARIANT s, int32_t n) {
    if (s.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_Left(vb6_VariantToString(s), n));
}

vb6_VARIANT vb6_RightV(vb6_VARIANT s, int32_t n) {
    if (s.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_Right(vb6_VariantToString(s), n));
}

vb6_VARIANT vb6_MidV(vb6_VARIANT s, int32_t start, int32_t len) {
    if (s.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantString(vb6_Mid(vb6_VariantToString(s), start, len));
}

// §11.260 立，§11.262 (第二百八十刀) 补齐「按子类型出字」：
//   真机 P296 D5..D9（实参是**变体槽**，不只是 Null 字面量）：
//     Str(Null) = **Null/0**；Str(5) = " 5"；Str(1.5) = " 1.5"；Str(Empty) = " 0"；
//     Str(True) = "True"。
//   旧写法一律 `vb6_Str(VariantToLong(n))`：1.5 → " 2"、True → "-1"，而且整枚槽压根
//   没改道（只在字面量 Null 时改道）。空/串那一半与 vb6_CStr 同口径。
vb6_VARIANT vb6_StrV(vb6_VARIANT n) {
    if (n.vt == vb6_vtNull) return vb6_VariantNull();
    switch (n.vt) {
    case vb6_vtBoolean: /* P296 D9: `v2 = True: Str(v2)` 真机 = **"True"**（无前导空格）——
                          与字面量形 `Str$(True)` = " True"（A06）不同：那一条是发码站直接交
                          vb6_StrBool 的稳态，这里走的是变体子类型 ⇒ 按 CStr 口径出字。 */
        return vb6_VariantString(vb6_BSTR_FromStr(n.boolVal ? L"True" : L"False"));
    case vb6_vtDouble:  return vb6_VariantString(vb6_StrDbl(n.dblVal));
    case vb6_vtSingle:  return vb6_VariantString(vb6_StrDbl((double)n.fltVal));
    case vb6_vtCurrency:/* 账 #305 §11.296: 按 cyVal 定标整数出字 (§11.296 之前走 StrDbl 的 double,
                          丢第 16 位有效数字)。 */
        return vb6_VariantString(vb6_StrFromNumText(vb6_CStrCurScaled(n.cyVal)));
    /* 串那档：VB6 先当数值看（"5" ⇒ " 5"），非数值串是 13 ——
       §11.264: 数值的唯一主人是 vb6_NumVal（与字面量串槽 vb6_StrStr 同一口径）；
       旧写法 vb6_VariantToDouble 是 vb6_Val 的宽松口径（"abc" 静默给 " 0"）。 */
    case vb6_vtBSTR:    return vb6_VariantString(vb6_StrDbl(vb6_NumVal(n.bstrVal)));
    case vb6_vtDate:    return vb6_VariantString(vb6_CStr(n));
    case vb6_vtDecimal: {
        double dv = 0.0;
        vb6_DecimalToR8(n, &dv);
        return vb6_VariantString(vb6_StrDbl(dv));
    }
    /* C3 的三枚扩展档（真 VB6 的 Variant 造不出来，只有 C3 自己的装箱 / COM 能交进来）。
       门禁 scripts/check_variant_i8_coverage.ps1 的闭合 census 要求每张 vt 表**要么答这三档、
       要么写明豁免**，而 default 是 `vb6_Str(vb6_VariantToLong(n))` —— VT_I8 超过 2^31 会在
       那一步抛 94（LongLong 的 Str$ 该出 " 1099511627776"），所以非答不可，不能靠 default。
       口径仍是「整数 ⇒ 十进制短形式 + 非负数前一个空格」，与 vb6_Str(int32_t) 同一条尾巴：
       I8 走 vb6_CStrLongLong（64 位格式化，不截断）再套 vb6_StrFromNumText。 */
    case (vb6_vartype)VT_I8:  return vb6_VariantString(vb6_StrFromNumText(vb6_CStrLongLong(n.llVal)));
    case (vb6_vartype)VT_I1:  return vb6_VariantString(vb6_Str((int32_t)n.sbVal));
    case (vb6_vartype)VT_UI2: return vb6_VariantString(vb6_Str((int32_t)n.usVal));
    default:            return vb6_VariantString(vb6_Str(vb6_VariantToLong(n)));
    }
}

vb6_VARIANT vb6_StrCompV(vb6_VARIANT s1, BSTR s2, int32_t compare) {
    if (s1.vt == vb6_vtNull) return vb6_VariantNull();
    return vb6_VariantLong(vb6_StrComp(vb6_CStrStrict(s1), s2, compare));
}

// §11.262 (第二百八十刀): Like 的 Null 传播。
// 真机 P296 A1..A3: `"a" Like Null` / `Null Like "a"` / `Null Like Null` 全是 **Null / Err 0**；
// 非 Null 的对照 (A4/A10) 仍走既有的 vb6_Like / vb6_LikeC。两枚操作数各自先按 CStr 宽口径
// 折成串再交匹配核 —— 与发码站改道前交给 vb6_Like 的那两枚串同一个口径，不另立转换。
// 现造的两枚 BSTR 在返回前收回 (与 vb6_InStrV 同一写法)。
vb6_VARIANT vb6_LikeNullV(vb6_VARIANT s, vb6_VARIANT pat, int32_t compare) {
    if (s.vt == vb6_vtNull || pat.vt == vb6_vtNull) return vb6_VariantNull();
    BSTR a = vb6_CStrStrict(s);
    BSTR b = vb6_CStrStrict(pat);
    int16_t r = compare ? vb6_LikeC(a, b, 1) : vb6_Like(a, b);
    vb6_BSTR_Free(a);
    vb6_BSTR_Free(b);
    return vb6_VariantBool((int16_t)(r ? -1 : 0));
}

// C30-11 第七十三刀 (§B221): String 目标收 Variant 右值的唯一出口。
// 读数 (tests/vb6probe/NullFamilyProbe.bas E6/E7/E8): `s = Trim(Null)` / `s = Len(Null)` /
// `s = Null` 在真 VB6 里都是 **94**，且 s **还是赋前的那个值** —— 赋值根本没发生。
// 所以不能套 vb6_CStrStrict 再赋: 它 raise 后交回空串，写进目标就变成「94 + 目标被清空」。
void vb6_BSTR_AssignFromVariant(BSTR* target, vb6_VARIANT src) {
    if (src.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* 目标一字不动 */
    }
    vb6_BSTR_AssignMove(target, vb6_CStr(src));
}

// C30-11 第九十刀: **定长串目标**收 Variant 右值 (UDT `String * N` 字段与模块级 `String * N`)。
// 与 vb6_BSTR_AssignFromVariant 同一口径: Null ⇒ 94 且目标**一字不动**; 其余档先按 vb6_CStr
// 折成串 (与旧的宽松口逐字节相同), 再走定长那两条既有写侧 (右补空格 / 右截断)。
//
// 为什么要单独开出口: 定长串目标以前绕开了严格赋值站 (第七十三/七十四刀那两枚只看普通
// BSTR 槽), 于是 `u.f = CStr(Null)` / `g = Null` 都变成「err=0 + 字段被抹成空格」。
void vb6_FixedStrAssignFromVariant(char* buf, int32_t cap, vb6_VARIANT src) {
    if (src.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* buf 一字不动 */
    }
    BSTR s = vb6_CStr(src);
    vb6_FixedStrAssign(buf, cap, s);
    vb6_BSTR_Free(s);
}

// 模块级 `String * N` (BSTR 模型) 的同一口径: 先把变体折成串, 再 fit 成 N 长度并换进目标;
// Null 那一档 raise 94 后直接返回 —— 目标还是旧值 (不能交 Entry 让调用方 AssignMove 空串)。
void vb6_LSetFromVariant(BSTR* target, int32_t cap, vb6_VARIANT src) {
    if (src.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return;   /* *target 一字不动 */
    }
    BSTR s = vb6_CStr(src);
    BSTR fit = vb6_LSet(s, cap);
    vb6_BSTR_Free(s);
    vb6_BSTR_AssignMove(target, fit);
}