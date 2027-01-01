// vb6rtl_compat.c - VB6 运行时库: 兼容填平家族：P18-D 字符串/指针/格式化函数 + Split/Join 数组-字符串互转
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 2237~2511 行
//   原第 2568~2679 行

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
// P18-D: 兼容性填平 — 字符串/指针/格式化函数
// ============================================================

int32_t vb6_AscW(BSTR s) {
    // C30-11 第八十二刀: 空串 / NULL ⇒ 错误 5（与 vb6_Asc 同族同口径，真机三格意义一样）。
    // 第七十八刀在 vb6_Asc 上踩过的那个坑这里同样存在: 上游 `vb6_CStrStrict(Null)` 报完 94
    // 交回来的也是一只空串 —— `vb6_conv_fail_serial` 仍是当前序号时说明这只是转换失败
    // 交回来的，不再报 5（标记的登记处见 vb6rtl.c 的 vb6_ConvFailMark，`Err.Clear` 清掉）。
    if (!s || vb6_BSTR_Len(s) == 0) {
        if (vb6_conv_fail_serial >= 0 && vb6_conv_fail_serial == vb6_err_serial) return 0;
        vb6_ErrRaiseNumber(5);
        return 0;
    }
    return (int32_t)s[0];  // Unicode code point (same as Asc for BMP)
}

BSTR vb6_ChrW(int32_t code) {
    // §11.267 (第二百八十五刀): ChrW 是**码位口径**，合法域 -32768..65535；
    // twinBASIC 读数：ChrW(-1) = U+FFFF（在域内，不报错）、ChrW(65536) ⇒ Err 5。
    // ChrW(0) 与 Chr(0) 一样是**长度 1** 的字符串 —— 走 vb6_BSTR_FromStr 会被 wcslen 砍成 0。
    if (code < -32768 || code > 65535) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }
    BSTR r = SysAllocStringLen(NULL, 1);
    if (!r) return vb6_BSTR_Empty();
    r[0] = (wchar_t)code;
    r[1] = L'\0';
    return r;
}

int32_t vb6_AscB(BSTR s) {
    // 第八十二刀：与 vb6_AscW / vb6_Asc 同一口径（空串/Empty ⇒ 5，转换失败的空串不再报）。
    if (!s || vb6_BSTR_Len(s) == 0) {
        if (vb6_conv_fail_serial >= 0 && vb6_conv_fail_serial == vb6_err_serial) return 0;
        vb6_ErrRaiseNumber(5);
        return 0;
    }
    // §11.268 (第二百八十六刀): `s[0] & 0xFF` 这一形**经两个参照实现逐格证实**，
    // 它不是「ANSI 首字节」，而是「宽字符的低字节」：
    //   AscB(Chr(255))  = 0xF8F5 & 0xFF = 245   （VB6Mini B02 / TB B02 同）
    //   AscB("€")       = 0x20AC & 0xFF = 172   （B03 / B03 同）
    //   AscB("中")      = 0x4E2D & 0xFF = 45    （B04 / B04 同）
    // 所以本函数**不改**；改了反而不对。
    return (int32_t)(s[0] & 0xFF);  // Low byte of first character
}

BSTR vb6_ChrB(int32_t code) {
    // §11.268 (第二百八十六刀): `ChrB` 的真机结果是**字节串**（byte string）：
    //   VB6Mini: ChrB(255) / ChrB(0) / ChrB(65) 的 Len 都是 **0**，但 AscB(ChrB(255)) = 255
    //            （字节在，只是 String 层的 Len 看不见）；ChrB(321/-1/70000/256) ⇒ Err **6**。
    //   twinBASIC: 同样四格 Err 6，ChrB 返回值是乱码（它这一族本身不健全）。
    // C3 的 String 是 UTF-16、没有字节串这一层，所以 ChrB(n) 落成**一个字符**：
    //   0..255 与 Chr 同口径（CP_ACP 映射），越界档跟随两个参照实现报 **6**（不是 Chr 的 5）。
    // 残留差异（已写明，不粉饰）：ChrB(255) 在 C3 是 Len 1 而参照是 Len 0 —— 字节串无法表达。
    if (code < 0 || code > 255) {
        if (!vb6_ArgConvertFailed()) vb6_ErrRaiseNumber(6);
        return vb6_BSTR_Empty();
    }
    BSTR r = SysAllocStringLen(NULL, 1);
    if (!r) return vb6_BSTR_Empty();
    r[0] = vb6_AcpByteToWchar((unsigned char)code);
    r[1] = L'\0';
    return r;
}

double vb6_Timer(void) {
    SYSTEMTIME st;
    GetLocalTime(&st);
    return (double)st.wHour * 3600.0 + (double)st.wMinute * 60.0 +
           (double)st.wSecond + (double)st.wMilliseconds / 1000.0;
}

BSTR vb6_StrConv(BSTR text, int32_t conversion, int32_t localeID) {
    if (!text) return vb6_BSTR_Empty();
    int32_t len = vb6_BSTR_Len(text);
    if (len == 0) return vb6_BSTR_Empty();

    /* 账 #305 §11.173 (第一百九十刀): 档位校验先于一切。
       TB 读数 (.temp/k189p/TB_StrConv.bas):
         X1  StrConv("abc", vbUnicode + vbUpperCase) -> ERR 5
         X3  StrConv("abc", 999)                     -> ERR 5
       规则: 只认 0..255 那位域; vbUnicode 与 vbFromUnicode 不许同时出现;
       字节重解释两档不许与大小写档同用。改前 999 被 `& 0x3C` 拆成 vbWide+vbHiragana
       走了 LCMapStringEx, 交出全角串 (真机是 ERR 5) —— 那是位域截得太松。
       注: 值那半边仍是旧的 (raise 之后调用方照样拿到空串), 归 §11.173 在册第一條. */
    int32_t caseBits = conversion & 3;
    int32_t byteBits = conversion & 0xC0;
    if ((conversion & ~0xFF) != 0 || byteBits == 0xC0 || (byteBits && caseBits)) {
        vb6_ErrRaiseNumber(5);
        return vb6_BSTR_Empty();
    }

    /* vbUpperCase=1, vbLowerCase=2, vbProperCase=3 - simple wchar transforms */
    if (conversion == 1 || conversion == 2 || conversion == 3) {
        wchar_t* buf = (wchar_t*)malloc((len + 1) * sizeof(wchar_t));
        if (!buf) return vb6_BSTR_Empty();
        memcpy(buf, text, len * sizeof(wchar_t));
        buf[len] = L'\0';
        if (conversion == 1) {
            for (int i = 0; i < len; i++) buf[i] = vb6_FoldUpper(buf[i]);
        } else if (conversion == 2) {
            for (int i = 0; i < len; i++) buf[i] = vb6_FoldLower(buf[i]);
        } else { /* vbProperCase */
            int capNext = 1;
            for (int i = 0; i < len; i++) {
                if (iswspace(buf[i])) { capNext = 1; }
                else if (capNext) { buf[i] = vb6_FoldUpper(buf[i]); capNext = 0; }
                else { buf[i] = vb6_FoldLower(buf[i]); }
            }
        }
        BSTR result = vb6_BSTR_FromStr(buf);
        free(buf);
        return result;
    }

    /* vbWide=4, vbNarrow=8, vbKatakana=16, vbHiragana=32
       Use LCMapStringEx for CJK locale-aware conversions.
       These can be combined (e.g. vbWide+vbKatakana = 4+16 = 20).
       LCMapStringEx flag mapping:
         vbWide     -> LCMAP_FULLWIDTH     (0x00800000)
         vbNarrow   -> LCMAP_HALFWIDTH     (0x00400000)
         vbKatakana -> LCMAP_KATAKANA      (0x00200000)
         vbHiragana -> LCMAP_HIRAGANA      (0x00100000)
    */
    if (conversion & 0x3C) { /* bits 2-5: wide/narrow/katakana/hiragana */
        DWORD mapFlags = 0;
        if (conversion & 4)  mapFlags |= 0x00800000; /* LCMAP_FULLWIDTH */
        if (conversion & 8)  mapFlags |= 0x00400000; /* LCMAP_HALFWIDTH */
        if (conversion & 16) mapFlags |= 0x00200000; /* LCMAP_KATAKANA */
        if (conversion & 32) mapFlags |= 0x00100000; /* LCMAP_HIRAGANA */
        if (mapFlags == 0) return SysAllocStringLen(text, len);

        /* Determine locale name from localeID */
        wchar_t localeName[85];
        if (localeID == 0) localeID = 0x0411; /* default to Japanese */
        if (!LCIDToLocaleName((DWORD)localeID, localeName, 84, 0)) {
            wcscpy(localeName, L"ja-JP"); /* fallback */
        }

        /* First call: get required buffer size */
        int outLen = LCMapStringEx(localeName, mapFlags, text, len, NULL, 0, NULL, NULL, 0);
        if (outLen <= 0) {
            /* LCMapStringEx failed - return original string unchanged */
            return SysAllocStringLen(text, len);
        }

        wchar_t* outBuf = (wchar_t*)malloc((outLen + 1) * sizeof(wchar_t));
        if (!outBuf) return vb6_BSTR_Empty();

        /* Second call: perform the mapping */
        outLen = LCMapStringEx(localeName, mapFlags, text, len, outBuf, outLen, NULL, NULL, 0);
        if (outLen <= 0) {
            free(outBuf);
            return SysAllocStringLen(text, len);
        }
        outBuf[outLen] = L'\0';
        BSTR result = vb6_BSTR_FromStr(outBuf);
        free(outBuf);
        return result;
    }

    /* 账 #305 §11.173 (第一百九十刀): vbUnicode=64 —— 把 BSTR 的 UTF-16LE 字节缓冲
       当 ANSI (CP_ACP) 字节流重解释。TB 读数 S1: StrConv("ABC", vbUnicode) 是
       "A\0B\0C\0" (len 6) —— 正是 A 的 ACP 解码把 ASCII 尾部那个 00 也转成了 U+0000。 */
    if (byteBits == 0x40) {
        int32_t nBytes = len * 2;
        int need = MultiByteToWideChar(CP_ACP, 0, (const char*)text, (int)nBytes, NULL, 0);
        if (need <= 0) return SysAllocStringLen(text, len);
        BSTR out = SysAllocStringLen(NULL, (UINT)need);
        if (!out) return vb6_BSTR_Empty();
        MultiByteToWideChar(CP_ACP, 0, (const char*)text, (int)nBytes, out, need);
        return out;
    }

    /* vbFromUnicode=128 —— 反向: 先窄化成 ACP 字节, 再把字节流当 UTF-16LE 重解释。
       TB 读数 S2: StrConv("ABC", vbFromUnicode) 的 Len 是 1, 内容是 0x4241 ('A','B'
       两个字节) —— 宽字符数取 **floor(字节数/2)**。尾巴那半个字节在 TB 里藏在字节串的
       隐式长度里 (所以 S6 的双重往返还能把那枚 'C' 捞回来), C3 的 String 没有那个字段,
       那两个格归 §11.173 在册第二條。 */
    if (byteBits == 0x80) {
        int need = WideCharToMultiByte(CP_ACP, 0, text, (int)len, NULL, 0, NULL, NULL);
        if (need <= 0) return vb6_BSTR_Empty();
        char* buf = (char*)malloc((size_t)need + 2);
        if (!buf) return vb6_BSTR_Empty();
        WideCharToMultiByte(CP_ACP, 0, text, (int)len, buf, need, NULL, NULL);
        memset(buf + need, 0, 2);
        int32_t wcount = (int32_t)(need / 2);
        BSTR out = SysAllocStringLen(NULL, (UINT)wcount);
        if (!out) { free(buf); return vb6_BSTR_Empty(); }
        if (wcount > 0) memcpy(out, buf, (size_t)wcount * sizeof(wchar_t));
        free(buf);
        return out;
    }

    /* conversion == 0 与其余未列档: 原样 (TB 读数 C4: StrConv("abc", 0) = "abc") */
    (void)localeID;
    return SysAllocStringLen(text, len);
}

/* ============================================================
 * StrConv -> Byte() 语义 (twinbasic 兼容)
 * ============================================================ */

/* String -> Byte(): 复制 BSTR 原始 UTF-16LE 内存字节。
 * 例: "一二" (U+4E00, U+4E8C) -> 00 4E 8C 4E */
struct vb6_SafeArray1D* vb6_StringToByteArray(BSTR text) {
    if (!text) return NULL;
    int32_t wlen = (int32_t)SysStringLen(text);
    if (wlen <= 0) return NULL;
    int32_t byteCount = wlen * 2;
    struct vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(vb6_sa_byte, 0, byteCount - 1);
    if (!arr || !arr->data) return arr;
    /* Fix 140: 逻辑长度不变 (count = byteCount), 但数据缓冲多分配 2 字节并清零,
     * 使 StrPtr(arr) 可当 null 结尾宽字符串使用 —— LabelPlus.ctl 用
     * GdipMeasureString/GdipAddPathString(StrPtr(m_Caption), -1, ...). */
    void* grown = realloc(arr->data, (size_t)byteCount + 2);
    if (grown) arr->data = grown;
    memcpy(arr->data, text, (size_t)byteCount);
    if (grown) memset((char*)arr->data + byteCount, 0, 2);
    return arr;
}

/* Fix 140: Byte() -> BSTR — 把数组数据当作 UTF-16LE 宽字符串还原.
 * 与 vb6_StringToByteArray 互逆 (原始内存字节, 不做 ANSI 转码). */
BSTR vb6_ByteArrayToString(struct vb6_SafeArray1D* arr) {
    if (!arr || !arr->data || arr->count <= 0) return vb6_BSTR_Empty();
    int32_t wcCount = arr->count / 2;
    const wchar_t* p = (const wchar_t*)arr->data;
    while (wcCount > 0 && p[wcCount - 1] == 0) wcCount--;   /* 去掉 0 结尾 */
    if (wcCount <= 0) return vb6_BSTR_Empty();
    BSTR result = SysAllocStringLen(NULL, (UINT)wcCount);
    if (!result) return vb6_BSTR_Empty();
    memcpy(result, arr->data, (size_t)wcCount * sizeof(wchar_t));
    return result;
}

/* Fix 140: StrPtr(Byte()) — 返回数组数据指针 (而非 SafeArray1D* 结构体指针). */
void* vb6_SafeArrayDataPtr(struct vb6_SafeArray1D* arr) {
    return arr ? arr->data : NULL;
}

/* Fix 140: Variant -> Byte() 数组.
 * Variant 持数组       -> 直接返回其 parray (与 vb6_VariantToSafeArray1D 同);
 * Variant 持字符串 BSTR -> 按 VB6 语义复制为字节数组 (原始 UTF-16LE 字节);
 * 其余 (Empty/Null/标量) -> NULL.
 * 场景: LabelPlus.ctl `m_Caption = .ReadProperty("Caption", Ambient.DisplayName)`
 * — PropertyBag 中 Caption 存的是字符串, 必须转成字节数组, 否则 UBound/StrPtr
 * 读不到内容, 右侧 "Venta diaria"/"USD $532.00" 卡片空白. */
struct vb6_SafeArray1D* vb6_VariantToByteArray(vb6_VARIANT v) {
    if ((v.vt & vb6_vtArray) && v.parray) {
        return v.parray;
    }
    if (v.vt == vb6_vtBSTR && v.bstrVal) {
        return vb6_StringToByteArray(v.bstrVal);
    }
    return NULL;
}

/* Fix 140: COM调用结果 -> Byte() 数组.
 * vb6_ComCall 返回 Windows VARIANT*; 用 vb6_VariantFromComResult 深转换并把
 * 内容所有权转移走 (BSTR/SAFEARRAY), 然后按 Byte() 语义解封. */
struct vb6_SafeArray1D* vb6_ComCallByteArray(void* disp, const wchar_t* methodName,
                                             void* args, int32_t argc) {
    void* pv = vb6_ComCall(disp, methodName, args, argc);
    if (!pv) return NULL;
    /* 注意: vb6_VariantFromComResult 内部已 VariantClear(pv) + free(pv)
     * (它"消耗" VARIANT* 所有权 — 见 vb6rtl_com.c)，此处绝不能再 free(pv),
     * 否则 double-free → STATUS_HEAP_CORRUPTION。 */
    vb6_VARIANT v = vb6_VariantFromComResult(pv);
    return vb6_VariantToByteArray(v);
}

/* StrConv(s, conversion) -> Byte() */
struct vb6_SafeArray1D* vb6_StrConvToByteArray(BSTR text, int32_t conversion, int32_t localeID) {
    if (!text) return NULL;
    int32_t wlen = (int32_t)SysStringLen(text);
    if (wlen <= 0) return NULL;

    if (conversion == 128) {
        /* vbFromUnicode: Unicode -> 系统 ANSI/GBK 字节。
         * 例: "一二" -> D2 BB B6 FE */
        int ansiLen = WideCharToMultiByte(CP_ACP, 0, text, wlen, NULL, 0, NULL, NULL);
        if (ansiLen <= 0) return NULL;
        struct vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(vb6_sa_byte, 0, ansiLen - 1);
        if (!arr || !arr->data) return arr;
        WideCharToMultiByte(CP_ACP, 0, text, wlen, (char*)arr->data, ansiLen, NULL, NULL);
        return arr;
    }

    if (conversion == 64) {
        /* vbUnicode: 怪癖 -- 把 BSTR 的原始内存字节当成 ANSI/GBK 文本解码,
         * 再重建 UTF-16LE 字节。例: 原始 00 4E 8C 4E -> 00 00 4E 00 68 5B */
        int rawBytes = wlen * 2;
        char* raw = (char*)malloc((size_t)rawBytes);
        if (!raw) return NULL;
        memcpy(raw, text, (size_t)rawBytes);
        int wcCount = MultiByteToWideChar(CP_ACP, 0, raw, rawBytes, NULL, 0);
        if (wcCount <= 0) { free(raw); return NULL; }
        struct vb6_SafeArray1D* arr = vb6_SafeArrayCreate1D(vb6_sa_byte, 0, wcCount * 2 - 1);
        if (!arr || !arr->data) { free(raw); return arr; }
        MultiByteToWideChar(CP_ACP, 0, raw, rawBytes, (wchar_t*)arr->data, wcCount);
        free(raw);
        return arr;
    }

    (void)localeID;
    /* 其他转换模式退化为原始内存复制 */
    return vb6_StringToByteArray(text);
}

/* Byte() -> BSTR: 反向转换, 供 s = StrConv(ba, vbUnicode) */
BSTR vb6_StrConvFromByteArray(struct vb6_SafeArray1D* arr, int32_t conversion, int32_t localeID) {
    if (!arr || !arr->data || arr->count <= 0) return vb6_BSTR_Empty();
    (void)localeID;

    if (conversion == 64) {
        /* vbUnicode: ANSI/GBK 字节 -> Unicode BSTR */
        const char* bytes = (const char*)arr->data;
        int byteCount = arr->count;
        int wcCount = MultiByteToWideChar(CP_ACP, 0, bytes, byteCount, NULL, 0);
        if (wcCount <= 0) return vb6_BSTR_Empty();
        BSTR result = SysAllocStringLen(NULL, wcCount);
        if (!result) return vb6_BSTR_Empty();
        MultiByteToWideChar(CP_ACP, 0, bytes, byteCount, result, wcCount);
        return result;
    }

    if (conversion == 128) {
        /* vbFromUnicode: UTF-16LE 字节 -> ANSI/GBK 字节串 (以 BSTR 承载单字节) */
        int wcCount = arr->count / 2;
        if (wcCount <= 0) return vb6_BSTR_Empty();
        int ansiLen = WideCharToMultiByte(CP_ACP, 0, (const wchar_t*)arr->data, wcCount,
                                          NULL, 0, NULL, NULL);
        if (ansiLen <= 0) return vb6_BSTR_Empty();
        char* ansi = (char*)malloc((size_t)ansiLen);
        if (!ansi) return vb6_BSTR_Empty();
        WideCharToMultiByte(CP_ACP, 0, (const wchar_t*)arr->data, wcCount,
                            ansi, ansiLen, NULL, NULL);
        BSTR result = SysAllocStringLen(NULL, ansiLen);
        if (!result) { free(ansi); return vb6_BSTR_Empty(); }
        for (int i = 0; i < ansiLen; i++) result[i] = (wchar_t)(unsigned char)ansi[i];
        free(ansi);
        return result;
    }

    return vb6_BSTR_Empty();
}

/* b981: UDT 内联定长 Byte 数组 (uint8_t field[N]) -> BSTR.
 * 与 vb6_StrConvFromByteArray 同语义, 但首参是裸字节缓冲, 长度由调用点按
 * 数组声明宽度给出; 不能把裸数组地址当 SafeArray1D* 读 descriptor。 */
BSTR vb6_StrConvFromFixedBytes(const uint8_t* data, int32_t byteCount,
                               int32_t conversion, int32_t localeID) {
    if (!data || byteCount <= 0) return vb6_BSTR_Empty();
    (void)localeID;

    if (conversion == 64) {
        int wcCount = MultiByteToWideChar(CP_ACP, 0, (const char*)data, byteCount, NULL, 0);
        if (wcCount <= 0) return vb6_BSTR_Empty();
        BSTR result = SysAllocStringLen(NULL, (UINT)wcCount);
        if (!result) return vb6_BSTR_Empty();
        MultiByteToWideChar(CP_ACP, 0, (const char*)data, byteCount, result, wcCount);
        return result;
    }

    if (conversion == 128) {
        int wcCount = byteCount / 2;
        if (wcCount <= 0) return vb6_BSTR_Empty();
        wchar_t* wtmp = (wchar_t*)malloc((size_t)wcCount * sizeof(wchar_t));
        if (!wtmp) return vb6_BSTR_Empty();
        memcpy(wtmp, data, (size_t)wcCount * sizeof(wchar_t));
        int ansiLen = WideCharToMultiByte(CP_ACP, 0, wtmp, wcCount, NULL, 0, NULL, NULL);
        if (ansiLen <= 0) { free(wtmp); return vb6_BSTR_Empty(); }
        char* ansi = (char*)malloc((size_t)ansiLen);
        if (!ansi) { free(wtmp); return vb6_BSTR_Empty(); }
        WideCharToMultiByte(CP_ACP, 0, wtmp, wcCount, ansi, ansiLen, NULL, NULL);
        free(wtmp);
        BSTR result = SysAllocStringLen(NULL, (UINT)ansiLen);
        if (!result) { free(ansi); return vb6_BSTR_Empty(); }
        for (int i = 0; i < ansiLen; i++) result[i] = (wchar_t)(unsigned char)ansi[i];
        free(ansi);
        return result;
    }

    return vb6_BSTR_Empty();
}


// <vbeclipse>: 按 elemType 读"字符串数组"的一个槽位。VB6 里 Join/Filter 的源数组必须是
// 字符串数组 —— 可以是 `Dim s() As String` (槽 = BSTR), 也可以是 `Array("a","b")` 这种
// Variant 数组 (槽 = 16 字节 vb6_VARIANT)。此前两处都无条件 `VB6_SA_AT(BSTR, …)` 取槽,
// 对 Variant 数组就把 VARIANT 的头 8 字节当 BSTR 指针用 → 解引用垃圾 → 0xC0000005
// (实测 `Join(Array("abc","xyz"), "|")` 直接段错误)。
// 元素不是字符串 ⇒ 与 VB6 一致抛 13 (Type mismatch): 有 On Error 走它的处理器,
// 没有则 vb6_ErrRaise 的未处理路径报错退出 (同 vb6_UBound 的 rev2 约定)。
static BSTR vb6_SA_ReadStrAt(struct vb6_SafeArray1D* arr, int32_t index) {
    void* slot = (char*)arr->data + (size_t)(index - arr->lBound) * (size_t)arr->elemSize;
    if (arr->elemType == vb6_sa_bstr) return *(BSTR*)slot;
    if (arr->elemType == vb6_sa_variant) {
        vb6_VARIANT* v = (vb6_VARIANT*)slot;
        if (v->vt == vb6_vtEmpty) return vb6_BSTR_Empty();
        if (v->vt == vb6_vtBSTR) return v->bstrVal;
    }
    vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Type mismatch"));
    return NULL;  /* 不可达: vb6_ErrRaise 必 longjmp 或 ExitProcess */
}

// ============================================================
// Join 的元素→字符串（VB6 口径，读数 .temp/join/oracle_join.vbs 23 条）
//   数值/布尔/日期/货币/字节 → 与 CStr 同一套（vb6_CStr）
//   Empty → ""；字符串 → 原值；Null 元素 → 13；对象元素 → 450；数组元素 → 13
// 返回的串若为现造（*owned=1）由调用方释放。
// 与上面 vb6_SA_ReadStrAt 分开的理由: 那个是 Filter 的旧口径（只吃字符串/Empty），
// 本函数是 Join 的 VB6 口径（全类型按 CStr 转）。两边已验证的真读数不同，不合并。
// ============================================================
static BSTR vb6_SA_ReadJoinStrAt(struct vb6_SafeArray1D* arr, int32_t index, int32_t* owned) {
    if (owned) *owned = 0;
    void* slot = (char*)arr->data + (size_t)(index - arr->lBound) * (size_t)arr->elemSize;
    if (arr->elemType == vb6_sa_bstr) return *(BSTR*)slot;

    vb6_VARIANT v;
    memset(&v, 0, sizeof(v));
    if (arr->elemType == vb6_sa_variant) {
        v = *(vb6_VARIANT*)slot;
        if (v.vt == vb6_vtEmpty) return vb6_BSTR_Empty();
        if (v.vt == vb6_vtBSTR) return v.bstrVal ? v.bstrVal : vb6_BSTR_Empty();
        if (v.vt == vb6_vtNull) {  /* §11.246: 真机 P407 K2/K3 ⇒ 94（旧读数 J09 的 13 是 VBScript 口径） */
            vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Invalid use of Null"));
            return NULL;
        }
        if (v.vt & vb6_vtArray) {  /* 实测 J22: 元素又是数组 → 13 */
            vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Type mismatch"));
            return NULL;
        }
        if (v.vt == vb6_vtDispatch || v.vt == VT_UNKNOWN) {  /* 实测 J21: 对象元素 → 450 */
            vb6_ErrRaise(450, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Wrong number of arguments or invalid property assignment"));
            return NULL;
        }
    } else {
        /* 类型化数组（Long()/Integer()/Double()/Byte()/Boolean()/Currency()/Date()）
         * 实测 T1..T4：真引擎一律按值转文本，不报错。按 elemType 造一枚等价 Variant，
         * 其余交给 CStr —— 打印口径与 CStr 保持单一主人。 */
        switch (arr->elemType) {
            case vb6_sa_int:      v.vt = vb6_vtInteger;  v.iVal = *(int16_t*)slot; break;
            case vb6_sa_long:     v.vt = vb6_vtLong;     v.lVal = *(int32_t*)slot; break;
            case vb6_sa_byte:     v.vt = vb6_vtByte;     v.bVal = *(uint8_t*)slot; break;
            case vb6_sa_bool:     v.vt = vb6_vtBoolean;  v.boolVal = *(int16_t*)slot; break;
            case vb6_sa_single:   v.vt = vb6_vtSingle;   v.fltVal = *(float*)slot; break;
            case vb6_sa_double:   v.vt = vb6_vtDouble;   v.dblVal = *(double*)slot; break;
            case vb6_sa_currency: v.vt = vb6_vtCurrency; v.cyVal = *(int64_t*)slot; break;
            /* 账 §11.181: Date 元素以前落 default → 13 / 空串; 真机按日期文本输出 */
            case vb6_sa_date:     v.vt = vb6_vtDate;     v.dblVal = *(double*)slot; break;
            default:
                vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                             vb6_BSTR_FromStr(L"Type mismatch"));
                return NULL;
        }
    }
    if (owned) *owned = 1;
    return vb6_CStr(v);
}

// ============================================================
// Filter 的元素口径（读数 .temp/filt/oracle_filt.vbs F1..F15）
//   F1/F3/F5/F6/F12 命中判定按**文本**（与 CStr 同一套），结果数组是 Variant 数组，
//                    逐元素保留自己的档：Integer 2 / Double 5 / Boolean 11 / Empty 0 /
//                    混排时各元素各自不变（F6 = 2,8）。
//   F13  Null 元素**不报错**，只是不参与命中。
//   F7   零命中 ⇒ LBound 0 / UBound -1。
//   F11  源非数组 ⇒ 13。
// 与 vb6_SA_ReadStrAt（旧口径：只吃字符串/Empty，其余抛 13）分开 —— 真读数不同，不合并。
// ============================================================
static BSTR vb6_SA_ReadFilterText(struct vb6_SafeArray1D* arr, int32_t index,
                                  int32_t* owned, int32_t* hasText) {
    if (owned) *owned = 0;
    if (hasText) *hasText = 1;
    void* slot = (char*)arr->data + (size_t)(index - arr->lBound) * (size_t)arr->elemSize;
    if (arr->elemType == vb6_sa_bstr) return *(BSTR*)slot;

    vb6_VARIANT v;
    memset(&v, 0, sizeof(v));
    if (arr->elemType == vb6_sa_variant) {
        v = *(vb6_VARIANT*)slot;
        if (v.vt == vb6_vtEmpty) return vb6_BSTR_Empty();
        if (v.vt == vb6_vtBSTR) return v.bstrVal ? v.bstrVal : vb6_BSTR_Empty();
        // §11.246: 真机 P408 K16/K17 + P409 L5/L7 ⇒ Null 元素是 94（旧注释 F13 的“不报错”
        // 是 VBScript 口径）；元素本身是数组 ⇒ 13（P411 N8）。对象元素未量，仍按“无文本”。
        if (v.vt == vb6_vtNull) {
            vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Invalid use of Null"));
            return NULL;
        }
        if (v.vt & vb6_vtArray) {
            vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Type mismatch"));
            return NULL;
        }
        if (v.vt == vb6_vtDispatch || v.vt == VT_UNKNOWN) {
            // §11.251 (第二百六十九刀): 对象元素 ⇒ **450**（真机 P262 O1:
            //   `Filter(Array(New Collection, "a"), "a")` 报 450，目标不动）。
            //   旧形静默当"无文本"、只把 "a" 过滤出来（读数 UB=0|[a]/0）。
            if (hasText) *hasText = 0;
            vb6_ErrRaise(450, vb6_BSTR_FromStr(L"VBA.Information"),
                         vb6_BSTR_FromStr(L"Wrong number of arguments or invalid property assignment"));
            return NULL;
        }
    } else {
        switch (arr->elemType) {
            case vb6_sa_int:      v.vt = vb6_vtInteger;  v.iVal = *(int16_t*)slot; break;
            case vb6_sa_long:     v.vt = vb6_vtLong;     v.lVal = *(int32_t*)slot; break;
            case vb6_sa_byte:     v.vt = vb6_vtByte;     v.bVal = *(uint8_t*)slot; break;
            case vb6_sa_bool:     v.vt = vb6_vtBoolean;  v.boolVal = *(int16_t*)slot; break;
            case vb6_sa_single:   v.vt = vb6_vtSingle;   v.fltVal = *(float*)slot; break;
            case vb6_sa_double:   v.vt = vb6_vtDouble;   v.dblVal = *(double*)slot; break;
            case vb6_sa_currency: v.vt = vb6_vtCurrency; v.cyVal = *(int64_t*)slot; break;
            case vb6_sa_date:     v.vt = vb6_vtDate;     v.dblVal = *(double*)slot; break;  /* 账 §11.181 */
            default:
                if (hasText) *hasText = 0;
                return vb6_BSTR_Empty();
        }
    }
    if (owned) *owned = 1;
    return vb6_CStr(v);
}

// 拷贝命中元素用：把源元素读成一枚 Variant（类型化数组按自己的档装，Variant 数组原样借出）。
static void vb6_SA_ReadVariantAt(struct vb6_SafeArray1D* arr, int32_t index, vb6_VARIANT* out) {
    void* slot = (char*)arr->data + (size_t)(index - arr->lBound) * (size_t)arr->elemSize;
    memset(out, 0, sizeof(*out));
    if (arr->elemType == vb6_sa_variant) { *out = *(vb6_VARIANT*)slot; return; }
    if (arr->elemType == vb6_sa_bstr) { out->vt = vb6_vtBSTR; out->bstrVal = *(BSTR*)slot; return; }
    switch (arr->elemType) {
        case vb6_sa_int:      out->vt = vb6_vtInteger;  out->iVal = *(int16_t*)slot; break;
        case vb6_sa_long:     out->vt = vb6_vtLong;     out->lVal = *(int32_t*)slot; break;
        case vb6_sa_byte:     out->vt = vb6_vtByte;     out->bVal = *(uint8_t*)slot; break;
        case vb6_sa_bool:     out->vt = vb6_vtBoolean;  out->boolVal = *(int16_t*)slot; break;
        case vb6_sa_single:   out->vt = vb6_vtSingle;   out->fltVal = *(float*)slot; break;
        case vb6_sa_double:   out->vt = vb6_vtDouble;   out->dblVal = *(double*)slot; break;
        case vb6_sa_currency: out->vt = vb6_vtCurrency; out->cyVal = *(int64_t*)slot; break;
        case vb6_sa_date:     out->vt = vb6_vtDate;     out->dblVal = *(double*)slot; break;  /* 账 §11.181 */
        default: out->vt = vb6_vtEmpty; break;
    }
}

// 源指针能不能安全当 vb6_SafeArray1D* 用。
// 为什么要问：发码对"非数组实参"不一定做转换 —— 实测 `Filter(5, "x")` 发成
// `vb6_Filter(5, ...)`（把整数当指针），旧写法直接 `source->lBound` → 0xC0000005。
// 真正的口径（非数组 ⇒ 13 / Null ⇒ 94）应该由"Variant → 数组"那一站答，
// 那站在本刀范围外（ai/039 §11.35 遗留 1）；这里只把野指针兜成 13，不崩。
static int vb6_FilterSourceUsable(struct vb6_SafeArray1D* source) {
    if (!source) return 0;
#ifdef _MSC_VER
    __try {
        volatile int32_t lb = source->lBound;
        volatile int32_t ub = source->uBound;
        volatile int32_t et = source->elemType;
        (void)lb; (void)ub; (void)et;
        return 1;
    } __except (EXCEPTION_EXECUTE_HANDLER) {
        return 0;
    }
#else
    return 1;
#endif
}

struct vb6_SafeArray1D* vb6_Filter(struct vb6_SafeArray1D* source, BSTR match, int32_t include, int32_t compare) {
    if (!vb6_FilterSourceUsable(source)) {
        // 非数组 / 标量源 ⇒ 13（真机 P407 F11 Filter(5,"x") / F1/F2/F9）。
        // §11.246: Null 源**也是 13**（真机 P408 K7..K9），不是旧注释里猜的 94 ——
        // 94 只出现在 Null 匹配串（P407 F4）与 Null 元素（K16/K17）上，那两档各自有出口。
        // 宁可抛 13 也不返回 NULL：旧写法返回 NULL 后调用点直接崩
        // （实测 F11 之后进程退出码 1）。
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return NULL;  /* 不可达: vb6_ErrRaise 必 longjmp 或 ExitProcess */
    }
    // <vbeclipse>: VB6 的 Filter 只吃**字符串数组** —— String() 数组 (vb6_sa_bstr) 或
    // Array("a","b") 这种 Variant 数组 (槽是 16 字节 vb6_VARIANT)。旧代码无条件按
    // BSTR* 取槽, 对 Variant 数组就把 VARIANT 的前 8 字节当指针用 → 垃圾 → 崩溃。
    // 命中判定走共用查找核 vb6_TextFind ⇒ vbTextCompare 时大小写不敏感。
    // §11.246 (第二百六十四刀): 元素口径 —— Null 元素 ⇒ 94、数组元素 ⇒ 13
    // （真机 P408 K16/K17、P409 L5/L7、P411 N8）；旧注释 F13 说的"不报错"是 VBScript 口径。
    // 匹配串是 Null 时 **先于** 源形状报 94（真机 P409 L6）—— 那条由调用点的强转先发。
    if (source->cDims != 1) {
        // §11.246: 多维源 ⇒ 13（真机 P408 K18；旧形静默返回空数组）。
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return NULL;  /* 不可达 */
    }
    // §11.251 (第二百六十九刀): 源的元素类型只认 String()/Variant()。
    //   真机 P264 A9: `Dim la(2) As Long` 的 `Filter(la, "1")` ⇒ **13**，目标不动；
    //   旧形把 Long 元素按 CStr 判命中，静默交出 [1] —— 真机根本不看内容。
    //   注意与 Join 的门不同号：同一枚 Long() 源，Join 报 5（P263 K1）、Filter 报 13。
    //   返回空 1D 数组而不是 NULL: `On Error Resume Next` 下 vb6_ErrRaise 只记号不跳转
    //   （见 vb6_VariantToSafeArray1DStrict 那段注释），NULL 会让 `UBound(Filter(...))` 再报 9
    //   把 13 盖掉。
    if (source->elemType != vb6_sa_bstr && source->elemType != vb6_sa_variant) {
        vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Type mismatch"));
        return vb6_SafeArrayCreate1D(vb6_sa_variant, 0, -1);
    }
    int32_t wantInclude = (include != 0) ? 1 : 0;  // VB6 的 True = -1, 按非零归一
    int32_t matchIsEmpty = (match != NULL && vb6_BSTR_Len(match) == 0);  // 实测 F8: 空匹配串 ⇒ 全命中
    /* First pass: count matching elements */
    int32_t matchCount = 0;
    for (int32_t i = source->lBound; i <= source->uBound; i++) {
        int32_t owned = 0, hasText = 0;
        BSTR elem = vb6_SA_ReadFilterText(source, i, &owned, &hasText);
        int32_t found = 0;
        if (hasText && match) {
            if (matchIsEmpty) { found = 1; }
            else if (vb6_TextFind(elem, match, 0, compare) >= 0) { found = 1; }
        }
        if (owned) vb6_BSTR_Free(elem);
        if (found == wantInclude) matchCount++;
    }
    /* Create result array */
    // 零命中 ⇒ VB6 的空数组: uBound = -1 (与 vb6_ArrayCreate(0)/Split 同形),
    // 旧写法夹到 0 ⇒ 凭空多出一个幻影元素, `UBound(x)+1` 读出 1。
    // 结果档: 源是 BSTR 数组 ⇒ BSTR 结果(既有口径, 零回归);
    // 其余(Variant 数组 / 类型化数组) ⇒ Variant 结果, 逐元素保子类型(读数 F1/F3/F5/F6/F12)。
    int32_t resVariant = (source->elemType != vb6_sa_bstr);
    struct vb6_SafeArray1D* result = vb6_SafeArrayCreate1D(
        resVariant ? vb6_sa_variant : vb6_sa_bstr, 0, matchCount - 1);
    if (!result) return NULL;
    /* Second pass: copy matching elements — 判定必须与计数段同一个谓词 */
    int32_t idx = 0;
    for (int32_t i = source->lBound; i <= source->uBound; i++) {
        int32_t owned = 0, hasText = 0;
        BSTR elem = vb6_SA_ReadFilterText(source, i, &owned, &hasText);
        int32_t found = 0;
        if (hasText && match) {
            if (matchIsEmpty) { found = 1; }
            else if (vb6_TextFind(elem, match, 0, compare) >= 0) { found = 1; }
        }
        if (found == wantInclude) {
            if (resVariant) {
                vb6_VARIANT tmp;
                vb6_SA_ReadVariantAt(source, i, &tmp);
                vb6_VariantCopy(&VB6_SA_AT(vb6_VARIANT, result, idx + result->lBound), &tmp);
            } else {
                VB6_SA_AT(BSTR, result, idx + result->lBound) = elem ? SysAllocString(elem) : vb6_BSTR_Empty();
            }
            idx++;
        }
        if (owned) vb6_BSTR_Free(elem);
    }
    return result;
}

// StrPtr 的空串口径 (BalloonTooltips 家族修正; 原"按长度判空"推翻).
//
// VB6 的 StrPtr **不是**按长度判的: 它答的是 BSTR 的数据地址, 唯一答 0 的是
// vbNullString (空指针)。空串 `""` 是一枚真的零长 BSTR ⇒ 答**非 0**地址。
// 官方文档与 VB6 生态唯一的"区分空串/null 串"手段就是它:
//   StrPtr(vbNullString) = 0, StrPtr("") != 0
//   (Microsoft "Chapter 6: Strings"; classicvb.net 的 VarPtr/StrPtr/ObjPtr 文档:
//    "StrPtr is also the only way to tell the different between an empty string (\"\")
//     and a null string (vbNullString)")
//
// 为什么这条必须改 (实测, 不许猜):
//   BalloonTooltips 夹具的 cTT.cls 建完 tooltip 有
//       SetWindowTheme hWndTT, StrPtr(sEmpty), StrPtr(sEmpty)
//   其中 sEmpty 是 `Const sEmpty As String = ""`。参考 VB6 产物里这一句让 uxtheme
//   **关掉**视觉样式 ⇒ 气泡按经典程序画, 底色就是 TTM_SETTIPBKCOLOR 设的值
//   (#FFFFE1/#00FFFF/#FFFF00/#00FF00)。C3 若把零长 BSTR 折成 NULL, 实际调用是
//   SetWindowTheme(hTT, NULL, NULL) ⇒ comctl32 v6 保留视觉样式 ⇒ 白底、尺寸 +8px、
//   lfQuality=5(ClearType); 同进程读 TTM_GETTIPBKCOLOR/GETTIPTEXTCOLOR/WM_GETFONT
//   两产物**完全相同**, 唯一差的就是这张主题皮。
//
// 配套口径 (同一刀): 未赋值的 String / `vbNullString` 现在由发码侧答 NULL
// (defaultValue(String) 与 vbnullstring 字面量都发 NULL), `s = ""` 是赋值 ⇒ 仍是
// 非 0 的零长 BSTR。这样 `If StrPtr(s) = 0` 判"省略/未赋值"的老写法照旧成立。
// ⚠ 判空**不能**看首字符: `String$(n, vbNullChar)` 首字符就是 NUL 但长度非 0, StrPtr 必须非 0
//   —— 本实现根本不看内容, 天然成立。
void* vb6_StrPtr(BSTR s) {
    return (void*)s;  // 只有 NULL(vbNullString) 答 0; BSTR 指针本身就是数据地址
}

// 账 #305 §B180 (第六十九刀): StrPtr 收 **Variant** 时借槽里那枚 BSTR。
// 发码侧原来走 `vb6_StrPtr(vb6_VariantToString(v))`，而 `vb6_VariantToString` 的定义就一句
// `return vb6_CStr(v)` (vb6rtl.c:484) = `vb6_Format(x, NULL, 1, 1)` (vb6rtl_conv.c:253)
// ⇒ 每次调用**现造一枚新 BSTR** 把地址交出去，那枚串没人回收。实测 (`.build/k69sp`，
// 18000 次减去同形状普通 String 的零分配基线窗) = x64 1089536 / x86 909312 字节，
// 而真语料里这一形有 18 份文件 41 处，全坐在 Win32 的指针交接位上
// (`lpszIcon` / `pszText` / `CreateWindowExW` / `FindFirstFileW` / `VarI8FromStr` / `dwTypeData`)。
// 这一枚只在「`vt` 已是串」那一档改借 —— 空串/NULL 仍由上面的 `vb6_StrPtr` 统一答 0，
// 与账 #257 第十三层那条口径一字不差。⚠ **其余各档照旧 mint**：非串的 Variant 交给 StrPtr
// 本来就是「按串算」的强制转换 (VB6 那三枚指针函数是 undocumented，运行时里 `StrPtr` 那格的
// 形参声明就是 `[in] BSTR`)，那一档漏的那枚临时串归 §B164 形① 的带权临时量名单，不在本刀撤。
void* vb6_StrPtrVar(vb6_VARIANT v) {
    if (v.vt == (uint16_t)vb6_vtBSTR) return vb6_StrPtr(v.bstrVal);
    return vb6_StrPtr(vb6_CStr(v));
}

/* 账 #305 第三百八十六刀 ③ (UC 自指 vtable 自省安全桩):
 * VB6 native 的 self-subclasser 族 (Paul_Caton/LaVolpe, 见 CheckBoxCombo.ctl / ucSegmentedControl.ctl
 * 等) 用 `RtlMoveMemory VarPtr(nAddr), ObjPtr(Me), 4` 把 `Me` 结构的**首字**当 VB6 原生类
 * vtable 指针读, 再 `zProbe nAddr + &H1C / 6F8 / 710 / 7A4` 扫方法签名 (字节 0x33 INT3 /
 * 0xE9 JMP rel32)。C3 的 UC 类实例 (`vb6_cls_X*`) 首字段是 `__comObj` (P6.6.3 惰性 COM
 * wrapper 反指针, New 时空) —— 结构体本身不是 vtable、且 New 时首格 NULL。
 *
 * 结果: `nAddr = *(void**)me = NULL` → `nAddr + 0x1C = 0x1C` → 探读 AV (read faultAddr=0x1C,
 * 实测 CheckBoxCombo demo UserControl_ReadProperties → DoSubclass → ssc_Subclass → zAddressOf,
 * 也即 IPAO 那族 cgen_expr_call_arg_variant.inc:884 用同一条口径的先例)。
 *
 * 这一刀不动 UC 类布局、不改 wrapper 惰性创建 —— 只在 `vb6_ObjPtr` 里加一条:
 *   - 若入参非空 + 首 dword 为 0 (即"裸 UC 类实例、wrapper 尚未建立") + `vb6_uc_findByInstance`
 *     命中 (确是已登记 UC 实例) → 交回一枚**共享的、只读、足够大**的静态"safe-scan 区" —— 首
 *     dword 反指回区内、其余全零。让 memcpy 出来的 nAddr 非零、可读、所有 zProbe 落 8 dword
 *     全 0 → 不匹配方法签名 → zAddressOf 优雅返 0 → ssc_Subclass `nAddr=0 → Exit Function`
 *     (VB6 里"找不到回调方法"的既有分支), demo 的 combo 会显示、只是不走自子类 (与 VB6 语义
 *     有差, 但不崩)。
 *   - 普通 Class 模块实例 (`New C445` / b445 W11 那条)、真 IDispatch wrapper、首字非 0 → 原样
 *     返回, 存量语义零改动 (CI 首跑用宽判据把 b445 W11-n 从 7 打成 0, 就是这个理由收窄)。
 * 已知偏差: 后续若 VB6 侧真把 ObjPtr 结果当 vtable 派发 (DispCallFunc 直接调), 会得到 stub
 * 的假"vtable" → 崩到别处; 但这一族在 VB6 里就靠"扫字节匹配签名"守门 (zProbe 全 0 miss),
 * stub 只喂"扫不到"的答案, 不喂"派发到错地址"的答案。IPAO 那一族 (InitIPAO/SetIPAO) 已在
 * 发码侧走 `(void*)0` 兜底 (账 #305 第一百七十四刀), 与本次 RTL 兜底互不重叠。 */
extern void* vb6_uc_findByInstance(const void* inst);  /* vb6forms_uc (uc_host.c) — 只比指针 */
/* 账 #305 第四百刀 (VBFlexGridDemo x64 崩修): 元素类型从前写死 `uint32_t`。#386 立桩时只喂
 * VB6 self-subclasser 那一族, 它按 **4 字节** memcpy 读首 dword (x86 指针本就 32 位, 装得下),
 * 于是 x86 一切正常。但 VTableHandle.bas 那一族按 **PTR_SIZE(=8 on x64)** 读: 
 *   `CopyMemory OriginalVTableControl, ByVal ObjPtr(Me), 8` 读出 8 字节 = [低32=桩自指截断值 |
 *   高32=桩[1]=0] → OriginalVTableControl 高位 dword 归零 → 随后 `CopyMemory ..., ByVal
 *   OriginalVTableControl, 3*PTR_SIZE` 从 0x00000000_xxxxxxxx 读 → 64 位进程里未映射 → AV →
 *   回调里升级成 0xC000041D (实测 VBFlexGridDemo UserControl_Initialize, 与最小夹具 b400 同签名)。
 * 桩槽改 **uintptr_t** (x64=8/x86=4): 首槽自指交回完整指针, 8/24 字节读全落在桩区内 (其余格 0 →
 * zProbe/vtable 扫描照旧 miss, 与 #386 语义一致)。[0x200] 元素 ⇒ x64 区 0x1000 字节 ≥ VB6
 * zProbe 上界 nAddr+0x7A4+0x20 与 VTableHandle 的 +10*PTR_SIZE, 覆盖不减。x86 逐字不变。 */
/* 账 #305 第四百x刀: 桩从「一枚全局共享」改成「每实例一枚」。
 * 病: VBFlexGridBase.FlexSubclassProc 用 `FlexObjSetAddRef This, uIdSubclass` 把
 * SetWindowSubclass 存进去的 ObjPtr(Me) 反查回实例。共享桩让每枚 UC 的 ObjPtr 都答同
 * 一枚指针 —— 反查只能得到「最后写入的 owner」，且 `This` 实际落在桩上（字段全 0），
 * 于是 VBFlexGrid 的 WM_PAINT 里 DrawGrid 读到 hWnd/Rows/Cols 全 0 → 表格一片空白
 * （无网格线、无数据）。每实例一枚桩后，桩地址 ↔ 实例一一对应，`__vbaObjSetAddref`
 * 可无损还原真实实例。 */
typedef struct vb6_VtblStubRec {
    void* owner;
    uintptr_t* stub;
} vb6_VtblStubRec;

/* VB6 UserControl vtable 第 489 槽（字节偏移 0x7A4）的替身："无消息钩子"。
 *
 * ⚠ 调用口径（实测字节码）：thunk 调该槽前压了 8 个实参
 *   lea [ebp+14]/[ebp+10]/[ebp+0C]/[ebp+08]/[ebp-04]/[ebp-08] + edx + ObjPtr(Me)，
 *   返回后紧跟 `C3`(ret) —— **callee 清栈**。
 *   先前写成 0 参 `ret`，8 个 dword 留在栈上，后续 ret 跳到野地址执行到 int3：
 *   实测 `0x80000003 @ buffer+0xD0`（McListBox 运行几秒~二十几秒后退出）。 */
static intptr_t g_vb6MsgHookRet = -1;   /* -1: 未定；0/1: 实测口径 */

static void vb6_uc_msgHookTrace(void) {
    if (g_vb6MsgHookRet < 0) {
        const char* e = getenv("C3_HOOK_RET");
        g_vb6MsgHookRet = e ? (intptr_t)atoi(e) : 0;
    }
    if (getenv("C3_GF_TRACE")) {
        fprintf(stderr, "[HOOK] vtbl+0x7A4 called -> %ld\n", (long)g_vb6MsgHookRet);
        fflush(stderr);
    }
}

#if defined(_M_IX86)
static __declspec(naked) intptr_t __stdcall vb6_uc_msgHookSlotStub(void) {
    __asm {
        pushad
        call vb6_uc_msgHookTrace
        popad
        xor eax, eax            /* 0 = 不处理，交回原始 WndProc */
        ret 32                  /* 8 个 dword 实参由 callee 清 */
    }
}
#else
static intptr_t __stdcall vb6_uc_msgHookSlotStub(void) {
    vb6_uc_msgHookTrace();
    return 0;
}
#endif

/* b907: vkUserControlsXP 自子类化 thunk 的目标槽 (vtable[489])。
 * thunk 栈布局 (callee 清 24 字节):
 *   [esp+4]=ObjPtr(Me) 桩指针, +8=hwnd, +12=msg, +16=wp, +20=lp, +24=RetVal 槽。
 * 桩指针反查 owner -> desc->windowProc(真实 me,...)，把返回值写进 RetVal 槽。 */
extern void* vb6_UC_GetWindowProcFor(void* owner);
int vb6_VtblStubOwner(uintptr_t p, void** out);
typedef int32_t (*vb6_UcWinProcFn)(void* me, int32_t hwnd, int32_t msg, int32_t wp, int32_t lp);
static int32_t __stdcall vb6_uc_windowProcSlotStub(uintptr_t selfAlias, int32_t hwnd, int32_t msg,
                                                   int32_t wp, int32_t lp, int32_t* retSlot) {
    void* owner = NULL;
    int32_t rv = 0;
    vb6_VtblStubOwner(selfAlias, &owner);
    void* fn = owner ? vb6_UC_GetWindowProcFor(owner) : NULL;
    if (getenv("C3_HOOK_TRACE")) { fprintf(stderr, "[HOOKBR] self=%p owner=%p fn=%p hwnd=%x msg=%x\n", (void*)selfAlias, owner, fn, (unsigned)hwnd, (unsigned)msg); fflush(stderr); }
    if (fn) rv = ((vb6_UcWinProcFn)fn)(owner, hwnd, msg, wp, lp);
    if (retSlot) *retSlot = rv;
    return rv;
}
/* Paul Caton 定时器回调 (SetTimer 4 参 stdcall + 尾随 RetVal 槽 = callee 清 24B):
 * zProbe 扫 vtable 槽时要求目标代码首字节为 0x33/0xE9，故用 naked 尾跳保证首字节
 * 为 0x33 (xor eax,eax)，再跳到正常 C 实现；实现换回真实 me 调 UC 的 TimerProc。 */
extern void* vb6_UC_GetTimerProcFor(void* owner);
typedef int32_t (*vb6_UcTimerProcFn)(void* me, int32_t hwnd, int32_t msg, int32_t id, int32_t tick);
static int32_t __stdcall vb6_uc_timerProcSlotStubImpl(uintptr_t selfAlias, int32_t hwnd, int32_t msg,
                                                      int32_t id, int32_t tick, int32_t* retSlot) {
    void* owner = NULL;
    int32_t rv = 0;
    vb6_VtblStubOwner(selfAlias, &owner);
    void* fn = owner ? vb6_UC_GetTimerProcFor(owner) : NULL;
    if (getenv("C3_HOOK_TRACE")) { fprintf(stderr, "[TMRBR] self=%p owner=%p fn=%p hwnd=%x msg=%x id=%x\n", (void*)selfAlias, owner, fn, (unsigned)hwnd, (unsigned)msg, (unsigned)id); fflush(stderr); }
    if (fn) rv = ((vb6_UcTimerProcFn)fn)(owner, hwnd, msg, id, tick);
    if (retSlot) *retSlot = rv;
    return rv;
}
#if defined(_M_IX86)
static __declspec(naked) int32_t __stdcall vb6_uc_timerProcSlotStub(
        uintptr_t selfAlias, int32_t hwnd, int32_t msg, int32_t id, int32_t tick, int32_t* retSlot) {
    __asm {
        xor eax, eax
        jmp vb6_uc_timerProcSlotStubImpl
    }
}
#else
#define vb6_uc_timerProcSlotStub vb6_uc_timerProcSlotStubImpl
#endif
static vb6_VtblStubRec* g_vb6VtblStubs = NULL;
static int g_vb6VtblStubCount = 0;
static int g_vb6VtblStubCap = 0;

static uintptr_t* vb6_vtblStubFor(void* owner) {
    int i;
    uintptr_t* s;
    for (i = 0; i < g_vb6VtblStubCount; i++)
        if (g_vb6VtblStubs[i].owner == owner) return g_vb6VtblStubs[i].stub;
    s = (uintptr_t*)calloc(0x200, sizeof(uintptr_t));
    if (!s) return NULL;
    s[0] = (uintptr_t)&s[1];
    /* 账 #305 第四百x刀 (续): cSubclasser 一族（McListBox.ctl PATCH_0A=186）把
     * `ObjPtr(Me)` 当 COM 对象用：
     *   B8 <objptr> / 50 / 8B 00 / FF 90 A4 07 00 00  = call dword ptr [vtbl+0x7A4]
     * 真 VB6 的 UserControl vtable 第 489 槽是窗口消息钩子；我方这张桩表是 calloc
     * 的，该槽是 0 ⇒ `call 0`（实测 eip=00000000），或被复用的堆内容当指令
     * （0xC0000096 @0x610070）。这里补一个「不处理」的空钩子（返 0 → thunk 会
     * 转给原始 WndProc），把这条路径从崩溃变回语义可用。 */
    /* b907: 有私有 WindowProc 的 UC (vkUserControlsXP 等) 把槽填到桥接器，
     * 无则退回原「无消息钩子」桩 (McListBox 等旧路径逐字节不变)。 */
    {
        void* ucwp = vb6_UC_GetWindowProcFor(owner);
        void* uctp = vb6_UC_GetTimerProcFor(owner);
        s[490] = ucwp ? (uintptr_t)&vb6_uc_windowProcSlotStub
                      : (uctp ? (uintptr_t)&vb6_uc_timerProcSlotStub
                              : (uintptr_t)&vb6_uc_msgHookSlotStub);
        if (getenv("C3_HOOK_TRACE")) { fprintf(stderr, "[STUB] owner=%p ucwp=%p uctp=%p slot=%p stub=%p\n", owner, ucwp, uctp, (void*)s[490], (void*)s); fflush(stderr); }
    }
    /* A/B 开关：C3_HOOK_SLOT_OFF=1 回到旧形态（calloc 全 0 → 该槽 = 0）。 */
    if (getenv("C3_HOOK_SLOT_OFF")) s[490] = 0;
    if (g_vb6VtblStubCount >= g_vb6VtblStubCap) {
        int nc = g_vb6VtblStubCap ? g_vb6VtblStubCap * 2 : 16;
        vb6_VtblStubRec* p = (vb6_VtblStubRec*)realloc(g_vb6VtblStubs, (size_t)nc * sizeof(*g_vb6VtblStubs));
        if (!p) { free(s); return NULL; }
        g_vb6VtblStubs = p;
        g_vb6VtblStubCap = nc;
    }
    g_vb6VtblStubs[g_vb6VtblStubCount].owner = owner;
    g_vb6VtblStubs[g_vb6VtblStubCount].stub = s;
    g_vb6VtblStubCount++;
    return s;
}

/* 桩 → 实例。命中返回 1（out 收真实实例指针），否则 0。 */
int vb6_VtblStubOwner(uintptr_t p, void** out) {
    int i;
    for (i = 0; i < g_vb6VtblStubCount; i++) {
        if ((uintptr_t)g_vb6VtblStubs[i].stub == p) {
            if (out) *out = g_vb6VtblStubs[i].owner;
            return 1;
        }
    }
    return 0;
}

uintptr_t vb6_ObjPtr(void* obj) {
    /* 只对**已注册的 UserControl 实例**（vb6_ucRecs[].me）+ 首字 (__comObj) 为 0 的对象
       改路。普通 Class 模块实例 (`New C445` / b445 W11 那条) 不在 vb6_ucRecs 里 → 原样返回,
       类槽 refcount 与外部 Declare 传 ObjPtr 的语义零改动。IPAO 那一族 (InitIPAO/SetIPAO)
       已在 cgen_expr_call_arg_variant.inc:884-912 发码侧走 `(void*)0` 兜底、与本 RTL 互不重叠。
       见上方 vb6_VtblStubRec 声明处的完整账条。 */
    if (obj) {
        /* cgen 会把 Me 临时装箱成 vb6_ComObject 包装器，直接返回包装器指针会在
           包装器释放后悬空。先把包装器还原成实例（非包装器原样交回）。 */
        extern void* vb6_ComObject_UnboxVb6Instance(void* v);
        void* unboxed = vb6_ComObject_UnboxVb6Instance(obj);
        if (unboxed != obj) return (uintptr_t)unboxed;
        /* b907: 已登记的 UserControl 实例一律给出每实例 vtable 桩 —— 不再要求
         * 首字 __comObj == NULL。vkUserControlsXP 的控件在别处被 COM 包装过之后
         * __comObj 非 0，旧条件会让 ObjPtr(Me) 退回真实 me，随后 .ctl 读
         * vtable[489] 读到 __comObj 数据里的 0x46 当函数指针 ⇒ call 0x46。 */
        if (vb6_uc_findByInstance(obj)) {
            uintptr_t* s = vb6_vtblStubFor(obj);
            if (s) return (uintptr_t)s;
        }
    }
    return (uintptr_t)obj;
}

/* ---- 账 #305 第四百卅八刀 (独立专项 S2, 设计 §3.A 路线 B): 接口 ObjPtr 的 shadow 可分派通道 ----
   完整账条见 vb6rtl_builtin.h 同名声明处。要点:
   - 组合表是发码为每个 (类/窗体 × Implements 接口) mint 的一张 VB6 组合 vtable
     (IUnknown 槽 0-2 + IDispatch 占位槽 3-6 + 接口方法自槽 7=0x1C 起), 内容是 stdcall
     trampoline, 转调既有 vb6_iimpl_<cls>_<itf>_<m>。**裸 ivtbl / COM 派发原样不动**。
   - shadow 记录地址必须**稳定** (交回给 app 存进 shellcode ObjectPointer / 子类数据槽,
     长期持有), 故每枚单独 calloc; 索引自 blade-442 起用两张指针→指针哈希 (见下), 不再用数组。
   - 未登记的 ivref (非 Implements 接口 / 任何旧用途) → vb6_ObjPtrDispatchable 原样返回,
     vb6_ShadowToIface 恒等 → 既有 203 站点与 subclassing 族 (b400/b810) 一字不变。 */
typedef struct vb6Vtbl6Entry { const void* ivtbl; void* vtbl6; } vb6Vtbl6Entry;
static vb6Vtbl6Entry* g_vtbl6Entries = NULL;
static int g_vtbl6N = 0, g_vtbl6Cap = 0;

void vb6_RegisterVtbl6(const void* ivtbl, void* vtbl6) {
    int i;
    if (!ivtbl || !vtbl6) return;
    for (i = 0; i < g_vtbl6N; i++)
        if (g_vtbl6Entries[i].ivtbl == ivtbl) return;  /* 幂等: 同一裸表只登一次 */
    if (g_vtbl6N >= g_vtbl6Cap) {
        int nc = g_vtbl6Cap ? g_vtbl6Cap * 2 : 8;
        vb6Vtbl6Entry* p = (vb6Vtbl6Entry*)realloc(g_vtbl6Entries, (size_t)nc * sizeof(*p));
        if (!p) return;
        g_vtbl6Entries = p; g_vtbl6Cap = nc;
    }
    g_vtbl6Entries[g_vtbl6N].ivtbl = ivtbl;
    g_vtbl6Entries[g_vtbl6N].vtbl6 = vtbl6;
    g_vtbl6N++;
}

/* shadow 记录: 首字 = 组合表 (shellcode `[shadow]` 取它), 次字 = 原 ivref (trampoline/还原取它)。
   账 #305 blade-442 (#4 优化): 原 g_shadowNodes 线性反查在「海量不同 ivref 反复 ObjPtr」下 O(N)/次
   → 累积 O(N²) (设计 §13.7 实测 80k→5.6s、再 80k→17.9s)。改为两张 **指针→指针** 开放寻址哈希:
     g_shadowByIvref: ivref -> rec*   (vb6_ObjPtrDispatchable 前向, 均摊 O(1))
     g_shadowByRec:   rec*  -> ivref  (vb6_ShadowToIface 反向, 均摊 O(1))
   rec 仍每枚单独 calloc (地址稳定, 交回 app 长期持有); key 永不为 NULL (空槽以 NULL key 作哨兵)。
   本刀只消 O(N²) 时间; 「不回收」语义不变 (无 Release 侧钩子, 保留节点地址稳定)。 */
typedef struct vb6ShadowRec { void* vtbl6; void* ivref; } vb6ShadowRec;
typedef struct vb6PtrMapCell { void* key; void* val; } vb6PtrMapCell;
typedef struct { vb6PtrMapCell* cells; size_t cap; size_t mask; size_t n; } vb6PtrMap;
static vb6PtrMap g_shadowByIvref = { NULL, 0, 0, 0 };
static vb6PtrMap g_shadowByRec   = { NULL, 0, 0, 0 };

static size_t vb6PtrMap_hash(void* p) {
    uintptr_t x = (uintptr_t)p >> 4;              /* 指针至少 8/16 对齐, 丢低位噪声 */
    x *= (uintptr_t)0x9E3779B97F4A7C15ull;        /* Knuth 64 位黄金比 */
    x ^= x >> 29;
    return (size_t)x;
}
/* 找 key 所在 cell; 未命中返回首个空 cell (可作插入点)。前置: cells 非空、cap 为 2 的幂。 */
static vb6PtrMapCell* vb6PtrMap_slot(vb6PtrMap* m, void* key) {
    size_t i = vb6PtrMap_hash(key) & m->mask;
    for (;;) {
        if (m->cells[i].key == NULL || m->cells[i].key == key) return &m->cells[i];
        i = (i + 1) & m->mask;
    }
}
/* 扩容并 rehash 现存 cell。 */
static void vb6PtrMap_grow(vb6PtrMap* m) {
    size_t newcap = m->cap ? m->cap * 2 : 32;
    size_t oldcap = m->cap;
    vb6PtrMapCell* oc = m->cells;
    vb6PtrMapCell* ncells = (vb6PtrMapCell*)calloc(newcap, sizeof(vb6PtrMapCell));
    size_t i;
    if (!ncells) return;                          /* OOM: 保持旧表 (退化仍正确, 只丢扩容) */
    m->cells = ncells; m->cap = newcap; m->mask = newcap - 1; m->n = 0;
    for (i = 0; oc && i < oldcap; i++)
        if (oc[i].key) { vb6PtrMapCell* c = vb6PtrMap_slot(m, oc[i].key); *c = oc[i]; m->n++; }
    free(oc);
}
/* 插入/更新 (调用方保证 key 非 NULL)。 */
static void vb6PtrMap_put(vb6PtrMap* m, void* key, void* val) {
    vb6PtrMapCell* c;
    if (!m->cells) { m->cap = 32; m->mask = 31; m->cells = (vb6PtrMapCell*)calloc(m->cap, sizeof(vb6PtrMapCell)); if (!m->cells) return; }
    if ((m->n + 1) * 2 > m->cap) { vb6PtrMap_grow(m); if (!m->cells) return; }
    c = vb6PtrMap_slot(m, key);
    if (c->key == NULL) { c->key = key; c->val = val; m->n++; }
    else c->val = val;
}
/* 查找; 未命中返回 NULL。 */
static void* vb6PtrMap_get(vb6PtrMap* m, void* key) {
    vb6PtrMapCell* c;
    if (!m->cells || !key) return NULL;
    c = vb6PtrMap_slot(m, key);
    return c->key ? c->val : NULL;
}

uintptr_t vb6_ObjPtrDispatchable(void* ivref) {
    const void* vt;
    void* vtbl6 = NULL;
    int i;
    if (!ivref) return 0;
    vt = *(const void* const*)ivref;              /* ivref->vt = 裸 ivtbl */
    for (i = 0; i < g_vtbl6N; i++)
        if (g_vtbl6Entries[i].ivtbl == vt) { vtbl6 = g_vtbl6Entries[i].vtbl6; break; }
    if (!vtbl6) return (uintptr_t)ivref;          /* 未登记 → 与 vb6_ObjPtr 同值, 零变化 */
    {
        void* hit = vb6PtrMap_get(&g_shadowByIvref, ivref);
        if (hit) return (uintptr_t)hit;
    }
    {
        vb6ShadowRec* rec = (vb6ShadowRec*)calloc(1, sizeof(*rec));
        if (!rec) return (uintptr_t)ivref;
        rec->vtbl6 = vtbl6; rec->ivref = ivref;
        vb6PtrMap_put(&g_shadowByIvref, ivref, rec);
        vb6PtrMap_put(&g_shadowByRec, (void*)rec, ivref);
        return (uintptr_t)rec;
    }
}

void* vb6_ShadowToIface(void* p) {
    void* iv;
    if (!p) return p;
    iv = vb6PtrMap_get(&g_shadowByRec, p);
    return iv ? iv : p;                           /* 非 shadow → 恒等 (既有往返不受影响) */
}

BSTR vb6_LSet(BSTR str, int32_t length) {
    if (length <= 0) return vb6_BSTR_Empty();
    wchar_t* buf = (wchar_t*)calloc(length + 1, sizeof(wchar_t));
    if (!buf) return vb6_BSTR_Empty();
    /* Fill with spaces */
    for (int i = 0; i < length; i++) buf[i] = L' ';
    /* Copy string (left-justified, truncated if too long) */
    if (str) {
        int32_t slen = vb6_BSTR_Len(str);
        if (slen > length) slen = length;
        memcpy(buf, str, slen * sizeof(wchar_t));
    }
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

BSTR vb6_LSetFree(BSTR str, int32_t length) {
    /* 账 #118: 定长串赋值收口 —— LSet 同款结果, 顺带释放入参。
     * 发码侧只在"RHS 是自有临时串"那一侧发这个 (与 vb6_BSTR_AssignMove 的选择同一把尺),
     * 借用侧 (变量/形参/字段) 发裸 vb6_LSet —— 那时不能释放别人的串。 */
    BSTR r = vb6_LSet(str, length);
    vb6_BSTR_Free(str);
    return r;
}

BSTR vb6_RSet(BSTR str, int32_t length) {
    if (length <= 0) return vb6_BSTR_Empty();
    wchar_t* buf = (wchar_t*)calloc(length + 1, sizeof(wchar_t));
    if (!buf) return vb6_BSTR_Empty();
    /* Fill with spaces */
    for (int i = 0; i < length; i++) buf[i] = L' ';
    /* Copy string (right-justified, truncated if too long) */
    if (str) {
        int32_t slen = vb6_BSTR_Len(str);
        if (slen > length) slen = length;
        /* Right-justify: copy to end of buffer */
        memcpy(buf + (length - slen), str + (vb6_BSTR_Len(str) - slen), slen * sizeof(wchar_t));
    }
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}


BSTR vb6_WeekdayName(int32_t weekday, int32_t abbreviate, int32_t firstDayOfWeek) {
    /* firstDayOfWeek: 1=Sunday(default), 2=Monday, ..., 7=Saturday
       weekday is relative to firstDayOfWeek */
    static const wchar_t* fullNames[] = { L"Sunday", L"Monday", L"Tuesday", L"Wednesday", L"Thursday", L"Friday", L"Saturday" };
    static const wchar_t* abbrNames[] = { L"Sun", L"Mon", L"Tue", L"Wed", L"Thu", L"Fri", L"Sat" };
    if (firstDayOfWeek < 1 || firstDayOfWeek > 7) firstDayOfWeek = 1;
    /* Convert weekday (relative to firstDayOfWeek) to absolute (1=Sunday) */
    int32_t idx = (weekday - 1 + (firstDayOfWeek - 1)) % 7;
    if (idx < 0) idx += 7;
    const wchar_t* name = abbreviate ? abbrNames[idx] : fullNames[idx];
    return vb6_BSTR_FromStr(name);
}

BSTR vb6_MonthName(int32_t month, int32_t abbreviate) {
    static const wchar_t* fullNames[] = { L"January", L"February", L"March", L"April", L"May", L"June",
        L"July", L"August", L"September", L"October", L"November", L"December" };
    static const wchar_t* abbrNames[] = { L"Jan", L"Feb", L"Mar", L"Apr", L"May", L"Jun",
        L"Jul", L"Aug", L"Sep", L"Oct", L"Nov", L"Dec" };
    if (month < 1 || month > 12) return vb6_BSTR_Empty();
    const wchar_t* name = abbreviate ? abbrNames[month - 1] : fullNames[month - 1];
    return vb6_BSTR_FromStr(name);
}

// Fix 161: 原先三个 FormatXxx 都用 `swprintf(buf, 64, L"%%.%df", numDigits)` 想拼出
// "%.2f" —— 但 `%%` 在 printf 家族里是**字面百分号**, 拼出的 buf 不是可再用的格式串。
// 实测 FormatPercent 把上次结果当格式反复解析 → "123456.7856.7856.78..." 无限重复。
// 正解 = 直接用宽度精度参数 `%.*f`, 一次成型, 不再二次套用。
//
// 账 #439 (§B212，第一百一十二刀) = 「UseParentheses 这一位要什么」这一问，**收成一位主人**。
// 病机制：三家（FormatNumber / FormatCurrency / FormatPercent）各自的出口第一行都写着
//   `(void)incLeading; (void)useParens; (void)groupDigits;` —— 这一位被**明确丢掉**，
//   于是负数永远交 `-1,234.57`，而运行期在 useParens 为真时交 `(1,234.57)`。
//   实测（cscript 同机代理，尺 .build/kpar2.vbs）三家口径**完全一致**:
//       省略(默认 -1) → minus=True  parens=False
//       useParens=True → minus=False parens=True
//       useParens=0   → minus=True  parens=False
//       正数 + True    → minus=False parens=False   (括号只裹负数)
// ⚠ 判据是 `!= 0`（不是 `> 0`）：发码那一侧把「**省略**」这一档填成 **0**
//   （`kOD_FormatNum` 位 3，§B212 改的），而显式写的 True 在 VB6 里恒为 **-1** ⇒
//   0 = 不要括号、-1/1 = 要括号，两边**分得开**。
//   ⚠⚠ 若某一格把省略档改回 -1，这里立刻回到「省略与显式 True 同码」的老坑：要么显式 True
//   被吃掉（实测 -1,234.57 vs 运行期 (1,234.57)），要么省略档全变括号把正常调用一起改坏。
static BSTR vb6_fmtApplyUseParens(const wchar_t* numBuf, double value, int32_t useParens) {
    if (useParens == 0) return vb6_BSTR_FromStr(numBuf);       // 省略档(0) 与显式 False(0) 都走负号
    if (!(value < 0.0)) return vb6_BSTR_FromStr(numBuf);       // 括号只裹负数
    if (numBuf[0] != L'-') return vb6_BSTR_FromStr(numBuf);
    wchar_t out[80];
    out[0] = L'(';
    wcscpy(out + 1, numBuf + 1);                              // 去掉负号那一枚
    wcscat(out, L")");
    return vb6_BSTR_FromStr(out);
}

// ===== §B213: 剩下那两枚可选位的语义（IncludeLeadingDigits / GroupThousands）=====
// 账 #437：§B212 收了 useParens，但同一条 5 位签名上还剩**两枚**被 `(void)` 丢掉的位。
//   量出来的运行期口径（cscript 同机代理，尺 `.build/klead.vbs` / `kedge.vbs`）三家**完全一致**。

// IncludeLeadingDigits：显式 False 时，整数部分**恰为 "0"** ⇒ 去掉那个 "0"，小数点/百分号留下。
//   运行期实测：FormatNumber(0.5,2,False)=`.50` / (0,2,False)=`.00` / (-0.5,2,False)=`-.50`
//     / (0,0,False)=**空串** / 省略 ⇒ `0.50`（默认带前导 0）/ FormatPercent(0,0,False)=**`%`**
//   ⚠ 判据「整数部分恰好是 0」必须连**百分号**一起看：percent 的 buf 可能是 `"0%"`，下一位是
//     `'%'` 而不是小数点或结束。漏掉这一位 ⇒ 把 `"0%"` 当成「不止一位」而保留 0，交出 `0%`
//     而不是运行期的 `%`。同理 `(0,0,False)` 是**空串**而不是 `0` —— 去掉 0 就是去掉 0。
static void vb6_fmtDropLeadingZero(wchar_t* buf, int32_t incLeading) {
    if (incLeading != 0) return;                 // 省略(-1) 与显式 True(-1) 同义 ⇒ 保留前导 0
    wchar_t* p = (buf[0] == L'-') ? buf + 1 : buf;
    if (p[0] != L'0') return;
    const wchar_t nxt = p[1];
    if (nxt != 0 && nxt != L'.' && nxt != L'%') return;   // 整数部分不止一位 ⇒ 这一位无关
    // ⚠⚠ 这里必须搬 **wcslen(p+1)+1** 个元素（**含那个 '\0'**）。只搬 wcslen(p+1) 个会**少搬
    // 收尾那一格**，被删掉的 '0' 原地留在末尾 ⇒ `"0.50"` 变成 `".500"`、`"0.50%"` 变成
    // `".50%%"`、`"0"` 变成 `"0"`（压根没删）。这三个错都长得像「位数不对」而不是像「多了一格」，
    // 本机第一版就是这么写错的，四个读数同时对不上才定位到。
    memmove(p, p + 1, (wcslen(p + 1) + 1) * sizeof(wchar_t));
}

// GroupThousands：显式 False ⇒ 不插千分位；省略/True ⇒ 每 3 位插 ','（运行期就是 ','）。
//   ⚠ 只数**开头那段数字**：FormatPercent 的 buf 可能是 `"1234.50%"`，若把 `%` 也算成一位，
//     整数段长度会错 1、逗号插错位置（`FormatPercent(12.345,2,True,False,True)` 应为
//     `1,234.50%`，错算会交成 `1,23,4.50%` 之类）。所以这里按 `isdigit` 数，不按 '.' 找。
static void vb6_fmtGroupThousands(wchar_t* buf, int32_t groupDigits) {
    if (groupDigits == 0) return;                // 省略(-1) 与显式 True(-1) 同义 ⇒ 分组
    wchar_t* p = (buf[0] == L'-') ? buf + 1 : buf;
    int intLen = 0;
    while (p[intLen] >= L'0' && p[intLen] <= L'9') intLen++;
    if (intLen <= 3) return;
    wchar_t out[160];                             // 96 加上最多 ~32 个逗号, 留足
    int o = 0;
    for (int i = 0; i < intLen; i++) {
        if (i > 0 && (intLen - i) % 3 == 0) out[o++] = L',';
        out[o++] = p[i];
    }
    wcscpy(out + o, p + intLen);                  // 小数点 + 后缀(可能是 '%') 原样接回
    // ⚠ 负号要**接在最前面**。p 已经跳过了符号位，而 out 是从数字段重新写的 —— 不把符号补回去
    //   就是「插完千分位负号没了」：`FormatNumber(-1234.5678,2)` 交 `1,234.57` 而不是
    //   `-1,234.57`。运行期 `FN neg def=[-1,234.57]` / `FP neg def=[-123,456.78%]` 钉住这一格。
    if (buf[0] == L'-') {
        memmove(out + 1, out, (wcslen(out) + 1) * sizeof(wchar_t));
        out[0] = L'-';
    }
    wcscpy(buf, out);
}

// 注: FormatCurrency 的 `¥`(U+00A5) 前缀**本来就没坏** —— 曾经看到的 "гд" 是终端
// 误解码: 936 下 vb6_ConWriteHandle 正确写出 GBK 双字节 A3A4(即全角"￥"),
// 65001 下写出 UTF-8 C2A5; 码点探针实测 BSTR 内首字符恒为 U+00A5。别当 bug 修。
// §11.170 (第一百八十七刀): FormatNumber / FormatCurrency / FormatPercent 的进位是**十进制**
// 半值远离零, 不是 C 运行库 %.*f 的二进制「五成双」。真机读数 (.temp/k187p/P207/P208):
//   FormatNumber(1.005, 2) = "1.01"   (二进制展开是 1.00499… ⇒ %.*f 给 1.00)
//   FormatNumber(2.675, 2) = "2.68"   FormatNumber(0.145, 2) = "0.15"
//   FormatNumber(9.995, 2) = "10.00"  (要连进位)   -9.995 ⇒ "-10.00"
//   FormatNumber(0.5, 0) = "1"        FormatNumber(2.5, 0) = "3"      (远离零, 不是成双)
//   FormatNumber(1.0049999, 2) = "1.00"  (不减成 1.01 ⇒ 先归到 15 位有效数字的十进制文本)
//   FormatNumber(0.4999999999999999, 0) = "1"  (15 位十进制 = 0.5 ⇒ 半值进)
//   FormatNumber(1E+15, 2) = "1,000,000,000,000,000.00" (不走科学记数)
// 所以先拿 %.15g 的十进制文本 (科学形/超 15 位有效数字回到 %.*f, 真机那两档也是全位展开),
// 再在文本上做十进制进位。
static void vb6_fmtRoundDecimalText(wchar_t* s, int digits) {
    wchar_t buf[192];
    int neg = 0;
    const wchar_t* p = s;
    if (*p == L'-') { neg = 1; p++; }
    wchar_t intd[64]; int il = 0;
    while (*p >= L'0' && *p <= L'9' && il < 60) intd[il++] = *p++;
    intd[il] = L'\0';
    wchar_t frd[96]; int fl = 0;
    if (*p == L'.') {
        p++;
        while (*p >= L'0' && *p <= L'9' && fl < 90) frd[fl++] = *p++;
    }
    frd[fl] = L'\0';
    int up = 0;
    if (digits >= 0 && digits < fl) {
        wchar_t d = frd[digits];
        if (d > L'5') up = 1;
        else if (d == L'5') up = 1;   // 半值也进 (away from zero); 1.0049… 那格由 15 位文本区分
    }
    wchar_t comb[192]; int cl = 0;
    if (il == 0) comb[cl++] = L'0';
    else for (int i = 0; i < il; i++) comb[cl++] = intd[i];
    int cut = cl;
    for (int i = 0; i < digits; i++) comb[cl++] = (i < fl) ? frd[i] : L'0';
    comb[cl] = L'\0';
    if (up) {
        int i = cl - 1;
        for (;;) {
            if (comb[i] == L'9') { comb[i] = L'0'; }
            else { comb[i] = (wchar_t)(comb[i] + 1); break; }
            if (i == 0) {
                memmove(comb + 1, comb, (wcslen(comb) + 1) * sizeof(wchar_t));
                comb[0] = L'1'; cl++; cut++;
                break;
            }
            i--;
        }
    }
    int o = 0;
    if (neg) buf[o++] = L'-';
    for (int i = 0; i < cut; i++) buf[o++] = comb[i];
    if (digits > 0) {
        buf[o++] = L'.';
        for (int i = cut; i < cl; i++) buf[o++] = comb[i];
    }
    buf[o] = L'\0';
    wcscpy(s, buf);
}

// 定型到 digits 位小数; 十万以上 / 超 15 位有效数字那一档回 %.*f (与真机同形)。
// §11.171: 非 static —— `Format` 数值格式串的定点进位也走这一枚 (同一个十进制口径)。
void vb6_fmtFixedText(double v, int digits, wchar_t* out, int cap) {
    wchar_t t[128];
    swprintf(t, 128, L"%.15g", v);
    int sci = 0;
    for (const wchar_t* p = t; *p; p++) if (*p == L'E' || *p == L'e') { sci = 1; break; }
    if (!sci) {
        vb6_fmtRoundDecimalText(t, digits);
        if ((int)wcslen(t) < cap) { wcscpy(out, t); return; }
    }
    swprintf(out, (size_t)cap, L"%.*f", digits, v);
}

BSTR vb6_FormatCurrency(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits) {
    if (numDigits < 0) numDigits = 2;
    wchar_t numBuf[96];
    vb6_fmtFixedText(value, (int)numDigits, numBuf, 96);   // §11.170
    // §B213: 这一位改前是 `(void)incLeading; (void)groupDigits` **两个一起丢掉**。
    //   两枚都在括号/符号**之前**定形 —— 千分位必须先插好，否则 `(`/`¥` 会被当成一位数字数错。
    vb6_fmtDropLeadingZero(numBuf, incLeading);      // §B213
    vb6_fmtGroupThousands(numBuf, groupDigits);      // §B213
    // §B212: useParens 为真且值为负 ⇒ 去掉负号、裹进括号（运行期 FC_T 同格）。
    //   ⚠ 货币符号那一枚（这里写死 ¥）**跟着区域设置走**，所以判据那一族只钉「括号/负号」
    //     的形状，不钉符号本身 —— 与 §B142「区域设置那一格照打不钉」同一条纪律。
    BSTR shaped = vb6_fmtApplyUseParens(numBuf, value, useParens);
    // ⚠⚠ **符号在括号里面**：运行期实测是 `(¥1,234.57)`，不是 `¥(1,234.57)`（尺
    //   `.build/kpg.vbs`：`FC parens+group=[(¥1,234.57)]`）。§B212 第一次就是写成
    //   「符号在括号外」的，而那一刀只钉了 `InStr(s,"(")>0` 的**形状** ⇒ 两边都有括号、
    //   形状判据照样绿，**位置错了整整一刀没人看见**。⇒ 这一族要么连符号位置一起钉，要么
    //   就承认自己只钉了形状。§B213 起连位置一起钉。
    const wchar_t* body = shaped;
    int skip = (body[0] == L'(') ? 1 : 0;
    wchar_t result[128];
    if (skip) {
        wcscpy(result, L"(\x00a5");           // '(' + 货币符号
        // ⚠ **不要再补一个 ')'**：body+skip 的**收尾那个 ')' 就在 body 里**（`vb6_fmtApplyUseParens`
        //   交回来的是完整的 `(…��)`），补一个就成 `(¥1,234.57))`。符号只该挪到 '(' **之后**，
        //   右括号原样接着。
        wcscat(result, body + skip);
    } else {
        wcscpy(result, L"\x00a5");
        wcscat(result, body);
    }
    vb6_BSTR_Free(shaped);
    return vb6_BSTR_FromStr(result);
}

BSTR vb6_FormatNumber(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits) {
    if (numDigits < 0) numDigits = 2;
    wchar_t numBuf[96];
    vb6_fmtFixedText(value, (int)numDigits, numBuf, 96);   // §11.170
    // §B213: 这一位改前是 `(void)incLeading` 直接丢掉 ⇒ `FormatNumber(0.5,2,False)` 交 `0.50`，
    //   运行期是 `.50`。千分位那一枚改前是**手写的一遍**（含负号回填那套 memmove），现在也一并
    //   走同一位主人：负号交给 `vb6_fmtDropLeadingZero` / `vb6_fmtGroupThousands` 各自处理。
    vb6_fmtDropLeadingZero(numBuf, incLeading);      // §B213
    vb6_fmtGroupThousands(numBuf, groupDigits);      // §B213
    return vb6_fmtApplyUseParens(numBuf, value, useParens);       // §B212
}

BSTR vb6_FormatPercent(double value, int32_t numDigits, int32_t incLeading, int32_t useParens, int32_t groupDigits) {
    if (numDigits < 0) numDigits = 2;
    wchar_t buf[96];
    /* 百分比: 值 ×100 再加 '%' —— 先按十进制定型 (§11.170), 再手接 '%' */
    vb6_fmtFixedText(value * 100.0, (int)numDigits, buf, 92);
    wcscat(buf, L"%");
    // §B213: 改前 `(void)incLeading` 且 groupDigits 压根没接（运行期 `1,234.50%` / `.50%` 两格
    //   都交不出来）。⚠ buf 里带着 '%'，所以两位主人必须都按「数字跑」而不是「到 '.' 为止」来看。
    vb6_fmtDropLeadingZero(buf, incLeading);          // §B213
    vb6_fmtGroupThousands(buf, groupDigits);          // §B213
    return vb6_fmtApplyUseParens(buf, value, useParens);           // §B212
}


// ============================================================
// P14.2.3: Split/Join 字符串数组函数
// ============================================================

vb6_SafeArray1D* vb6_Split(BSTR expr, BSTR delimiter, int32_t limit, int32_t compare) {
    // <vbeclipse>: compare 此前被 (void) 丢掉 ⇒ Split(s, "x", -1, vbTextCompare)
    // 只按二进制切。分隔符扫描改走 vb6_TextMatchAt (二进制形逐字不变)。
    // §11.244 (第二百六十二刀): 真机 P398/P400/P402 ——
    //   limit < -1 ⇒ Err 5（来源是工程名, 描述 "Invalid procedure call or argument"）；
    //   limit = 0 ⇒ **空数组**（LBound 0 / UBound -1），不是"按 -1 处理"；
    //   分隔符是空串 ⇒ **不切**（整体一个元素；`Split("", "")` 是 [""]）；
    //   表达式是空串且分隔符非空 ⇒ **空数组**（不是 [""]）。
    //   旧写法这三处都与真机相反：limit=0 当 -1、空分隔符按字符拆、空表达式给 [""]。
    if (limit < -1) {
        vb6_RaiseError(5, vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return NULL;   /* 不可达: 有帧时 longjmp, 无帧时 ExitProcess */
    }
    if (!expr) expr = vb6_BSTR_Empty();
    // Default delimiter is space " " when NULL is passed
    BSTR defaultDelim = NULL;
    if (!delimiter) {
        defaultDelim = vb6_BSTR_FromStr(L" ");
        delimiter = defaultDelim;
    }

    int32_t exprLen = vb6_BSTR_Len(expr);
    int32_t delimLen = vb6_BSTR_Len(delimiter);

    vb6_SafeArray1D* arr = NULL;
    if (delimLen == 0) {
        // 空分隔符**优先**于 limit：不切，整体一个元素
        // （`Split("abc", "")` = ["abc"]、`Split("abc", "", 0)` = ["abc"]、`Split("", "")` = [""]）
        // 第二百九十刀 (§11.272): 真机 P316 —— 这一档按**ANSI 长度**取串，首个 NUL 之后整段丢掉：
        //   `Split("a\0b", "")` ⇒ ["a"]、`Split("ab\0cd", "")` ⇒ ["ab"]、`Split("\0b", "")` ⇒ [""]、
        //   连 Join 回去也只剩 "a"。非空分隔符那一档**不**截（`Split("a\0b", ",")` 仍是一个带 NUL 的元素），
        //   Replace 空模式同样不截（P315 N04）。
        int32_t ansiLen = 0;
        while (ansiLen < exprLen && expr[ansiLen] != L'\0') ansiLen++;
        arr = vb6_SafeArrayCreate1D(vb6_sa_bstr, 0, 0);
        if (arr) VB6_SA_AT(BSTR, arr, 0) = SysAllocStringLen(expr, ansiLen);
        if (defaultDelim) vb6_BSTR_Free(defaultDelim);
        return arr;
    }
    if (limit == 0 || exprLen == 0) {
        // 空数组：零元素（`Split("")`、`Split("", ",", 2)`、`Split("a,b,c", ",", 0)`）
        arr = vb6_SafeArrayCreate1D(vb6_sa_bstr, 0, -1);
        if (defaultDelim) vb6_BSTR_Free(defaultDelim);
        return arr;
    }

    // Count substrings
    int32_t count = 1;
    for (int32_t i = 0; i <= exprLen - delimLen; ) {
        if (vb6_TextMatchAt(expr, i, delimiter, compare)) {
            count++;
            i += delimLen;
            if (limit > 0 && count >= limit) break;
        } else {
            i++;
        }
    }
    if (limit > 0 && count > limit) count = limit;

    // Create array
    arr = vb6_SafeArrayCreate1D(vb6_sa_bstr, 0, count - 1);
    if (!arr) {
        if (defaultDelim) vb6_BSTR_Free(defaultDelim);
        return NULL;
    }

    // Populate elements
    int32_t idx = 0, start = 0;
    for (int32_t i = 0; i <= exprLen - delimLen && idx < count - 1; ) {
        if (vb6_TextMatchAt(expr, i, delimiter, compare)) {
            int32_t len = i - start;
            VB6_SA_AT(BSTR, arr, idx) = SysAllocStringLen(expr + start, len);
            idx++;
            start = i + delimLen;
            i += delimLen;
        } else {
            i++;
        }
    }
    // Last element
    VB6_SA_AT(BSTR, arr, idx) = SysAllocStringLen(expr + start, exprLen - start);

    if (defaultDelim) vb6_BSTR_Free(defaultDelim);
    return arr;
}

// §11.246 (第二百六十四刀): 分隔符收 Variant —— 真机把"源形状"判在"分隔符转换"之前:
//   Join(5/"abc"/Null/Empty, Null)      ⇒ 13   (源先判, P411 N1..N3)
//   Join(二维/三维, Null)                ⇒ 5     (源先判, P409 L4)
//   Join(Array(), Null)                  ⇒ ""    (空数组先判, P409 L3)
//   Join(Array("a","b"), Null)          ⇒ 94    (P407 K1)
//   Join(Array("a",Null))                ⇒ 94    (P407 K2/K3)
// 旧形在调用点就把 Null 转成串 ⇒ 永远 94, 前三条全错。
BSTR vb6_Join(vb6_SafeArray1D* arr, vb6_VARIANT delimiterArg) {
    // §11.251 (第二百六十九刀): 描述符为 NULL = **未分配的动态数组** ⇒ ""（无错）。
    //   真机 P263 K2/K3: `Dim es() As String` / `Dim ev() As Variant` 直接 Join 都是 ""/0；
    //   旧形把这枚 NULL 当"非数组"报 13。非数组的**标量实参**（`Join(5, ",")`）在 VB6 里
    //   编译期就过不去（语义站已拦），到不了这里；`Join(Null, ",")` = 94 由变体站的提取器答
    //   （P263 之外的老读数 J01/J19），也不走这一支。
    if (!arr) return vb6_BSTR_Empty();
    // §11.251: 元素类型只认 String()/Variant() —— 真机 P263 K1 `Join(la, "-")`（la 是
    //   Long()）报 **5 Invalid procedure call or argument**，目标不动；`Array(1,2,3)` 那种
    //   Variant 数组才按 CStr 转（K5 = 1-2-3/0）。旧形对类型化数组逐个 CStr ⇒ 静默 1-2-3。
    if (arr->cDims == 1 && arr->elemType != vb6_sa_variant && arr->elemType != vb6_sa_bstr) {
        vb6_ErrRaise(5, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return vb6_BSTR_Empty();
    }
    // 多维源 ⇒ 5（真机 P408 K4/K5: 二维/三维都是 5；旧形报 13）。
    if (arr->cDims != 1) {
        vb6_ErrRaise(5, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Invalid procedure call or argument"));
        return NULL;  /* 不可达 */
    }
    // 空数组先于分隔符（真机 L3）: Join(Array(), Null) = ""。
    if (arr->count <= 0) return vb6_BSTR_Empty();

    // 分隔符一栏: 省略(vb6_VariantMissing) ⇒ 一个空格; Null ⇒ 94; 其余按 CStr 转
    // (Empty ⇒ ""、数值/布尔 ⇒ 文本 —— 真机 P410 M1..M5)。
    BSTR delimB = NULL;
    int32_t ownedDelim = 0;
    if (delimiterArg.vt == vb6_vtError && (uint32_t)delimiterArg.lVal == 0x80020004u) {
        delimB = vb6_BSTR_FromStr(L" ");
        ownedDelim = 1;
    } else if (delimiterArg.vt == vb6_vtNull) {
        vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Information"),
                     vb6_BSTR_FromStr(L"Invalid use of Null"));
        return NULL;  /* 不可达 */
    } else if (delimiterArg.vt == vb6_vtBSTR) {
        delimB = delimiterArg.bstrVal ? delimiterArg.bstrVal : vb6_BSTR_Empty();
    } else if (delimiterArg.vt == vb6_vtEmpty) {
        delimB = vb6_BSTR_Empty();
    } else if (delimiterArg.vt == vb6_vtDispatch && delimiterArg.pdispVal == NULL) {
        // §11.276 (第二百九十四刀): 发码侧把 `vbNullString` 这枚**空 BSTR**装箱成
        // `vb6_VariantFromValue(NULL)`，落到这里时是一枚指针空的 VT_DISPATCH。真机
        // b274 K7 `Join(sa, vbNullString)` = `abc`/0 —— 空针就当空分隔符；非空对象
        // 仍照旧走 vb6_CStr 那一档（450）。
        delimB = vb6_BSTR_Empty();
    } else {
        delimB = vb6_CStr(delimiterArg);
        ownedDelim = 1;
    }

    int32_t delimLen = vb6_BSTR_Len(delimB);

    // 元素→文本走 vb6_SA_ReadJoinStrAt（VB6 口径: 全类型按 CStr 转）。
    // 旧写法只有 BSTR/Empty 能过，`Join(Array(1,2,3),"|")` 直接抛 13 —— 真引擎给 1|2|3
    // （用户在 VB6 立即窗口复现过，读数见 .temp/join/oracle_join.vbs）。
    wchar_t* buf = NULL;
    int32_t cap = 0, pos = 0;
    for (int32_t i = 0; i < arr->count; i++) {
        int32_t owned = 0;
        BSTR elem = vb6_SA_ReadJoinStrAt(arr, i + arr->lBound, &owned);
        int32_t elemLen = elem ? vb6_BSTR_Len(elem) : 0;
        int32_t need = pos + elemLen + delimLen + 1;
        if (need > cap) {
            int32_t ncap = (need > cap * 2) ? need : cap * 2;
            if (ncap < 64) ncap = 64;
            wchar_t* grown = (wchar_t*)realloc(buf, (size_t)ncap * sizeof(wchar_t));
            if (!grown) {
                free(buf);
                if (ownedDelim) vb6_BSTR_Free(delimB);
                return vb6_BSTR_Empty();
            }
            buf = grown;
            cap = ncap;
        }
        if (elemLen > 0) { memcpy(buf + pos, elem, (size_t)elemLen * sizeof(wchar_t)); pos += elemLen; }
        if (owned) vb6_BSTR_Free(elem);
        if (i < arr->count - 1 && delimLen > 0) {
            memcpy(buf + pos, delimB, (size_t)delimLen * sizeof(wchar_t));
            pos += delimLen;
        }
    }
    if (!buf) { if (ownedDelim) vb6_BSTR_Free(delimB); return vb6_BSTR_Empty(); }
    BSTR result = SysAllocStringLen(buf, (UINT)pos);
    free(buf);
    if (ownedDelim) vb6_BSTR_Free(delimB);
    return result;
}

