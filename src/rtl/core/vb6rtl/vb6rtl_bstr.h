#pragma once
// vb6rtl_bstr.h - BSTR（VB6 字符串类型）与字符串内存管理
// 由 vb6rtl.h 伞头 include；生成代码不要直接 include 本文件
#include "vb6rtl_base.h"

#ifdef __cplusplus
extern "C" {
#endif

// ============================================================
// BSTR - VB6 字符串类型 (OLE BSTR)
// ============================================================

// BSTR 本质是 wchar_t* (指向OLE BSTR长度前缀之后的字符数据)
// Windows: 使用OLE API (SysAllocString/SysFreeString/SysStringLen)
// 非Windows: 自定义malloc实现
typedef wchar_t* BSTR;

// 空BSTR
static inline BSTR vb6_BSTR_Empty(void) {
#ifdef _WIN32
    return SysAllocStringLen(L"", 0);
#else
    return NULL;
#endif
}

// 定长字符串初始化: 返回 len 个 **NUL 字符** (Chr$(0) / vbNullChar) 的 BSTR
// (VB6 `Dim a As String * N`)。
//
// 账 #118 校准 (2026-10-07): VB6 的定长串有**两套**填充, 别混成一套 ——
//   · **未赋值时用 0 填充**。依据两处独立: ① 仓库自带手册 Dim/Private/Static 语句
//     ("定长的字符串则用 0 填充"); ② MSDN 同句英文本 "a fixed-length string is
//     filled with zeros"; ③ 真机口径可查 (用 CopyMemory 取 StrPtr 后 20 字节,
//     未赋值前全是 Chr$(0))。RTrim$/Trim$ **不裁 NUL**, 所以未赋值的定长串拿去做
//     宽字符串 (如 `FindWindowExW` 的类名) 只会得到空串, 这是 VB6 行为不是缺陷
//     (ai/029 里 `FindWindowExW` + `StrPtr("BUTTON")` 那枚探针当年读空就是这么来的)。
//   · **赋值时右侧补空格、超长截右** (见 vb6_LSet / 发码侧 cgen_assign_value_sem.inc)。
// 此前这里补的是空格, 依据是 ai/开发历程/53-M13-FIX4 那句"初始内容为10个空格" ——
// 那句话把"赋值补空格"错记成了"初始化", 本格纠正。
static inline BSTR vb6_BSTR_FixedSTR(int32_t len) {
    if (len <= 0) return vb6_BSTR_Empty();
#ifdef _WIN32
    // SysAllocStringLen(NULL, len) 本身就是零填充 (连 buf[len] 的终止符一起), 显式
    // 再写一遍只为把"0 填充"这条口径落在代码上, 不靠 API 的隐含行为。
    BSTR bstr = SysAllocStringLen(NULL, len);
    if (bstr) { for (int32_t i = 0; i < len; i++) bstr[i] = L'\0'; }
    return bstr;
#else
    return NULL;
#endif
}

// 从宽字符串创建BSTR
// Windows: 使用SysAllocString (分配副本, 可安全释放)
// 非Windows: malloc分配自定义长度前缀
static inline BSTR vb6_BSTR_FromStr(const wchar_t* s) {
    if (!s) return NULL;
#ifdef _WIN32
    return SysAllocString(s);
#else
    size_t len = wcslen(s);
    uint32_t* p = (uint32_t*)malloc(sizeof(uint32_t) + (len + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    *p = (uint32_t)len;
    BSTR bstr = (BSTR)(p + 1);
    memcpy(bstr, s, (len + 1) * sizeof(wchar_t));
    return bstr;
#endif
}

// 账 #305 第50刀 (blade-455): 给「外部 COM 方 (如 WebView2 Options get_*)」的 out-BSTR。
// MS 的 ICoreWebView2*::get_Xxx(BSTR* value) ABI 约定: 交回的串由 **CoTaskMemAlloc** 分配
// (返回指针 == 分配基址, 无 SysAllocString 的 4 字节长度前缀), 调用方用 **CoTaskMemFree** 释放。
// 若误交 vb6_BSTR_FromStr(SysAllocString) 的 BSTR: 它的分配基址是 (返回指针-4), 而 WebView2
// telemetry 直接对返回指针做 CoTaskMemFree → 释放地址比分配基址高 4 字节 → 页堆报
// "corrupted start stamp" (HEAPS_CORRUPTED_HEAP_BLOCK_START_STAMP, 实测崩溃码 c0000374)。
// 本函数按 MS 原生 SDK 口径: 纯 CoTaskMemAlloc 一块 null-terminated 宽缓冲, 返回指针即基址。
static inline BSTR vb6_ComOutBSTR(const wchar_t* s) {
    if (!s) return NULL;
#ifdef _WIN32
    size_t cch = wcslen(s);
    size_t cb = (cch + 1) * sizeof(wchar_t);
    BSTR bstr = (BSTR)CoTaskMemAlloc(cb);
    if (bstr) memcpy(bstr, s, cb);
    return bstr;
#else
    size_t len = wcslen(s);
    BSTR bstr = (BSTR)malloc((len + 1) * sizeof(wchar_t));
    if (bstr) memcpy(bstr, s, (len + 1) * sizeof(wchar_t));
    return bstr;
#endif
}

// 从**定长**宽串创建 BSTR —— 走 SysAllocStringLen, 不按 NUL 截断。
// 专给含**内嵌 NUL** 的串常量用 (VB6 `vbNullChar` / Chr$(0) 拼出的串):
// 普通 vb6_BSTR_FromStr 走 wcslen, 会把内嵌 NUL 当串尾 ⇒ 长度丢失,
// 最直接的受害者是 `s & vbNullChar` 这类「末尾补 NUL」的写法 (ListView 的
// LVN_GETDISPINFO 回调正是靠它给 pszText 落终止符) —— 少了终止符, 控件读越界,
// 屏幕上是「正确文字 + 后接一串乱码」。与 vb6_BSTR_FromBSTR (Fix 161b-decl-out) 同口径。
static inline BSTR vb6_BSTR_FromStrN(const wchar_t* s, int32_t n) {
    if (!s || n <= 0) return vb6_BSTR_Empty();
#ifdef _WIN32
    BSTR r = SysAllocStringLen(NULL, (UINT)n);
    if (!r) return vb6_BSTR_Empty();
    memcpy(r, s, (size_t)n * sizeof(WCHAR));
    r[n] = L'\0';
    return r;
#else
    uint32_t* p = (uint32_t*)malloc(sizeof(uint32_t) + (size_t)(n + 1) * sizeof(wchar_t));
    if (!p) return NULL;
    *p = (uint32_t)n;
    BSTR bstr = (BSTR)(p + 1);
    memcpy(bstr, s, (size_t)n * sizeof(wchar_t));
    bstr[n] = 0;
    return bstr;
#endif
}

// 复制BSTR (创建独立副本, 调用方负责释放)
static inline BSTR vb6_BSTR_FromBSTR(BSTR bstr) {
    if (!bstr) return vb6_BSTR_Empty();
#ifdef _WIN32
    // Fix 161b-decl-out: 必须按 SysStringLen 全量复制, 不能用 SysAllocString ——
    // 后者按 NUL 定长, 会把含内嵌 NUL 的字符串 (VB6 里 `String$(260, 0)` 这种
    // Declare 出参缓冲的标准写法, Len() 应为 260) 截成 0 长度。此前
    // `vb6_BSTR_Assign(&buf, vb6_String(260, 0))` 正是经此把 260 丢成 0,
    // 后续 A 版 API 按 nSize=260 往只有 1 字节的缓冲写 ⇒ 堆越界 (0xC0000374)。
    {
        UINT len = SysStringLen(bstr);
        BSTR r = SysAllocStringLen(NULL, len);
        if (!r) return vb6_BSTR_Empty();
        if (len) memcpy(r, bstr, (size_t)len * sizeof(WCHAR));
        r[len] = L'\0';
        return r;
    }
#else
    return vb6_BSTR_FromStr(bstr);
#endif
}

// 释放BSTR
static inline void vb6_BSTR_Free(BSTR bstr) {
    if (bstr) {
#ifdef _WIN32
        /* 探针 C3_FREE_GUARD=1：交进 SysFreeString 之前先问堆这块是不是真块。
         * McListBox 的残留崩溃是 KERNEL32 RtlFreeHeap 读块头 AV（指针低位带 3），
         * 要分清「真块被二次释放」还是「根本不是 SysAllocString 的指针」。 */
        if (getenv("C3_FREE_GUARD")) {
            void* base = (void*)((char*)bstr - 4);
            if (!HeapValidate(GetProcessHeap(), 0, base)) {
                fprintf(stderr, "[FREEGUARD] bad BSTR %p base=%p\n", (void*)bstr, base);
                fflush(stderr);
                return;
            }
        }
        SysFreeString(bstr);
#else
        uint32_t* p = ((uint32_t*)bstr) - 1;
        free(p);
#endif
    }
}

// M22: BSTR->ANSI conversion (for Declare A-version API ByVal String params)
// Converts BSTR(UTF-16) to GBK multibyte string. Caller must free with vb6_FreeANSI.
static inline char* vb6_BSTR_ToANSI(BSTR bstr) {
    if (!bstr) {
        char* r = (char*)malloc(1);
        if (r) r[0] = '\0';
        return r;
    }
#ifdef _WIN32
    {
        UINT clen = SysStringLen(bstr);
        int byteStr = 1;
        for (UINT i = 0; i < clen; i++) {
            if ((unsigned)bstr[i] > 0xFF) { byteStr = 0; break; }
        }
        if (byteStr) {
            char* buf = (char*)malloc((size_t)clen + 1);
            if (!buf) return NULL;
            for (UINT i = 0; i < clen; i++) buf[i] = (char)(unsigned char)bstr[i];
            buf[clen] = '\0';
            return buf;
        }
    }
    int len = WideCharToMultiByte(CP_ACP, 0, bstr, -1, NULL, 0, NULL, NULL);
    if (len <= 0) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    char* buf = (char*)malloc(len);
    if (!buf) return NULL;
    WideCharToMultiByte(CP_ACP, 0, bstr, -1, buf, len, NULL, NULL);
    return buf;
#else
    // Non-Windows: simplified to UTF-8
    size_t len = wcstombs(NULL, bstr, 0);
    if (len == (size_t)-1) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    char* buf = (char*)malloc(len + 1);
    if (!buf) return NULL;
    wcstombs(buf, bstr, len + 1);
    return buf;
#endif
}

// M22: Free ANSI string buffer
static inline void vb6_FreeANSI(char* ansi) {
    free(ansi);
}

// ANSI 转换后的字节数 (不含结尾 NUL), 与 vb6_BSTR_ToANSI_cap 产出的缓冲容量一致。
// ByVal String 作可写缓冲回写时容量必须按 **ANSI 字节**算 (中文串 9 字符 = 18 字节);
// 早先取 vb6_Len (字符数 9) → FromANSIBufFixed 只转回前 9 个 GBK 字节 ⇒ 长中文标题
// 在第一次 Declare 调用 (DrawTextA) 回写时被腰斩成 "1.0 版经"。
static inline int32_t vb6_BSTR_ToANSILen(BSTR bstr) {
    if (!bstr) return 0;
#ifdef _WIN32
    UINT clen = SysStringLen(bstr);
    if (clen == 0) return 0;
    // Byte-preserving strings (Get # into String / SND_MEMORY WAV buffers):
    // every char is U+0000..U+00FF, so the ANSI byte count is exactly clen.
    {
        int byteStr = 1;
        for (UINT i = 0; i < clen; i++) {
            if ((unsigned)bstr[i] > 0xFF) { byteStr = 0; break; }
        }
        if (byteStr) return (int32_t)clen;
    }
    int len = WideCharToMultiByte(CP_ACP, 0, bstr, (int)clen, NULL, 0, NULL, NULL);
    return len > 0 ? (int32_t)len : 0;
#else
    size_t clen = wcslen(bstr);
    return (int32_t)clen;
#endif
}

// Fix 161b-decl-out: Declare A 版 ByVal String 当**可写缓冲**时的 ANSI 转换。
// 与 vb6_BSTR_ToANSI 的区别: 后者按 NUL 结尾算长度 (-1), 而 VB6 的
// `buf = String$(256, 0)` 内容全是 NUL ⇒ 按 -1 只转出 1 字节, 远小于缓冲容量,
// 被调用方一写就越界 (t1 实测: 只回读到 NUL ⇒ 空串)。这里按 **BSTR 的字符数**
// (SysStringLen, 含内嵌 NUL) 全量转换, 并额外多留 1 字节给终止符, 缓冲容量足够。
static inline char* vb6_BSTR_ToANSI_cap(BSTR bstr) {
    if (!bstr) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
#ifdef _WIN32
    UINT clen = SysStringLen(bstr);
    if (clen == 0) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    // Byte-preserving strings (Get # into String / SND_MEMORY WAV buffers):
    // map U+0000..U+00FF back to their single bytes instead of CP_ACP re-encoding
    // (CP936 corrupts arbitrary binary bytes and expands/shifts them).
    {
        int byteStr = 1;
        for (UINT i = 0; i < clen; i++) {
            if ((unsigned)bstr[i] > 0xFF) { byteStr = 0; break; }
        }
        if (byteStr) {
            char* buf = (char*)malloc((size_t)clen + 1);
            if (!buf) return NULL;
            for (UINT i = 0; i < clen; i++) buf[i] = (char)(unsigned char)bstr[i];
            buf[clen] = '\0';
            return buf;
        }
    }
    int len = WideCharToMultiByte(CP_ACP, 0, bstr, (int)clen, NULL, 0, NULL, NULL);
    if (len <= 0) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    char* buf = (char*)malloc((size_t)len + 1);
    if (!buf) return NULL;
    WideCharToMultiByte(CP_ACP, 0, bstr, (int)clen, buf, len, NULL, NULL);
    buf[len] = '\0';
    return buf;
#else
    size_t clen = wcslen(bstr);
    if (clen == 0) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    size_t len = wcstombs(NULL, bstr, clen);
    if (len == (size_t)-1) { char* r = (char*)malloc(1); if (r) r[0] = '\0'; return r; }
    char* buf = (char*)malloc(len + 1);
    if (!buf) return NULL;
    wcstombs(buf, bstr, clen);
    buf[len] = '\0';
    return buf;
#endif
}

// Fix 161b-decl-out: Declare A 版 ByVal String **出参回写**。
// VB6 里 `Declare Function GetUserName Lib ... (ByVal lpBuffer As String, ...)`
// 的 ByVal String 实参是"可写缓冲"——被调用方填字节后, VB6 按 NUL 截断并把内容
// 回写成新的 String。C3 侧实参是 vb6_BSTR_ToANSI() 的临时副本, 故调用后须把
// 副本按 NUL 截断转回 BSTR (cap 是缓冲容量上限, <=0 表示按 NUL 定长)。
static inline BSTR vb6_BSTR_FromANSIBuf(const char* buf, int32_t cap) {
    if (!buf) return vb6_BSTR_Empty();
#ifdef _WIN32
    // 只取 NUL 前的有效字节; cap 只是上限, 实际以 NUL 为准 (API 写成有终止)
    int n = 0;
    if (cap > 0) {
        while (n < cap && buf[n] != '\0') n++;
    } else {
        while (buf[n] != '\0') n++;
    }
    if (n <= 0) return vb6_BSTR_Empty();
    int wlen = MultiByteToWideChar(CP_ACP, 0, buf, n, NULL, 0);
    if (wlen <= 0) return vb6_BSTR_Empty();
    BSTR r = SysAllocStringLen(NULL, (UINT)wlen);
    if (!r) return vb6_BSTR_Empty();
    MultiByteToWideChar(CP_ACP, 0, buf, n, r, wlen);
    r[wlen] = L'\0';
    return r;
#else
    int n = 0;
    if (cap > 0) { while (n < cap && buf[n] != '\0') n++; } else { while (buf[n] != '\0') n++; }
    if (n <= 0) return vb6_BSTR_Empty();
    size_t wlen = mbstowcs(NULL, buf, (size_t)n);
    if (wlen == (size_t)-1) return vb6_BSTR_Empty();
    wchar_t* tmp = (wchar_t*)malloc((wlen + 1) * sizeof(wchar_t));
    if (!tmp) return vb6_BSTR_Empty();
    mbstowcs(tmp, buf, (size_t)n);
    tmp[wlen] = L'\0';
    BSTR r = vb6_BSTR_FromStr(tmp);
    free(tmp);
    return r;
#endif
}

// 账 #118 续: 定长串 (`As String * N`) 作为 Declare 出参的**整幅回写**。VB6 的定长串
// 变量就是 N 字节内联 ANSI 缓冲, API 写入后尾部的 NUL 也是变量内容的一部分
// (`Left$(sPath, InStr(sPath, Chr$(0)) - 1)` 正是这样读的)。FromANSIBuf 按 NUL
// 截断会把尾部 NUL 丢掉, 这里按 n 字节原样转换 (含 NUL), 供定长串左值使用。
static inline BSTR vb6_BSTR_FromANSIBufFixed(const char* buf, int32_t n) {
    if (!buf || n <= 0) return vb6_BSTR_Empty();
#ifdef _WIN32
    int wlen = MultiByteToWideChar(CP_ACP, 0, buf, n, NULL, 0);
    if (wlen <= 0) return vb6_BSTR_Empty();
    BSTR r = SysAllocStringLen(NULL, (UINT)wlen);
    if (!r) return vb6_BSTR_Empty();
    MultiByteToWideChar(CP_ACP, 0, buf, n, r, wlen);
    r[wlen] = L'\0';
    return r;
#else
    return vb6_BSTR_FromANSIBuf(buf, n);
#endif
}

// 账 #118 续: UDT 定长串字段 (`As String * N`) 的 ABI 表示是内联 `char[N]`
// (VB6 在 UDT 里存 ANSI 字节, 见 cgen_decl.cpp 结构体侧)。下面两枚是它与 BSTR
// 之间的唯一换算出口: 读侧按 NUL 截到 cap 以内, 写侧按 N 右补空格/右截断。
// 账 #305 第四百十八刀 (blade-424): UDT 定长串字段 (`Type T: f As String * N`) 的读侧
//   出口。VB6 真语义: 定长串是**内联 N 字节 ANSI 缓冲** (`SHGetFileInfo` / `FindFirstFile`
//   写完后, 尾部 NUL 也是变量内容的一部分); 于是 `InStr(r.f, Chr$(0))` 找得到 NUL 位置,
//   `Left$(r.f, InStr(...)-1)` 截出真名。改前 `vb6_FixedStrToBSTR → vb6_BSTR_FromANSIBuf`
//   在第一个 NUL 处**截断**, 于是 McListBox 的 `cFileName` 交回长度 1 的 "." (无 NUL),
//   下一站 `Left$(".", 0-1)` 报 err=5, 整个 ScanPath 直接空表 —— 主列表空 (账 #305 第四百十八刀)。
//   与 265 行 `As String * N` Declare 出参回写 (`vb6_BSTR_FromANSIBufFixed`) 同一条口径。
static inline BSTR vb6_FixedStrToBSTR(const char* buf, int32_t cap) {
    return vb6_BSTR_FromANSIBufFixed(buf, cap);
}
static inline void vb6_FixedStrAssign(char* buf, int32_t cap, BSTR value) {
    if (!buf || cap <= 0) return;
    for (int32_t i = 0; i < cap; i++) buf[i] = ' ';
    if (!value) return;
    // b862: 按 BSTR 的完整字符数转换并拷贝 (含内嵌 vbNullChar)。
    // 旧实现遇到第一个 NUL 就停, 把 `"text" & vbNullChar` 赋给 UDT 的 String * N
    // 字段时丢掉 NUL 并用空格填满 → Win32 ANSI 结构体 (NOTIFYICONDATA.szTip)
    // 没有 NUL 终止; 保留内嵌 NUL 才与 VB6 定长串语义一致。
    char* src = vb6_BSTR_ToANSI_cap(value);
    if (!src) return;
    int32_t srcLen = vb6_BSTR_ToANSILen(value);
    int32_t n = srcLen < cap ? srcLen : cap;
    if (n > 0) memcpy(buf, src, (size_t)n);
    vb6_FreeANSI(src);
}
// 赋值右值是"自有临时串"时用这一枚: 写完顺手释放, 与 vb6_LSetFree 同一把尺。
static inline void vb6_FixedStrAssignFree(char* buf, int32_t cap, BSTR value) {
    vb6_FixedStrAssign(buf, cap, value);
    vb6_BSTR_Free(value);
}

/* 账 #305 第四百x刀: 「对象被当 BSTR 直接赋」的兜底 —— 实测 McListBox
 * `mArray(X) = mDrv`（mArray() As String / mDrv As Object）发成裸
 * `vb6_BSTR_Assign(&slot, mDrv)`，把 IDispatch* 当 BSTR 交给 memcpy：
 * 读 src-4 的"长度"字段就是野地址（READ 0x0398CFA4）。
 * 判据：BSTR 头（src-4 的字节长）必须"偶、<=64MB、首尾都可读"；
 * 不像 BSTR 的指针按 VB6 语义走「默认成员 → 串」（Drive 的默认成员是 Path）。 */
static inline int vb6_BSTR_IsPlausible(const wchar_t* s) {
    MEMORY_BASIC_INFORMATION mbi;
    uint32_t bytes;
    if (!s) return 1;
    if (VirtualQuery((const char*)s - 4, &mbi, sizeof(mbi)) != sizeof(mbi)) return 0;
    if (mbi.State != MEM_COMMIT) return 0;
    if (mbi.Protect & (PAGE_NOACCESS | PAGE_GUARD)) return 0;
    bytes = *(const uint32_t*)((const char*)s - 4);
    if ((bytes & 1u) != 0u) return 0;
    if (bytes > 0x04000000u) return 0;
    if (bytes >= 2) {
        if (VirtualQuery((const char*)s + bytes - 2, &mbi, sizeof(mbi)) != sizeof(mbi)) return 0;
        if (mbi.State != MEM_COMMIT) return 0;
        if (mbi.Protect & (PAGE_NOACCESS | PAGE_GUARD)) return 0;
    }
    return 1;
}
BSTR vb6_BSTR_DefaultMemberString(void* obj);

// BSTR赋值 (释放旧值, 复制新值, 防止悬垂指针和双重释放)
// §11.224 (第二百四十二刀): **NULL 要保真**. 真机 .temp/k232p/P348:
//   `s = vbNullString` ⇒ StrPtr(s)=0 (N1/N3), 而 `s = ""` ⇒ 非 0 (N2);
//   函数返回 vbNullString (N6/N8)、String 形参透传 (N7)、`CStr(v)` 的变体槽 (N9)
//   都得把 0 带过去; 反方向 `Left("abc",0)` / `Space(0)` / `Trim("")` 给的是**真空串** (N12..N16)。
// 改前这一句把 NULL 洗成 vb6_BSTR_Empty() ⇒ 所有 NULL 源头在第一次赋值就丢干净。
static inline void vb6_BSTR_Assign(BSTR* target, BSTR source) {
    if (target) {
        if (source && !vb6_BSTR_IsPlausible(source)) {
            BSTR conv = vb6_BSTR_DefaultMemberString((void*)source);
            vb6_BSTR_Assign(target, conv);   /* conv 已是合法 BSTR：走原路 */
            vb6_BSTR_Free(conv);
            return;
        }
        BSTR copy = source ? vb6_BSTR_FromBSTR(source) : NULL;
        vb6_BSTR_Free(*target);
        *target = copy;
    }
}

// 第九十九刀 (C30-11): 晚绑定成员读交回的 BSTR —— 调用已经发生（可能已报 438）。
// BSTR连接
BSTR vb6_BSTR_Concat(BSTR a, BSTR b);

// BSTR连接并释放第一个参数 (用于链式Concat中间节点, 防止临时BSTR泄漏)
// a & b & c → vb6_BSTR_ConcatFree(vb6_BSTR_Concat(a, b), c) → 内层结果被ConcatFree释放
BSTR vb6_BSTR_ConcatFree(BSTR a, BSTR b);

// BSTR转移所有权赋值 (free旧值+直接持有source, 不做deep copy)
// 用于Concat等返回新BSTR的赋值场景, source是返回的新BSTR不存在共享引用
static inline void vb6_BSTR_AssignMove(BSTR* target, BSTR source) {
    if (target) {
        // 自赋值 (`x = IIf(cond, x, x & "\")` 的 cond 分支, 生成器按"所有权转移"发
        // AssignMove, 可 IIf 直接把 x 交回来) 时 source == *target。原样先 Free 再存回
        // = 把一枚已释放的 BSTR 留在槽里, 下一次分配就会复用那块内存并把内容改掉。
        // 实测 tests/ucTreeView ClsTreeExplorer.NormalizePath("C:\"): sDir 变悬垂,
        // 随后 FindFirstFile 分配 "C:\*" 恰好复用该块 -> sDir 读成 "C:\*", 子节点
        // 全部登记成 "C:\*Program Files" 这类假路径, Open cursor folder 三级比对恒不等。
        if (*target != source) vb6_BSTR_Free(*target);
        *target = source;
    }
}

// 第九十九刀 (C30-11 §11.77): 晚绑定成员读交回的 BSTR —— 调用已经发生（可能已报 438）。
// 序号变了 ⇒ 语句中止：**目标一字不动**，把这枚串放掉；否则按转移所有权写入。
// 真机读数 (.temp/k93/vb6probe F6): `s2 = o.NoSuchStringProperty` ⇒ s2 仍是 keep、err=438。
// 改前本仓报 438 之后仍把 s2 清成 ""（错误号对了、值被清）。
// 必顶在 vb6_BSTR_AssignMove 之后：放前面会被当隐式声明（C2371 重定义）。
static inline void vb6_BSTR_AssignMoveIfOk(BSTR* target, BSTR source, int32_t serialBefore) {
    if (serialBefore == vb6_ErrSerial()) {
        vb6_BSTR_AssignMove(target, source);   /* 正常：转手写进目标 */
        return;
    }
    if (source) vb6_BSTR_Free(source);         /* 语句已中止：放掉交回的串，目标一字不动 */
}

// BSTR长度 (返回字符数, 非字节数)
static inline int32_t vb6_BSTR_Len(BSTR bstr) {
    if (!bstr) return 0;
#ifdef _WIN32
    return (int32_t)SysStringLen(bstr);
#else
    uint32_t* p = ((uint32_t*)bstr) - 1;
    return (int32_t)*p;
#endif
}

#ifdef __cplusplus
}
#endif
