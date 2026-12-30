// vb6rtl_file.c - VB6 运行时库: 文件家族：文件 I/O 通道表 + 目录/文件操作 + Get/Put + 文件锁
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 3618~3918 行
//   原第 4115~4181 行
//   原第 4595~4666 行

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
#else
#include <sys/stat.h>  // mkdir
#include <unistd.h>    // rmdir / chdir
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// Fix 197: 路径与文本的平台编码 —— 不再把 UTF-16 硬截成 char
// ============================================================
// C3 的 BSTR 在 Windows 下就是 wchar_t* (UTF-16), 本文件原先却用
// vb6_bstr_to_narrow() 把每个 UTF-16 码元直接截成 1 个 char —— 连 ACP 转换都不是,
// 于是 "新建文件夹" 变成 8 个垃圾字节, Open/Kill/MkDir/RmDir/ChDir/Name/FileCopy
// 在中文 (以及任何非 Latin-1) 路径下一律失败。
//
// 正解不是"转成 ACP 再用窄 API": GBK 编不出韩文/俄文里的字母, 转换会永久丢字
// —— 那是 VB6 自己的局限, 我们复现它的**语义**, 不复现它的**局限**。文件家族的其他
// 成员 (FileLen / GetAttr / SetAttr / Dir / CurDir / Shell / Environ / App.Path) 早
// 就是宽字符直通, 这里只是把它们拉齐:
//   * 路径 —— Windows 把 BSTR 原样交给 _wfopen/_wremove/_wrename/_wmkdir/_wrmdir/
//     _wchdir; 其他平台文件名是字节串, 转 UTF-8。
//   * 文本 (Print# / Write# / LineInput# / Input$) —— 按本平台文本编码编解码
//     (Windows=ACP, 正是 VB6 写文件用的编码), 而不是按码元截断。

// 平台路径持有者: Windows 零拷贝直指 BSTR 本体; 其他平台持有一份 UTF-8 副本。
typedef struct {
#if defined(_WIN32)
    const wchar_t* p;
#else
    char* p;
#endif
} vb6_path;

#if defined(_WIN32)

static vb6_path vb6_path_from(BSTR bstr) {
    vb6_path pp;
    pp.p = bstr ? (const wchar_t*)bstr : L"";  // NULL → 空串, 交给 API 去报"找不到"
    return pp;
}
static void vb6_path_release(vb6_path* pp) { (void)pp; }  // 零拷贝, 无需释放

// mode 都是 ASCII 字面量 ("rb"/"w+b"...), 逐字符加宽即可
static FILE* vb6_path_open(const vb6_path* pp, const char* mode) {
    wchar_t wmode[8];
    int i = 0;
    for (; mode[i] != '\0' && i < 7; i++) wmode[i] = (wchar_t)(unsigned char)mode[i];
    wmode[i] = L'\0';
    return _wfopen(pp->p, wmode);
}
static int vb6_path_remove(const vb6_path* pp) { return _wremove(pp->p); }
static int vb6_path_rename(const vb6_path* a, const vb6_path* b) { return _wrename(a->p, b->p); }
static int vb6_path_mkdir(const vb6_path* pp) { return _wmkdir(pp->p); }
static int vb6_path_rmdir(const vb6_path* pp) { return _wrmdir(pp->p); }
static int vb6_path_chdir(const vb6_path* pp) { return _wchdir(pp->p); }

#else

// UTF-16 → UTF-8。自备编码器: wcstombs 受 C locale 限制, 默认 locale 下非 ASCII 全丢。
static size_t vb6_utf8_put(char* out, uint32_t cp) {
    if (cp < 0x80) {
        out[0] = (char)cp;
        return 1;
    }
    if (cp < 0x800) {
        out[0] = (char)(0xC0 | (cp >> 6));
        out[1] = (char)(0x80 | (cp & 0x3F));
        return 2;
    }
    if (cp < 0x10000) {
        out[0] = (char)(0xE0 | (cp >> 12));
        out[1] = (char)(0x80 | ((cp >> 6) & 0x3F));
        out[2] = (char)(0x80 | (cp & 0x3F));
        return 3;
    }
    out[0] = (char)(0xF0 | (cp >> 18));
    out[1] = (char)(0x80 | ((cp >> 12) & 0x3F));
    out[2] = (char)(0x80 | ((cp >> 6) & 0x3F));
    out[3] = (char)(0x80 | (cp & 0x3F));
    return 4;
}

static vb6_path vb6_path_from(BSTR bstr) {
    vb6_path pp;
    pp.p = NULL;
    int32_t len = vb6_BSTR_Len(bstr);
    char* buf = (char*)malloc((size_t)len * 4 + 1);  // 每个码元最多 4 字节
    if (!buf) return pp;
    size_t n = 0;
    for (int32_t i = 0; i < len; i++) {
        uint32_t cp = (uint32_t)bstr[i];
        if (cp >= 0xD800 && cp <= 0xDBFF && i + 1 < len) {  // 代理对
            uint32_t lo = (uint32_t)bstr[i + 1];
            if (lo >= 0xDC00 && lo <= 0xDFFF) {
                cp = 0x10000 + ((cp - 0xD800) << 10) + (lo - 0xDC00);
                i++;
            }
        } else if (cp >= 0xD800 && cp <= 0xDFFF) {
            cp = 0xFFFD;  // 孤立代理项
        }
        n += vb6_utf8_put(buf + n, cp);
    }
    buf[n] = '\0';
    pp.p = buf;
    return pp;
}
static void vb6_path_release(vb6_path* pp) {
    free(pp->p);
    pp->p = NULL;
}
static FILE* vb6_path_open(const vb6_path* pp, const char* mode) { return fopen(pp->p, mode); }
static int vb6_path_remove(const vb6_path* pp) { return remove(pp->p); }
static int vb6_path_rename(const vb6_path* a, const vb6_path* b) { return rename(a->p, b->p); }
static int vb6_path_mkdir(const vb6_path* pp) { return mkdir(pp->p, 0755); }
static int vb6_path_rmdir(const vb6_path* pp) { return rmdir(pp->p); }
static int vb6_path_chdir(const vb6_path* pp) { return chdir(pp->p); }

#endif

// ---- 文本编解码 (Print# / Write# / LineInput# / Input$) ----
// Windows: ACP —— 与 VB6 写文件完全一致 (中文 Windows 上就是 GBK); 码页编不出的字符
//          由系统默认字符 (通常是 '?') 顶上, 也与 VB6 一致。
// 其他平台: UTF-8。
// 逐码元转换, 所以跨调用拆开的代理对 (emoji) 会退化成 '?' —— VB6 同样处理不了它们。
static void vb6_text_putc(FILE* f, wchar_t ch) {
#if defined(_WIN32)
    char buf[8];
    int n = WideCharToMultiByte(CP_ACP, 0, &ch, 1, buf, (int)sizeof(buf), NULL, NULL);
    if (n <= 0) {
        fputc('?', f);
        return;
    }
    fwrite(buf, 1, (size_t)n, f);
#else
    char buf[4];
    fwrite(buf, 1, vb6_utf8_put(buf, (uint32_t)ch), f);
#endif
}

// 读一个字符; 文件尾或尾巴上的半截序列返回 -1
static int32_t vb6_text_getc(FILE* f) {
#if defined(_WIN32)
    int b = fgetc(f);
    if (b == EOF) return -1;
    char buf[2];
    int n = 1;
    buf[0] = (char)b;
    if (IsDBCSLeadByteEx(CP_ACP, (BYTE)b)) {  // ACP 是双字节码页 (936/932/949...) 时
        int b2 = fgetc(f);
        if (b2 == EOF) return -1;             // 尾巴上只剩半个字符
        buf[1] = (char)b2;
        n = 2;
    }
    wchar_t wc = 0;
    if (MultiByteToWideChar(CP_ACP, 0, buf, n, &wc, 1) != 1) return -1;
    return (int32_t)wc;
#else
    /* UTF-8 增量解码 */
    int b = fgetc(f);
    if (b == EOF) return -1;
    if (b < 0x80) return (int32_t)b;
    if (b < 0xC0) return -1; /* 孤立续字节: 丢弃 */
    int extra = (b >= 0xF0) ? 3 : ((b >= 0xE0) ? 2 : 1);
    int32_t cp = b & ((1 << (6 - extra)) - 1);
    for (int i = 0; i < extra; i++) {
        int c = fgetc(f);
        if (c == EOF) return -1;
        cp = (cp << 6) | (c & 0x3F);
    }
    return cp;
#endif
}

// ============================================================
// 文件 I/O (MVP)
// ============================================================

// VB6文件I/O使用通道号(1-511), 我们用文件指针表实现
// Get # / Put # byte buffer -> BSTR. Whole-buffer ACP conversion: the buffer may
// contain NUL bytes (binary Get), so the NUL-terminated vb6_BSTR_FromANSIBuf path
// is not usable here.
static BSTR vb6_bytes_to_bstr(const char* buf, int32_t n) {
    if (!buf || n <= 0) return vb6_BSTR_Empty();
#if defined(_WIN32)
    // VB6 binary Get # into String is byte-preserving: each file byte occupies
    // one character U+0000..U+00FF, including embedded NUL (CS Internet Tools
    // ModSound.NoiseGet loads a WAV into a String for sndPlaySound SND_MEMORY).
    // CP_ACP decode here corrupts arbitrary binary bytes and cannot round-trip.
    BSTR r = SysAllocStringLen(NULL, (UINT)n);
    if (!r) return vb6_BSTR_Empty();
    for (int32_t i = 0; i < n; i++) r[i] = (wchar_t)(unsigned char)buf[i];
    r[n] = L'\0';
    return r;
#else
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

#define VB6_MAX_FILES 32
static FILE* vb6_file_table[VB6_MAX_FILES] = {0};
static int32_t vb6_file_mode[VB6_MAX_FILES] = {0};  // 1=Input, 2=Output, 4=Random, 8=Append, 16=Binary
static int32_t vb6_file_reclen[VB6_MAX_FILES] = {0}; // P8.2: 记录长度 (Random模式)
static int32_t vb6_width_table[VB6_MAX_FILES] = {0}; // P22-08: Width# 行宽 (0=不限)
static int32_t vb6_col_table[VB6_MAX_FILES] = {0};   // P22-08: 当前列位置

int32_t vb6_FreeFile(void) {
    for (int32_t i = 1; i < VB6_MAX_FILES; i++) {
        if (!vb6_file_table[i]) return i;
    }
    return -1;  // 无可用通道
}

// P21-17: FileAttr — 查询已打开文件的属性
//   attribute=1 → 文件模式 (1=Input, 2=Output, 4=Random, 8=Append, 16=Binary)
//   attribute=2 → 操作系统文件句柄
// 声明见 vb6rtl_class_com.h. 此前只有声明没有定义 → 用到即 LNK2019.
// 通道未打开时按 VB6 语义报错 52 (Bad file name or number).
int32_t vb6_FileAttr(int32_t filenumber, int32_t attribute) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) {
        vb6_RaiseError(52, vb6_BSTR_FromStr(L"Bad file name or number"));
        return 0;
    }
    if (attribute == 1) return vb6_file_mode[filenumber];
    if (attribute == 2) return (int32_t)_fileno(vb6_file_table[filenumber]);
    return 0;
}

int32_t vb6_Open(BSTR pathname, int32_t mode, int32_t access, int32_t filenumber, int32_t reclength) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES) return 0;
    if (vb6_file_table[filenumber]) return 0;  // 已打开

    const char* modeStr = "";
    switch (mode) {
        case 1: modeStr = "rb"; break;   // Input (binary: VB6 uses CRLF explicitly)
        case 2: modeStr = "wb"; break;   // Output
        case 4: modeStr = "r+b"; break; // Random
        case 8: modeStr = "ab"; break;   // Append
        case 16: modeStr = "r+b"; break; // Binary (读写)
        default: return 0;
    }

    vb6_path path = vb6_path_from(pathname);

    // Random/Binary模式需要读写, 尝试打开已有文件, 不存在则创建.
    // b947: 必须尊重 Access 子句 —— Access Read 用 "rb" 打开;
    // 旧代码一律 "r+b" 再退回 "w+b", 只读文件(如 ReadOnly 图标)必失败.
    FILE* f = NULL;
    if (mode == 4 || mode == 16) {
        int32_t acc = (access == 0) ? 3 : access;  // 未写 Access: Binary/Random 默认 Read Write
        if (acc == 1) {
            f = vb6_path_open(&path, "rb");
        } else if (acc == 2) {
            f = vb6_path_open(&path, "r+b");
            if (!f) f = vb6_path_open(&path, "wb");
        } else {
            f = vb6_path_open(&path, "r+b");
            if (!f) f = vb6_path_open(&path, "w+b");
        }
    } else {
        f = vb6_path_open(&path, modeStr);
    }
    vb6_path_release(&path);

    if (!f) {
        vb6_RaiseError(53, vb6_BSTR_FromStr(L"File not found"));
        return 0;
    }
    vb6_file_table[filenumber] = f;
    vb6_file_mode[filenumber] = mode;
    vb6_file_reclen[filenumber] = (reclength > 0) ? reclength : 128;  // P8.2: 默认128
    vb6_width_table[filenumber] = 0;  // P22-08: reset width on open
    vb6_col_table[filenumber] = 0;    // P22-08: reset column on open
    return -1;  // True
}

int32_t vb6_Close(int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES) return 0;
    if (vb6_file_table[filenumber]) {
        fclose(vb6_file_table[filenumber]);
        vb6_file_table[filenumber] = NULL;
        vb6_file_mode[filenumber] = 0;
        vb6_file_reclen[filenumber] = 0;
        vb6_width_table[filenumber] = 0;  // P22-08
        vb6_col_table[filenumber] = 0;    // P22-08
    }
    return -1;
}

int32_t vb6_CloseAll() {
    int count = 0;
    for (int i = 1; i < VB6_MAX_FILES; i++) {
        if (vb6_file_table[i]) {
            fclose(vb6_file_table[i]);
            vb6_file_table[i] = NULL;
            vb6_file_mode[i] = 0;
            vb6_file_reclen[i] = 0;
            vb6_width_table[i] = 0;  // P22-08
            vb6_col_table[i] = 0;    // P22-08
            count++;
        }
    }
    return count;
}

int32_t vb6_EOF(int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return -1;
    FILE* f = vb6_file_table[filenumber];
    int c = fgetc(f);
    if (c == EOF) return -1;  // True
    ungetc(c, f);
    return 0;  // False
}

int32_t vb6_LOF(int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    FILE* f = vb6_file_table[filenumber];
    long cur = ftell(f);
    fseek(f, 0, SEEK_END);
    long size = ftell(f);
    fseek(f, cur, SEEK_SET);
    return (int32_t)size;
}

int32_t vb6_Loc(int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    // 简化: 返回当前字节位置 / 128 (VB6 Random模式)
    return (int32_t)(ftell(vb6_file_table[filenumber]) / 128) + 1;
}

// P21-13: Seek function — return current file position
int32_t vb6_SeekFunc(int32_t filenumber) {
    // Fix 197: 上界是表长 VB6_MAX_FILES, 原写 255 → filenumber=100 越界读文件表
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    return (int32_t)(ftell(vb6_file_table[filenumber]) + 1);  // VB6 is 1-based
}

// P21-13: Seek statement — set file position
void vb6_SeekStmt(int32_t filenumber, int32_t position) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return;
    fseek(vb6_file_table[filenumber], (long)(position - 1), SEEK_SET);  // VB6 is 1-based
}


// P22-08: Width# — 设置文件输出行宽
void vb6_Width(int32_t filenumber, int32_t width) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES) return;
    vb6_width_table[filenumber] = width;
}

void vb6_Print(int32_t filenumber, BSTR s) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return;
    FILE* f = vb6_file_table[filenumber];
    int32_t w = vb6_width_table[filenumber];  // P22-08: Width# supported line width
    if (s) {
        int32_t len = vb6_BSTR_Len(s);
        for (int32_t i = 0; i < len; i++) {
            // Fix 197: 按**字符** (不是按字节) 判断与计列宽 —— 编成 ACP/UTF-8 后一个
            // 汉字占 2~3 字节, 原先的 (char) 截断既写错内容, 也让列宽算错。
            wchar_t ch = (wchar_t)s[i];
            if (ch == L'\r' || ch == L'\n') {
                // VB6: string content CR/LF written as-is (binary mode, no text-mode conversion)
                vb6_text_putc(f, ch);
                vb6_col_table[filenumber] = 0;
            } else {
                if (w > 0 && vb6_col_table[filenumber] >= w) {
                    vb6_text_putc(f, L'\r');
                    vb6_text_putc(f, L'\n');
                    vb6_col_table[filenumber] = 0;
                }
                vb6_text_putc(f, ch);
                vb6_col_table[filenumber]++;
            }
        }
    }
    // VB6 Print always terminates with CRLF
    vb6_text_putc(f, L'\r');
    vb6_text_putc(f, L'\n');
    vb6_col_table[filenumber] = 0;
    fflush(f);
}
void vb6_Write(int32_t filenumber, BSTR s) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return;
    FILE* f = vb6_file_table[filenumber];
    fputc('"', f);
    if (s) {
        int32_t len = vb6_BSTR_Len(s);
        for (int32_t i = 0; i < len; i++) vb6_text_putc(f, (wchar_t)s[i]);
    }
    fputc('"', f);
    fputc(',', f);  // VB6 Write用逗号分隔
    fflush(f);
}

// ============================================================
// Print # / Write # —— 数值与分隔语义 (按真 VB6 实测写盘字节对齐)
// ============================================================
// 口径来源 = .temp/m4/vb6num (VB6.EXE /make 编出的参照工程, 逐文件 dump 字节)。
// 实测结论 (与文档不一致处以实测为准):
//   Print #  数值 = Str 语义: **非负**一个前导空格, 负数由 '-' 占位 (实测 "-123 "),
//            尾部恒一个空格。Single 7 位有效数字 / Double 15 位;
//            定点/指数按「去尾零后需要的小数位 <= 7 / 15」判 (账 #305 §11.297, 与 CStr 的
//            vb6_NumToBSTRDefault 同口径), 超出用指数 "1E+20" (大写 E, 与 %g 的小写 e 不同)。
//   Write #  数值 = 去掉 Str 前导空格的文本, 且 |x|<1 时**去掉前导 0** (0.25 → ".25")。
//   Print #  Date    = 本地化 CStr(日期) + 尾空格, 无前导空格;[0,1) 只有时间 "H:MM:SS "。
//   Write #  Date    = "#YYYY-MM-DD HH:MM:SS#"。
//   Boolean: Print "True"/"False"; Write "#TRUE#"/"#FALSE#"。
//   Empty:   两者都写空; Null: Print "Null", Write "#NULL#"。
//   Write #  字符串带引号 (内部 " 双写), 项间恒为逗号 (与源码里 ; 还是 , 无关),
//            整条语句末尾一个 CRLF。
//   Print #  ';' 不换行, ',' 补到下一 14 列区, 语句末尾 CRLF。
// 本函数族只产出**文本**; 分隔/换行由 vb6_PrintText / vb6_WriteText 统一负责,
// 避免把两套格式写进同一段代码 (上一刀 B11 的教训: Print/Write 是两种语义)。

// 账 #305 §11.297 (第四百六十刀): 「通用数值」文本不再自带一份实现 —— 这里原先是一个
// 「最短往返」搜索 (prec = 1..P, 每轮 strtod 回读), 有三处与真机不符 (.temp/numprobe 的
// B / E 段, 真机 Print # 读数):
//   ① 指数分支用 %.*g, 而 %g 对指数 -1..-4 自己又选回定点: 0.0001234567890123 打定点
//      (真机 1.234567890123E-04)、0.0123456789012345 打定点 (真机 1.23456789012345E-02);
//   ② 定点分支不剥尾零: Single 0.0001! 打 "0.00010" (真机 0.0001);
//   ③ 指数用 floor(log10(av)) 估, 在 10 的幂下方差一位 (0.0001! 的 float 值略小于 1e-4)。
// 现在与 CStr / Str / Format / Debug.Print 同走 vb6rtl_conv.c 的 vb6_NumToTextA。
// 实测边界 (与那边同一批读数): Double 1E-15 定点 (15 位小数), 1.5E-15 指数 (需 16 位);
// 1E+15 指数 (整数位 16 > 15); 999999999999999 定点。

static BSTR vb6_file_bstr_from_narrow(const char* s) {
    wchar_t wbuf[128];
    MultiByteToWideChar(CP_ACP, 0, s, -1, wbuf, 128);
    return vb6_BSTR_FromStr(wbuf);
}

// mode: 0 = Print #, 1 = Write #
static BSTR vb6_file_pad_number(const char* nbuf, int32_t mode) {
    char out[80];
    if (mode == 1) {
        // Write #: 去掉前导 0 (0.25 → .25, -0.25 → -.25); 这些数字已无前导空格。
        if (nbuf[0] == '-' && nbuf[1] == '0' && nbuf[2] == '.')
            snprintf(out, sizeof(out), "-%s", nbuf + 2);
        else if (nbuf[0] == '0' && nbuf[1] == '.')
            snprintf(out, sizeof(out), "%s", nbuf + 1);
        else
            snprintf(out, sizeof(out), "%s", nbuf);
    } else {
        // Print #: Str 语义 —— **非负**才留前导空格, 负数由 '-' 自己占那一格
        // (实测 " -123 " 不成立; 正确是 "-123 "), 尾部恒有一个空格。
        if (nbuf[0] == '-') snprintf(out, sizeof(out), "%s ", nbuf);
        else                snprintf(out, sizeof(out), " %s ", nbuf);
    }
    return vb6_file_bstr_from_narrow(out);
}

// mode: 0 = Print #, 1 = Write #
BSTR vb6_FileNumText(double v, int32_t isSingle, int32_t mode) {
    char nbuf[128];
    vb6_NumToTextA(nbuf, sizeof(nbuf), v, isSingle ? 1 : 0);
    return vb6_file_pad_number(nbuf, mode);
}

// 账 #305 §11.296 (第四百五十九刀): Print # / Write # 的 Currency 档。数值那一半问
// vb6_CurScaledTextA (定点 4 位, 不受 15 位约束; 真机 A10/A11/A12/A16/A19 读数:
// 922337203685477.5807 / 123456789012345.6789 / 100000000000000 / 123456789012.3456 /
// 100000000000000.0001), 前导/尾随空格与去前导零沿用 vb6_FileNumText 的那两条规则。
// 改前 Currency 与 Double 共用 15 位口径: 1E+14 打 " 1E+14 "、第 16 位有效数字被丢。
BSTR vb6_FileCurScaledText(int64_t scaled, int32_t mode) {
    char nbuf[48];
    vb6_CurScaledTextA(nbuf, sizeof(nbuf), scaled);
    return vb6_file_pad_number(nbuf, mode);
}

BSTR vb6_FileCurText(double v, int32_t mode) {
    return vb6_FileCurScaledText(vb6_CurrencyScale(v), mode);
}

BSTR vb6_FileLongText(int64_t v, int32_t mode) {
    char out[48];
    if (mode == 1) snprintf(out, sizeof(out), "%lld", (long long)v);
    else           snprintf(out, sizeof(out), v < 0 ? "%lld " : " %lld ", (long long)v);
    return vb6_file_bstr_from_narrow(out);
}

BSTR vb6_FileBoolText(int32_t v, int32_t mode) {
    const wchar_t* t;
    if (mode == 1) t = v ? L"#TRUE#" : L"#FALSE#";
    else           t = v ? L"True" : L"False";
    return vb6_BSTR_FromStr(t);
}

BSTR vb6_FileDateText(double v, int32_t mode) {
    wchar_t wbuf[96];
    if (mode == 1) {
        SYSTEMTIME st;
        if (!VariantTimeToSystemTime(v, &st)) return vb6_BSTR_FromStr(L"#1899-12-30 00:00:00#");
        // §11.200 (第二百一十七刀): Write # 的时间部分为零就**整段不写**。真机 P273
        // (p273w.txt): CDate(0) → "#1899-12-30#"、CDate(1) → "#1899-12-31#"、
        // CDate(0.0000001) → "#1899-12-30#"; 而 0.5 仍是 "#1899-12-30 12:00:00#"、
        // -1.5 是 "#1899-12-29 12:00:00#"。改前一律带上 " 00:00:00"。
        if (st.wHour == 0 && st.wMinute == 0 && st.wSecond == 0) {
            swprintf(wbuf, 96, L"#%04d-%02d-%02d#", st.wYear, st.wMonth, st.wDay);
            return vb6_BSTR_FromStr(wbuf);
        }
        swprintf(wbuf, 96, L"#%04d-%02d-%02d %02d:%02d:%02d#",
                 st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond);
        return vb6_BSTR_FromStr(wbuf);
    }
    // P21 实测修正: 序列值在 (−1,1)（只有时间部分，向零截断后整数位为 0）时 VB6
    // 只输出 "H:MM:SS "，不带 1899/12/30 —— 实测 "15:04:05 " 与 "0:00:00 "（小时不补零）。
    // §11.199 (第二百一十六刀): 窗口从 [0,1) 改成 (−1,1) —— 真机 P271 N8
    // `Print #f, CDate(-0.5)` 给 "12:00:00 "（只给时间）；N2 的 -1.5 仍带日期。
    // 负数的时间分量取**绝对值**（OLE 日期对负数就是「日期 = 向零截断 + 时间 = |小数|"）：
    // 真机 -0.5 → 12:00:00、-0.25 → 6:00:00。
    // §11.201 (第二百一十八刀): 判据改问 vb6_fmtDatePartIsZero —— 四入到 24:00 就整整
    // 进一天，`Print #f, CDate(0.9999999)` 真机给 "1899/12/31 "（不是 "23:59:59 "）。
    if (vb6_fmtDatePartIsZero(v)) {
        double frac = v < 0 ? -v : v;
        int32_t sec = (int32_t)(frac * 86400.0 + 0.5);
        if (sec >= 86400) sec = 86399;
        swprintf(wbuf, 96, L"%d:%02d:%02d ", sec / 3600, (sec / 60) % 60, sec % 60);
        return vb6_BSTR_FromStr(wbuf);
    }
    BSTR d = vb6_CStrDate(v);
    int32_t n = d ? vb6_BSTR_Len(d) : 0;
    if (n > 90) n = 90;
    for (int32_t i = 0; i < n; i++) wbuf[i] = (wchar_t)d[i];
    wbuf[n] = L' ';
    wbuf[n + 1] = L'\0';
    return vb6_BSTR_FromStr(wbuf);
}

// Variant 档 (Empty/Null/Decimal/运行期类型变化的表达式)。
// 只处理**值语义**: 字符串原样交回 (Write 的引号由调用点按静态类型决定),
// 对象档不在本格范围 (VB6 Print 对对象本身也有自己的一套, 与本刀无关)。
BSTR vb6_FileVariantText(vb6_VARIANT v, int32_t mode) {
    wchar_t wbuf[128];
    switch (v.vt) {
    case vb6_vtEmpty:
        return vb6_BSTR_FromStr(L"");
    case vb6_vtNull:
        return vb6_BSTR_FromStr(mode == 1 ? L"#NULL#" : L"Null");
    case vb6_vtBoolean:
        return vb6_FileBoolText(v.boolVal ? 1 : 0, mode);
    case vb6_vtBSTR:
        return vb6_BSTR_FromStr(v.bstrVal ? v.bstrVal : L"");
    case vb6_vtDate:
        return vb6_FileDateText(v.dblVal, mode);
    case vb6_vtDecimal: {
#ifndef _WIN64
        if (!v.pdecVal) return vb6_BSTR_FromStr(L"");
#endif
        BSTR b = NULL;
        DECIMAL* pd = &vb6_VARIANT_DECVAL(v);
        if (VarBstrFromDec(pd, LOCALE_USER_DEFAULT, 0, &b) != S_OK || !b)
            return vb6_BSTR_FromStr(L"");
        int32_t n = vb6_BSTR_Len(b);
        if (n > 120) n = 120;
        if (mode == 1) {
            // Write #: 去前导 0 (0.25 → .25, -0.25 → -.25)
            int32_t i = 0, k = 0;
            if (n > 2 && b[0] == L'-' && b[1] == L'0' && b[2] == L'.') {
                wbuf[i++] = L'-'; k = 2;
            } else if (n > 1 && b[0] == L'0' && b[1] == L'.') {
                k = 1;
            }
            for (; k < n; k++) wbuf[i++] = (wchar_t)b[k];
            wbuf[i] = L'\0';
        } else {
            // Print #: 与 vb6_FileNumText 同一规则 —— **非负**才有前导空格,
            // 负数由 '-' 自己占位; 尾部恒一个空格 (实测 " 3.25 " / "-0.25 ")。
            int32_t i = 0;
            if (n == 0 || b[0] != L'-') wbuf[i++] = L' ';
            for (int32_t k = 0; k < n; k++) wbuf[i++] = (wchar_t)b[k];
            wbuf[i] = L' ';
            wbuf[i + 1] = L'\0';
        }
        SysFreeString(b);
        return vb6_BSTR_FromStr(wbuf);
    }
    case vb6_vtInteger:
        return vb6_FileLongText((int64_t)v.iVal, mode);
    case vb6_vtByte:  /* = VT_UI1: 必须读 bVal, iVal 是 2 字节槽 */
        return vb6_FileLongText((int64_t)v.bVal, mode);
    case vb6_vtLong:
        return vb6_FileLongText((int64_t)v.lVal, mode);
    /* 账 #305 §B155/B171 同族：Variant 装 I8 / SByte / UInteger / ULong / ULongLong 时
     * 同样要按数值格式写盘，不能落 default 静默交空串。 */
    case (vb6_vartype)VT_I8:
        return vb6_FileLongText(v.llVal, mode);
    case (vb6_vartype)VT_I1:
        return vb6_FileLongText((int64_t)v.sbVal, mode);
    case (vb6_vartype)VT_UI2:
        return vb6_FileLongText((int64_t)v.usVal, mode);
    case (vb6_vartype)VT_UI4:
        return vb6_FileLongText((int64_t)v.ulVal, mode);
    case (vb6_vartype)VT_UI8:
        return vb6_FileLongText((int64_t)v.ullVal, mode);
    case vb6_vtSingle:
        return vb6_FileNumText((double)v.fltVal, 1, mode);
    case vb6_vtDouble:
        return vb6_FileNumText(v.dblVal, 0, mode);
    case vb6_vtCurrency:
        /* 账 #305 §11.296: 按 cyVal 定标整数出字 (之前先落 double 再走 15 位, 丢第 16 位)。 */
        return vb6_FileCurScaledText(v.cyVal, mode);
    default:
        return vb6_BSTR_FromStr(L"");
    }
}

// Print # 单项: 写文本 + 分隔。sep: 0=行尾, 1=';' (不换行), 2=',' (补到 14 列区)
void vb6_PrintText(int32_t filenumber, BSTR s, int32_t sep) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return;
    FILE* f = vb6_file_table[filenumber];
    int32_t w = vb6_width_table[filenumber];
    if (s) {
        int32_t len = vb6_BSTR_Len(s);
        for (int32_t i = 0; i < len; i++) {
            wchar_t ch = (wchar_t)s[i];
            if (ch == L'\r' || ch == L'\n') {
                vb6_text_putc(f, ch);
                vb6_col_table[filenumber] = 0;
            } else {
                if (w > 0 && vb6_col_table[filenumber] >= w) {
                    vb6_text_putc(f, L'\r');
                    vb6_text_putc(f, L'\n');
                    vb6_col_table[filenumber] = 0;
                }
                vb6_text_putc(f, ch);
                vb6_col_table[filenumber]++;
            }
        }
    }
    if (sep == 2) {
        do {
            vb6_text_putc(f, L' ');
            vb6_col_table[filenumber]++;
        } while (vb6_col_table[filenumber] % 14 != 0);
    } else if (sep == 0) {
        vb6_text_putc(f, L'\r');
        vb6_text_putc(f, L'\n');
        vb6_col_table[filenumber] = 0;
    }
    fflush(f);
}

// Write # 单项: isString=1 时加引号并把内部 " 双写; sep 与 Print 同义, 但 Write 项间恒为逗号。
void vb6_WriteText(int32_t filenumber, BSTR s, int32_t isString, int32_t sep) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return;
    FILE* f = vb6_file_table[filenumber];
    if (isString) {
        fputc('"', f);
        if (s) {
            int32_t len = vb6_BSTR_Len(s);
            for (int32_t i = 0; i < len; i++) {
                wchar_t ch = (wchar_t)s[i];
                if (ch == L'"') { vb6_text_putc(f, L'"'); vb6_text_putc(f, L'"'); }
                else            { vb6_text_putc(f, ch); }
            }
        }
        fputc('"', f);
    } else if (s) {
        int32_t len = vb6_BSTR_Len(s);
        for (int32_t i = 0; i < len; i++) vb6_text_putc(f, (wchar_t)s[i]);
    }
    if (sep == 2) fputc(',', f);
    else if (sep == 0) { fputc('\r', f); fputc('\n', f); }
    fflush(f);
}

BSTR vb6_LineInput(int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber])
        return vb6_BSTR_Empty();
    FILE* f = vb6_file_table[filenumber];

    // Fix 197: 按本平台文本编码逐字符读。原先 fgets + 逐字节零扩展, 中文文件读回来
    // 是乱码; 而且单行被 4096 字节的栈缓冲硬截断。现在无行长上限, 编码也对。
    int32_t cap = 256, len = 0;
    wchar_t* buf = (wchar_t*)malloc((size_t)cap * sizeof(wchar_t));
    if (!buf) return vb6_BSTR_Empty();

    for (;;) {
        int32_t ch = vb6_text_getc(f);
        if (ch < 0) break;  // EOF (或尾巴上的半截序列)
        if (ch == L'\r' || ch == L'\n') {
            if (ch == L'\r') {
                // CRLF 只算一个换行: 吃掉成对的 LF, 不是 LF 就只推回这一个字节
                int nx = fgetc(f);
                if (nx != '\n' && nx != EOF) ungetc(nx, f);
            }
            break;
        }
        if (len + 1 >= cap) {
            cap *= 2;
            wchar_t* grown = (wchar_t*)realloc(buf, (size_t)cap * sizeof(wchar_t));
            if (!grown) break;
            buf = grown;
        }
        buf[len++] = (wchar_t)ch;
    }
    buf[len] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

int32_t vb6_Input(int32_t filenumber, BSTR* outVar) {
    // 简化: 读取一行
    BSTR result = vb6_LineInput(filenumber);
    if (outVar) *outVar = result;
    return (result != NULL) ? -1 : 0;
}

// P15.4: Input function - reads count characters from file
// Fix <vbeclipse>: 形参序改成 (count, filenumber) —— cgen 按 VB6 源码序发射
// `Input$(3, ch)` → vb6_InputString(3, ch) (2026-10-05 t6.bas 实测, 旧序把 3 当
// 通道号、ch 当字符数, 通道表越界恒返 NULL, Input$ 从来就没读到过东西)。
// InputB 同口径。
BSTR vb6_InputString(int32_t count, int32_t filenumber) {
    // Fix 197: 通道号上界是 VB6_MAX_FILES (表长), 不是 511 —— 原先 filenumber=100
    // 会越界读 vb6_file_table[100]。
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return NULL;
    if (count <= 0) return vb6_BSTR_Empty();
    wchar_t* buf = (wchar_t*)malloc(((size_t)count + 1) * sizeof(wchar_t));
    if (!buf) return NULL;
    int32_t read = 0;
    for (int32_t i = 0; i < count; i++) {
        // Fix 197: count 是**字符**数, 按文本编码解码, 不再按字节零扩展
        int32_t ch = vb6_text_getc(vb6_file_table[filenumber]);
        if (ch < 0) break;
        buf[read++] = (wchar_t)ch;
    }
    buf[read] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

// Fix <vbeclipse>: InputB$ — 按字节读文件 (不经过文本解码), 与 Input$ 的
// "按字符/文本编码"相对。VB6 里 InputB 常配 Binary 通道读协议头/定长记录。
// 载体口径同 LeftB/RightB/MidB: 一个 wchar 存一个字节 (0-255)。
BSTR vb6_InputB(int32_t count, int32_t filenumber) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return NULL;
    if (count <= 0) return vb6_BSTR_Empty();
    wchar_t* buf = (wchar_t*)malloc(((size_t)count + 1) * sizeof(wchar_t));
    if (!buf) return NULL;
    int32_t read = 0;
    for (int32_t i = 0; i < count; i++) {
        int32_t ch = fgetc(vb6_file_table[filenumber]);
        if (ch == EOF) break;
        buf[read++] = (wchar_t)(ch & 0xFF);
    }
    buf[read] = L'\0';
    BSTR result = vb6_BSTR_FromStr(buf);
    free(buf);
    return result;
}

int32_t vb6_Kill(BSTR pathname) {
    vb6_path path = vb6_path_from(pathname);
    int rc = vb6_path_remove(&path);
    vb6_path_release(&path);
    return (rc == 0) ? -1 : 0;
}

int32_t vb6_MkDir(BSTR pathname) {
    vb6_path path = vb6_path_from(pathname);
    int rc = vb6_path_mkdir(&path);
    vb6_path_release(&path);
    return (rc == 0) ? -1 : 0;
}

int32_t vb6_RmDir(BSTR pathname) {
    vb6_path path = vb6_path_from(pathname);
    int rc = vb6_path_rmdir(&path);
    vb6_path_release(&path);
    return (rc == 0) ? -1 : 0;
}

int32_t vb6_ChDir(BSTR pathname) {
    vb6_path path = vb6_path_from(pathname);
    int rc = vb6_path_chdir(&path);
    vb6_path_release(&path);
    return (rc == 0) ? -1 : 0;
}

int32_t vb6_ChDrive(BSTR drive) {
    // P20-49: 尝试切换驱动器, 失败也返回成功(空操作兼容)
#ifdef _WIN32
    if (drive && SysStringLen(drive) > 0) {
        int driveNum = towupper(drive[0]) - 'A' + 1;
        _chdrive(driveNum);
    }
#endif
    return 0;  // VB6 ChDrive是Sub, 无返回值, 始终返回0
}

int32_t vb6_Name(BSTR oldPath, BSTR newPath) {
    vb6_path a = vb6_path_from(oldPath);
    vb6_path b = vb6_path_from(newPath);
    int rc = vb6_path_rename(&a, &b);
    vb6_path_release(&a);
    vb6_path_release(&b);
    return (rc == 0) ? -1 : 0;
}

int32_t vb6_FileCopy(BSTR source, BSTR destination) {
    vb6_path src = vb6_path_from(source);
    vb6_path dst = vb6_path_from(destination);
    FILE* sf = vb6_path_open(&src, "rb");
    if (!sf) {
        vb6_path_release(&src);
        vb6_path_release(&dst);
        return 0;
    }
    FILE* df = vb6_path_open(&dst, "wb");
    vb6_path_release(&src);
    vb6_path_release(&dst);
    if (!df) { fclose(sf); return 0; }
    char buf[4096];
    size_t n;
    while ((n = fread(buf, 1, sizeof(buf), sf)) > 0) {
        fwrite(buf, 1, n, df);
    }
    fclose(sf);
    fclose(df);
    return -1;
}

// ============================================================
// P8.2: 随机/二进制文件访问 (Get/Put)
// ============================================================

int32_t vb6_Get(int32_t filenumber, int32_t recnumber, void* varPtr, int32_t varSize) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    FILE* f = vb6_file_table[filenumber];
    int32_t mode = vb6_file_mode[filenumber];

    // varSize == 0 is the codegen sentinel for a variable-length String target
    // (GetStmt emits sizeExpr = "0" for knownBstrVars_). VB6 Get/Put on a String
    // uses no length prefix: it transfers exactly the CURRENT length of the
    // string (VB6 file I/O is byte-oriented, one ACP byte per character).
    // `s = Space$(LOF(f)): Get #f, , s` is the classic whole-file read
    // (VBWolf modEpisodes.bas:32) and only works with that rule. Before this,
    // varSize=0 fell through to fread(..., 0, ...): not a single byte was read,
    // the string stayed Space$ blanks and every line looked blank
    // (symptom: "No levels are listed in ...episodes.txt").
    if (varSize == 0) {
        BSTR* pstr = (BSTR*)varPtr;
        int32_t want = (pstr && *pstr) ? vb6_BSTR_Len(*pstr) : 0;
        if (want <= 0) return -1;
        char* buf = (char*)malloc((size_t)want + 1);
        if (!buf) return 0;
        size_t got = fread(buf, 1, (size_t)want, f);
        buf[got] = '\0';
        BSTR nv = vb6_bytes_to_bstr(buf, (int32_t)got);
        free(buf);
        vb6_BSTR_AssignMove(pstr, nv);
        return -1;
    }

    if (mode == 4) {
        // Random模式: recnumber是1-based记录号, 按reclength定位
        int32_t reclen = vb6_file_reclen[filenumber];
        if (reclen <= 0) reclen = 128;
        long pos = (long)(recnumber - 1) * reclen;
        fseek(f, pos, SEEK_SET);
        // 读取min(varSize, reclen)字节
        int32_t readLen = (varSize < reclen) ? varSize : reclen;
        size_t n = fread(varPtr, 1, readLen, f);
        // 不足部分填零
        if ((int32_t)n < varSize) {
            memset((char*)varPtr + n, 0, varSize - n);
        }
    } else if (mode == 16) {
        // Binary模式: recnumber是1-based字节位置
        if (recnumber > 0) {
            fseek(f, (long)(recnumber - 1), SEEK_SET);
        }
        fread(varPtr, 1, varSize, f);
    } else {
        return 0;  // 不支持的模式
    }
    return -1;  // True
}

int32_t vb6_Put(int32_t filenumber, int32_t recnumber, void* varPtr, int32_t varSize) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    FILE* f = vb6_file_table[filenumber];
    int32_t mode = vb6_file_mode[filenumber];

    // Same sentinel as vb6_Get: Put of a String writes its characters as ACP
    // bytes, no length prefix (VB6 semantics; symmetric with the read side).
    if (varSize == 0) {
        BSTR s = varPtr ? *(BSTR*)varPtr : NULL;
        int32_t len = s ? vb6_BSTR_Len(s) : 0;
        for (int32_t i = 0; i < len; i++) vb6_text_putc(f, (wchar_t)s[i]);
        fflush(f);
        return -1;
    }

    if (mode == 4) {
        // Random模式: recnumber是1-based记录号, 按reclength定位
        int32_t reclen = vb6_file_reclen[filenumber];
        if (reclen <= 0) reclen = 128;
        long pos = (long)(recnumber - 1) * reclen;
        fseek(f, pos, SEEK_SET);
        // 写入min(varSize, reclen)字节, 不足部分填零
        int32_t writeLen = (varSize < reclen) ? varSize : reclen;
        fwrite(varPtr, 1, writeLen, f);
        if (writeLen < reclen) {
            // 记录剩余部分填零
            char zero = 0;
            for (int32_t i = writeLen; i < reclen; i++) fwrite(&zero, 1, 1, f);
        }
    } else if (mode == 16) {
        // Binary模式: recnumber是1-based字节位置
        if (recnumber > 0) {
            fseek(f, (long)(recnumber - 1), SEEK_SET);
        }
        fwrite(varPtr, 1, varSize, f);
    } else {
        return 0;  // 不支持的模式
    }
    fflush(f);
    return -1;  // True
}


// ============================================================
// Get # / Put # on a whole dynamic array (codegen: cgen_file_io.cpp)
// ------------------------------------------------------------
// VB6 Get on an array variable transfers the WHOLE array: element count x
// element size bytes, straight into the SafeArray payload. VBWolf
// modFile.bas:24 `Get #f, , data` (Byte() map file) depends on it; the old
// codegen emitted `vb6_Get(f, 0, &(*data), sizeof(int32_t))` -- one element
// into the descriptor pointer slot, i.e. nothing useful.
int32_t vb6_GetArray(int32_t filenumber, int32_t recnumber, vb6_SafeArray1D* arr) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    if (!arr || !arr->data || arr->count <= 0 || arr->elemSize <= 0) return -1;
    FILE* f = vb6_file_table[filenumber];
    int32_t mode = vb6_file_mode[filenumber];
    int32_t total = arr->count * arr->elemSize;
    if (mode == 4) {
        int32_t reclen = vb6_file_reclen[filenumber];
        if (reclen <= 0) reclen = 128;
        fseek(f, (long)(recnumber - 1) * reclen, SEEK_SET);
        if (total > reclen) total = reclen;
    } else if (mode == 16) {
        if (recnumber > 0) fseek(f, (long)(recnumber - 1), SEEK_SET);
    } else {
        return 0;
    }
    size_t n = fread(arr->data, 1, (size_t)total, f);
    if ((int32_t)n < total) memset((char*)arr->data + n, 0, (size_t)(total - (int32_t)n));
    return -1;
}

int32_t vb6_PutArray(int32_t filenumber, int32_t recnumber, vb6_SafeArray1D* arr) {
    if (filenumber < 1 || filenumber >= VB6_MAX_FILES || !vb6_file_table[filenumber]) return 0;
    if (!arr || !arr->data || arr->count <= 0 || arr->elemSize <= 0) return -1;
    FILE* f = vb6_file_table[filenumber];
    int32_t mode = vb6_file_mode[filenumber];
    int32_t total = arr->count * arr->elemSize;
    if (mode == 4) {
        int32_t reclen = vb6_file_reclen[filenumber];
        if (reclen <= 0) reclen = 128;
        fseek(f, (long)(recnumber - 1) * reclen, SEEK_SET);
        if (total > reclen) total = reclen;
    } else if (mode == 16) {
        if (recnumber > 0) fseek(f, (long)(recnumber - 1), SEEK_SET);
    } else {
        return 0;
    }
    fwrite(arr->data, 1, (size_t)total, f);
    fflush(f);
    return -1;
}

// ============================================================
// P18-E: File Locking
// ============================================================

void vb6_Lock(int32_t filenum, int64_t start, int64_t end) {
#ifdef _WIN32
    if (filenum < 1 || filenum >= VB6_MAX_FILES) return;
    FILE* f = vb6_file_table[filenum];
    if (!f) return;

    intptr_t osfhandle = _get_osfhandle(_fileno(f));
    if (osfhandle == -1) return;
    HANDLE h = (HANDLE)osfhandle;

    DWORD64 offset, length;
    if (start <= 0 && end <= 0) {
        offset = 0;
        length = 0x7FFFFFFF;
    } else if (end <= 0) {
        offset = (DWORD64)start;
        length = 0x7FFFFFFF;
    } else {
        offset = (DWORD64)start;
        length = (DWORD64)(end - start + 1);
    }

    OVERLAPPED ov;
    ZeroMemory(&ov, sizeof(ov));
    ov.Offset = (DWORD)offset;
    ov.OffsetHigh = (DWORD)(offset >> 32);
    LockFileEx(h, LOCKFILE_EXCLUSIVE_LOCK, 0, (DWORD)length, (DWORD)(length >> 32), &ov);
#else
    (void)filenum; (void)start; (void)end;
#endif
}

void vb6_Unlock(int32_t filenum, int64_t start, int64_t end) {
#ifdef _WIN32
    if (filenum < 1 || filenum >= VB6_MAX_FILES) return;
    FILE* f = vb6_file_table[filenum];
    if (!f) return;

    intptr_t osfhandle = _get_osfhandle(_fileno(f));
    if (osfhandle == -1) return;
    HANDLE h = (HANDLE)osfhandle;

    DWORD64 offset, length;
    if (start <= 0 && end <= 0) {
        offset = 0;
        length = 0x7FFFFFFF;
    } else if (end <= 0) {
        offset = (DWORD64)start;
        length = 0x7FFFFFFF;
    } else {
        offset = (DWORD64)start;
        length = (DWORD64)(end - start + 1);
    }

    OVERLAPPED ov;
    ZeroMemory(&ov, sizeof(ov));
    ov.Offset = (DWORD)offset;
    ov.OffsetHigh = (DWORD)(offset >> 32);
    UnlockFileEx(h, 0, (DWORD)length, (DWORD)(length >> 32), &ov);
#else
    (void)filenum; (void)start; (void)end;
#endif
}

void vb6_Reset(void) {
    vb6_CloseAll();
}

