// vb6rtl_system.c - VB6 运行时库: 系统对象家族：Dir/CurDir/Shell/Environ/Command/FormatDateTime + App/Clipboard/Screen/Printer/Forms
// 2026-09-17 从 src/rtl/core/vb6rtl/vb6rtl.c 按家族拆出（纯搬移，逐行未改）:
//   原第 1790~1950 行
//   原第 1951~1993 行
//   原第 1994~2065 行
//   原第 2066~2133 行
//   原第 2134~2208 行
//   原第 2209~2236 行

#include "vb6rtl.h"
#include "vb6forms.h"   /* Fix 112: 宿主对象模型 (窗体/控件/集合/字体) */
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
#include <winspool.h>   /* b994: EnumPrintersW / GetDefaultPrinterW */
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")
#pragma comment(lib, "winspool.lib")   /* b994: EnumPrintersW / GetDefaultPrinterW */

// ============================================================

// ============================================================
// P14.2.2: 系统函数 (Dir/CurDir/Shell/Environ/Command)
// ============================================================

// Dir() - 静态状态，支持多次调用遍历
static HANDLE vb6_dir_handle = INVALID_HANDLE_VALUE;
static WIN32_FIND_DATAW vb6_dir_data;
static int32_t vb6_dir_attributes = 0;
static int vb6_dir_exact = 0;   // b859: 首次路径无通配符 (精确路径查询), 保留旧有存在性语义

/* b859 (KafraDesk ShowItems 重复目录项): Dir() 的 attributes 以前整个没看，
   `Dir(path\*.*, vbNormal)` 把子目录也交出去 ⇒ 存储列表里同一目录出现两次
   (`\Testdir` 来自 vbDirectory 那趟, `Testdir` 来自 vbNormal 那趟)。
   VB6 口径与 VBFlexGridDemo/Common/Common.bas 的 (VB-Overwrite) Dir 一致:
   - FILE_ATTRIBUTE_NORMAL 那档直接收;
   - 其余项只按 Hidden/System/Directory 三枚位与请求 attributes 比: 没请求的位出现就跳过
     (vbNormal=0 于是拒目录/隐藏/系统项; vbDirectory=16 放目录也放常规文件)。
   点目录 "."/".." 仍按原行为跳过 (本刀不动这一格)。
   注意: 精确路径 (无 * / ? 通配符, 如 `Dir(folderPath)` 做存在性查询) 保留旧有语义,
   不套属性过滤 —— 既有 test_nonascii_fileio 与其它工程靠它确认目录/文件存在。 */
static int vb6_DirAccept(const WIN32_FIND_DATAW* fd, int32_t attributes) {
    if (wcscmp(fd->cFileName, L".") == 0 || wcscmp(fd->cFileName, L"..") == 0)
        return 0;
    if (vb6_dir_exact)
        return 1;
    if (fd->dwFileAttributes == FILE_ATTRIBUTE_NORMAL)
        return 1;
    const DWORD mask = FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM;
    return (fd->dwFileAttributes & (~(DWORD)attributes) & mask) == 0;
}


// P21-10: FormatDateTime — named date/time formatting
// namedFormat: 0=vbGeneralDate, 1=vbLongDate, 2=vbShortDate, 3=vbLongTime, 4=vbShortTime
BSTR vb6_FormatDateTime(double dateSerial, int32_t namedFormat) {
    // <vbeclipse> 第一百零一刀 (账 #429 ①+④ / §B203): 这五档里 locale 那四问 (短日期 / 长日期 / 长时间 /
    // general date) 以前各抄一份 GetDateFormatW，与 Format 家族那两条出口并存 ⇒ **同一枚零头为 0 的日期，
    // 这一家交 `2026/1/5 `(len 9 带一枚尾随空格)、Format 那一家交 `2026/1/5 0:00:00`(len 16)、
    // CStr 那一家交 `2026/1/5`(len 8) —— 三个答案**。现在四问全部改问 vb6rtl_format.c 的那几条出口，
    // 「general date 什么时候该带时间」也只住在那一条出口里 = 四入后当日时分秒全零就不给 (尺 k559 + k564)。
// 病机制本身: 以前 `buf[len-1] = L' '` 是**无条件**做的，而 GetDateFormatW 的返回长度**含结束符**
    // ⇒ 那一句是把结束符改成了空格；只有时间那段才判 fracPart ⇒ 零头为 0 就留下一枚孤儿空格。
    //
    // 账 #436 §B210 (第一百零九刀) = #429 的 ②③ 两格（第 ① 格尾随空格已随上一刀转绿，见上）。
    // 两格都**不是**「补一个 if」那么便宜，因为病根是「解析失败就换成今天」这条兜底：
    //   ② 越界 namedFormat（9 / 99 / -1）落 `default:` 当 general date 照常交卷；
    //      运行期直接报 **err 5**（无效的过程调用或参数），尺 .build/k429_oracle.vbs 逐格量死。
    //   ③ 异型/越界实参静默换成**今天**：`dateSerial == 0.0` 与 `VariantTimeToSystemTime` 失败
    //      两条都 GetLocalTime()。
    // ⚠ ③ 里藏着一枚**更根本**的错，本刀量出来才看见（账上没列这一格）：
    //      **序列号 0 是一个合法日期（1899-12-30），不是哨兵。** 运行期 `FormatDateTime(0,2)`
    //      交 `1899/12/30`，而本仓那条 `== 0.0` 分支把它答成**今天**。
    //      可用窗口极大：-1→1899/12/29、-365→1898/12/30、-60000→1735/9/21 都合法，
    //      直到接近 -100000 才报 err 5（尺 .build/k429b.vbs / k429c.vbs）。
    //      ⇒ 「0 ⇒ 今天」这条兜底整个删掉；序列号能不能过，只问 VariantTimeToSystemTime 一句。
    SYSTEMTIME st;
    if (!VariantTimeToSystemTime(dateSerial, &st)) {
        // 窗外的序列号：运行期报 err 5，不再静默答今天（§B210 ③）
        vb6_ErrRaiseNumber(5);
        return SysAllocString(L"");
    }
    // ⚠ 但 `VariantTimeToSystemTime` **成功不等于运行期会交卷**：它能翻出 1601 年以前的年份，
    //   而 GetDateFormatW 的下限就是 **1601** ⇒ 那一段本仓以前交**空串 + err=0**。
    //   运行期的窗实测（cscript 同机代理，尺 .build/k429e|429f|429g|429h.vbs，逐格二分）：
    //     -60000→1735/9/21  -100000→1626/3/16  -109000→1601/7/25  -109200→1601/1/6
    //     -109300→ERR5  -109400→ERR5  -110000→ERR5  -120000→ERR5
    //   ⇒ 边界 = **年份 1601**（1601-01-01 的序列号约 -109205），与 GetDateFormatW 的文档下限同位。
    //   这一格本刀补齐：**窗内照常交卷，窗外报 err 5**，不再交空串装没事。
    if (st.wYear < 1601) {
        vb6_ErrRaiseNumber(5);
        return SysAllocString(L"");
    }
    wchar_t buf[256];
    buf[0] = 0;
    switch (namedFormat) {
    case 1: // vbLongDate
        vb6_fmtLocaleLongDate(&st, buf, 256);
        break;
    case 2: // vbShortDate
        vb6_fmtLocaleShortDate(&st, buf, 256);
        break;
    case 3: // vbLongTime
        vb6_fmtLocaleLongTime(&st, buf, 256);
        break;
    case 4: // vbShortTime —— locale 的短时间（TIME_NOSECONDS）；Format 那一家是另一档口径，见 §B203
        GetTimeFormatW(LOCALE_USER_DEFAULT, TIME_NOSECONDS, &st, NULL, buf, 256);
        break;
    case 0: // vbGeneralDate
        vb6_fmtLocaleGeneralDate(&st, dateSerial, buf, 256);
        break;
    default:
        // 越界档位：运行期报 err 5（§B210 ②）。这一格**不许**回落到 general date ——
        // 语料 44 处全用 vb* 常量，所以承面 0，但「越界静默照常交卷」正是本账的病。
        // ⚠ general date 那一档**只**住在 `case 0:` 里：早先把它放在 switch 之后按
        //   `namedFormat == 0` 再调一次，`default:` 臂的邻域就含着那个调用 ——
        //   读代码的人与哨兵都会以为 default 仍会交卷。放进 case 0 这一格是唯一答案。
        vb6_ErrRaiseNumber(5);
        return SysAllocString(L"");
    }
    return SysAllocString(buf);
}
BSTR vb6_Dir(BSTR pathname, int32_t attributes) {
    if (pathname && vb6_BSTR_Len(pathname) > 0) {
        // 新搜索: 关闭之前的句柄
        if (vb6_dir_handle != INVALID_HANDLE_VALUE) {
            FindClose(vb6_dir_handle);
            vb6_dir_handle = INVALID_HANDLE_VALUE;
        }
        vb6_dir_exact = 1;
        int dirPathLen = vb6_BSTR_Len(pathname);
        /* 账 #305 第68刀 (b873, CompositionNodes menuFile_Click): VB6 的
           `Dir("C:/dir/")` / `Dir("C:\dir\")` 以分隔符结尾时按该目录下所有条目
           枚举（等价于补 "*"），且 '/' 与 '\' 同义。此前把原样路径直接交给
           FindFirstFileW：尾部斜杠没有文件名通配 → INVALID_HANDLE_VALUE →
           菜单文件列表恒空。这里统一归一化为 '\'，尾部补 '*'，并按通配处理
           走属性过滤（默认 vbNormal 不返回子目录）。 */
        wchar_t* vb6_dir_pat = (wchar_t*)malloc((size_t)(dirPathLen + 3) * sizeof(wchar_t));
        if (!vb6_dir_pat) return vb6_BSTR_Empty();
        for (int di = 0; di < dirPathLen; ++di) {
            wchar_t dc = pathname[di];
            vb6_dir_pat[di] = (dc == L'/') ? L'\\' : dc;
        }
        if (dirPathLen > 0 && vb6_dir_pat[dirPathLen - 1] == L'\\') {
            vb6_dir_pat[dirPathLen++] = L'*';
        }
        vb6_dir_pat[dirPathLen] = L'\0';
        for (int di = 0; di < dirPathLen; ++di) {
            wchar_t dc = vb6_dir_pat[di];
            if (dc == L'*' || dc == L'?') { vb6_dir_exact = 0; break; }
        }
        vb6_dir_handle = FindFirstFileW(vb6_dir_pat, &vb6_dir_data);
        free(vb6_dir_pat);
        if (vb6_dir_handle == INVALID_HANDLE_VALUE) {
            return vb6_BSTR_Empty();  // 未找到
        }
        vb6_dir_attributes = attributes;
        while (!vb6_DirAccept(&vb6_dir_data, vb6_dir_attributes)) {
            if (!FindNextFileW(vb6_dir_handle, &vb6_dir_data)) {
                FindClose(vb6_dir_handle);
                vb6_dir_handle = INVALID_HANDLE_VALUE;
                return vb6_BSTR_Empty();
            }
        }
        return vb6_BSTR_FromStr(vb6_dir_data.cFileName);
    } else {
        // 继续搜索
        if (vb6_dir_handle == INVALID_HANDLE_VALUE) {
            return vb6_BSTR_Empty();
        }
        while (FindNextFileW(vb6_dir_handle, &vb6_dir_data)) {
            if (!vb6_DirAccept(&vb6_dir_data, vb6_dir_attributes)) {
                continue;
            }
            return vb6_BSTR_FromStr(vb6_dir_data.cFileName);
        }
        FindClose(vb6_dir_handle);
        vb6_dir_handle = INVALID_HANDLE_VALUE;
        return vb6_BSTR_Empty();
    }
}

BSTR vb6_CurDir(BSTR drive) {
    wchar_t buf[MAX_PATH];
    if (drive && vb6_BSTR_Len(drive) > 0) {
        wchar_t driveLetter[4];
        driveLetter[0] = drive[0];
        driveLetter[1] = L':';
        driveLetter[2] = L'\0';
        if (GetDriveTypeW(driveLetter) == DRIVE_NO_ROOT_DIR) {
            return vb6_BSTR_Empty();
        }
        // 切换到指定驱动器获取当前目录
        wchar_t oldDir[MAX_PATH];
        GetCurrentDirectoryW(MAX_PATH, oldDir);
        SetCurrentDirectoryW(driveLetter);
        GetCurrentDirectoryW(MAX_PATH, buf);
        SetCurrentDirectoryW(oldDir);
    } else {
        GetCurrentDirectoryW(MAX_PATH, buf);
    }
    return vb6_BSTR_FromStr(buf);
}

int32_t vb6_Shell(BSTR pathname, int32_t windowstyle) {
    if (!pathname) return 0;
    // 使用WinExec简化实现 (返回值>31表示成功)
    // VB6 Shell返回进程ID，WinExec返回实例句柄
    UINT ret = WinExec(NULL, 0);  // avoid unused warning
    (void)ret;
    STARTUPINFOW si = {0};
    PROCESS_INFORMATION pi = {0};
    si.cb = sizeof(si);
    si.dwFlags = STARTF_USESHOWWINDOW;
    si.wShowWindow = (WORD)((windowstyle > 0) ? windowstyle : SW_SHOWNORMAL);
    if (CreateProcessW(NULL, pathname, NULL, NULL, FALSE, 0, NULL, NULL, &si, &pi)) {
        DWORD pid = pi.dwProcessId;
        CloseHandle(pi.hProcess);
        CloseHandle(pi.hThread);
        return (int32_t)pid;
    }
    return 0;
}

BSTR vb6_Environ(BSTR envstring) {
    if (!envstring) return vb6_BSTR_Empty();
    wchar_t buf[32768];  // Windows最大环境变量长度
    DWORD len = GetEnvironmentVariableW(envstring, buf, 32768);
    if (len == 0) return vb6_BSTR_Empty();
    return vb6_BSTR_FromStr(buf);
}

BSTR vb6_Command(void) {
    LPWSTR cmdLine = GetCommandLineW();
    if (!cmdLine) return vb6_BSTR_Empty();
    // 跳过可执行文件名 (可能在引号内)
    while (*cmdLine == L' ') cmdLine++;
    if (*cmdLine == L'"') {
        cmdLine++;
        while (*cmdLine && *cmdLine != L'"') cmdLine++;
        if (*cmdLine == L'"') cmdLine++;
    } else {
        while (*cmdLine && *cmdLine != L' ') cmdLine++;
    }
    while (*cmdLine == L' ') cmdLine++;
    if (*cmdLine == L'\0') return vb6_BSTR_Empty();
    return vb6_BSTR_FromStr(cmdLine);
}
// ============================================================
// P14.3.4: App全局对象属性
// ============================================================

/* 账 #305 第330刀 (账 #605): 「这枚产物自己住在哪」—— App.Path 与 App.EXEName 的唯一主人。
   改前两处都问 GetModuleFileNameW(NULL, …)，那是**宿主进程**那枚 EXE。VB6 实测 (宿主 = 32 位
   cscript，见 ai/probes/app_title_dll/client_out.txt)：一枚编译好的 ActiveX DLL 里 P3 答
   [AppTitleProbe]（DLL 自己的模块名，不是 cscript）、P4 答 DLL 所在目录 ⇒ App 那一族问的是
   "执行这段代码的那枚模块"，不是进程。真语料 48 份 Type=OleDll 里 App.Path 读 79 行、
   App.EXEName 23 行 ⇒ 不是纸面缺口 (OCX 挂在宿主里按相对路径找文件，找的会是宿主的目录)。
   取法 = GetModuleHandleExW(FROM_ADDRESS, &本机地址)：静态链进 Exe 时它答 Exe ⇒ 与改前逐字节
   同值 (Exe 那一族零回归)，静态链进 DLL/OCX 时才换答案。句柄问一次就缓存；事后 FreeLibrary
   会减掉**自己**这枚模块的引用 (正在执行中的模块被卸 = 崩)，所以宁可留那一枚自引用。
   ⚠ App.hInstance / App.PrevInstance 仍问进程 (账 #605 在册) —— 那两档没有 VB6 读数，不猜。 */
static const wchar_t* vb6_SelfModulePath(void) {
    static wchar_t s_path[1024];
    static int s_filled = 0;
    if (!s_filled) {
        HMODULE hMod = NULL;
        if (GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS,
                               (LPCWSTR)&vb6_SelfModulePath, &hMod)
            && GetModuleFileNameW(hMod, s_path, 1024) != 0) {
            s_path[1023] = L'\0';
            s_filled = 1;
        }
    }
    return s_filled ? s_path : NULL;
}

/* App.Path: 返回本产物所在目录 (去掉文件名部分) —— 值取自 vb6_SelfModulePath */
BSTR vb6_App_Path(void) {
    wchar_t buf[1024];
    const wchar_t* self = vb6_SelfModulePath();
    if (!self) return vb6_BSTR_FromStr(L".");
    size_t len = wcslen(self);
    if (len >= 1024) len = 1023;
    for (size_t i = 0; i < len; i++) buf[i] = self[i];
    buf[len] = L'\0';
    for (size_t i = len; i > 0; i--) {
        if (buf[i-1] == L'\\' || buf[i-1] == L'/') {
            buf[i-1] = L'\0';
            return vb6_BSTR_FromStr(buf);
        }
    }
    return vb6_BSTR_FromStr(L".");
}

/* App.EXEName: 返回本产物文件名(不含路径和扩展名) —— 值取自 vb6_SelfModulePath */
BSTR vb6_App_EXEName(void) {
    wchar_t buf[1024];
    const wchar_t* self = vb6_SelfModulePath();
    if (!self) return vb6_BSTR_Empty();
    size_t len = wcslen(self);
    if (len >= 1024) len = 1023;
    for (size_t i = 0; i < len; i++) buf[i] = self[i];
    buf[len] = L'\0';
    wchar_t* fname = buf;
    for (size_t i = 0; i < len; i++) {
        if (buf[i] == L'\\' || buf[i] == L'/') fname = &buf[i+1];
    }
    wchar_t* dot = wcsrchr(fname, L'.');
    if (dot) *dot = L'\0';
    return vb6_BSTR_FromStr(fname);
}

/* 账 #305 第320刀 (账 #592): App.Title 的运行期真值只住这一格。
   来源与去向: 生成的入口点在 vb6_Init 之后调 vb6_SetAppTitle(L"<.vbp Title>") 播种;
   `App.Title = v` (VB6 允许运行期改, 语料 16 行) 也只落这一枚 setter; `App.Title` 读取走
   vb6_App_Title (交一份新副本, 与 vb6_App_EXEName 同一所有权约定); MsgBox 的默认题头
   借用 vb6_AppTitleBorrow (只借不释放)。
   所有权: setter 借入 const wchar_t*, 内部自己 SysAllocString 一份 —— 调用方不必交出/释放。
   g_vb6AppTitleSet 区分「从没播种过」与「显式设成空串」: 前者读回 EXEName (C3 旧口径,
   单文件编译没有 .vbp), 后者读回空串 (VB6: `App.Title = ""` 之后就是空题头)。 */
static BSTR g_vb6AppTitle = NULL;
static int  g_vb6AppTitleSet = 0;

void vb6_SetAppTitle(const wchar_t* title) {
    if (g_vb6AppTitle) { SysFreeString(g_vb6AppTitle); g_vb6AppTitle = NULL; }
    g_vb6AppTitleSet = 1;
    if (title && *title) g_vb6AppTitle = vb6_BSTR_FromStr(title);
}

BSTR vb6_App_Title(void) {
    if (!g_vb6AppTitleSet) return vb6_App_EXEName();
    return vb6_BSTR_FromStr(g_vb6AppTitle ? g_vb6AppTitle : L"");
}

const wchar_t* vb6_AppTitleBorrow(void) {
    return g_vb6AppTitle;
}

/* App.hInstance: 返回模块实例句柄
 * Fix 179: 返回类型必须是**指针宽度**。此前返回 int32_t, 把 64 位镜像基址
 * (如 0x7FF7A6580000) 截成 0xA6580000, 写进 WNDCLASSEX.hInstance / CreateWindowEx
 * 的 HINSTANCE 形参时又被符号扩展成 0xFFFFFFFFA6580000 —— user32 在校验
 * hInstance (RtlImageNtHeader) 时裸读该地址 → 启动期 0xC0000005。
 * VB6 里 App.hInstance 声明为 Long 只是因为 VB6 只有 32 位。 */
intptr_t vb6_App_hInstance(void) {
    return (intptr_t)(uintptr_t)GetModuleHandleW(NULL);
}

/* Fix 158k: App.PrevInstance - 是否已有另一实例运行.
 * 经典单实例检测: 以 EXEName 命名互斥体, CreateMutexW 首次成功,
 * 已有实例则 GetLastError() == ERROR_ALREADY_EXISTS → 返回 True.
 * (VB6 的默认单实例机制兼容语义; 互斥体句柄随进程退出自动释放.)
 */
int32_t vb6_App_PrevInstance(void) {
    /* 第388格: 同一进程里第二次 CreateMutexW 同名也会报 ERROR_ALREADY_EXISTS（句柄没关，
     * 它认的是「这个互斥体已存在」而不是「另一个进程在跑」）⇒ 必须在**第一次**算完就缓存。
     * 探针 .temp\q388 修前：A=False（第一次问）但 B/C/D/E/F 全答 True —— 真机七行全 False/0。 */
    static int32_t s_prev = -1;
    if (s_prev >= 0) return s_prev;
    wchar_t buf[1024];
    DWORD len = GetModuleFileNameW(NULL, buf, 1024);
    if (len == 0) { s_prev = 0; return s_prev; }
    wchar_t* fname = buf;
    for (DWORD i = 0; i < len; i++) {
        if (buf[i] == L'\\' || buf[i] == L'/') fname = &buf[i+1];
    }
    wchar_t mutexName[1100];
    wsprintfW(mutexName, L"VB6_C3_SingleInstance_%s", fname);
    /* 第388格: CreateMutexW **不清** last-error —— 首实例时 GetLastErrorW 还是上一个 API
     * 留下的值（VB6 运行时里恰好常是 ERROR_ALREADY_EXISTS 的前一次调用）⇒ 首次运行误报
     * True（探针 .temp\q388：真机 A=False / C3 A=0 但 C=True）。必须先清成 0。 */
    SetLastError(0);
    HANDLE hMutex = CreateMutexW(NULL, TRUE, mutexName);
    if (!hMutex) { s_prev = 0; return s_prev; }
    DWORD err = GetLastError();
    s_prev = (err == ERROR_ALREADY_EXISTS) ? -1 : 0;  /* VB6 True = -1 */
    return s_prev;
}

// ============================================================
// 第387格 (VBMAN ActiveX DLL): App 作为**真对象**
//
// 撞见：`Set HostApp = App` —— 裸 App 以前发 `(void*)0`，变量拿到 Nothing；
// 紧接着 `HostApp.Major` 当场 91（VBMAN 的 Common.Version 就是这一形）。
// VB6 实测 (VB6Mini, .temp\q387a 与 q387b)：
//   V=1.2.3 / TN=App / ISN=False / OV=1.2.3 / EN=Q387 / T=Q387Title
//   LP=[] / HF=[] / CN=ACME / PN=ProdX / FD=DescX / LC=(c) 2026 / LT=TMX / CM=CmX
// 即版本与信息串来自 .vbp（MajorVer/MinorVer/RevisionVer + Version*），
// LogPath 与 HelpFile 空串，TypeName 答 "App"。
// 入口点播种（与 App.Title 同一条闸），本文件是唯一主人。
// ============================================================
static int32_t g_appMajor = 1, g_appMinor = 0, g_appRevision = 0;
static BSTR g_appCompany = NULL, g_appProduct = NULL, g_appFileDesc = NULL;
static BSTR g_appCopyright = NULL, g_appTrademarks = NULL, g_appComments = NULL;
static BSTR g_appHelpFile = NULL;

// ---- App 其余运行时属性 (VB6Mini 实测默认值与可写性) ----
// 默认值 (独立 EXE, 2026-12 探针):
//   StartMode=0, TaskVisible=True, NonModalAllowed=True, UnattendedApp=False,
//   RetainedProject=False, OleServerBusyTimeout=10000, OleRequestPendingTimeout=5000,
//   OleServerBusyRaiseError=False, MsgTitle 默认跟随当前 App.Title (空串=未覆盖),
//   MsgText 默认 "", LogMode=1 (vbLogOff), LogPath="", HelpFile 来自 .vbp HelpFile=。
static int32_t g_appTaskVisible = -1;
static int32_t g_appOleServerBusyTimeout = 10000;
static int32_t g_appOleRequestPendingTimeout = 5000;
static int32_t g_appOleServerBusyRaiseError = 0;
static BSTR g_appOleServerBusyMsgTitle = NULL;     // NULL/空 = 跟随 App.Title
static BSTR g_appOleServerBusyMsgText = NULL;
static BSTR g_appOleRequestPendingMsgTitle = NULL; // NULL/空 = 跟随 App.Title
static BSTR g_appOleRequestPendingMsgText = NULL;
static int32_t g_appLogMode = 1;                   // 1 = vbLogOff (已编译 EXE 默认)
static BSTR g_appLogPath = NULL;                   // 仅 vbLogToFile 生效时非空
static int32_t g_appLogExplicit = 0;               // 是否调用过 StartLogging

void vb6_SetAppVersion(int32_t major, int32_t minor, int32_t revision) {
    g_appMajor = major; g_appMinor = minor; g_appRevision = revision;
}

static void app_setBstr(BSTR* slot, const wchar_t* v) {
    if (*slot) { SysFreeString(*slot); *slot = NULL; }
    if (v && *v) *slot = vb6_BSTR_FromStr(v);
}

void vb6_SetAppInfo(const wchar_t* company, const wchar_t* product,
                    const wchar_t* fileDescription, const wchar_t* legalCopyright,
                    const wchar_t* legalTrademarks, const wchar_t* comments) {
    app_setBstr(&g_appCompany, company);
    app_setBstr(&g_appProduct, product);
    app_setBstr(&g_appFileDesc, fileDescription);
    app_setBstr(&g_appCopyright, legalCopyright);
    app_setBstr(&g_appTrademarks, legalTrademarks);
    app_setBstr(&g_appComments, comments);
}

void vb6_SetAppHelpFile(const wchar_t* helpFile) {
    app_setBstr(&g_appHelpFile, helpFile);
}

int32_t vb6_App_Major(void)    { return g_appMajor; }
int32_t vb6_App_Minor(void)    { return g_appMinor; }
int32_t vb6_App_Revision(void) { return g_appRevision; }

/* ---- App.HelpFile (可读写; .vbp 的 HelpFile= 由入口点播种) ---- */
BSTR vb6_App_HelpFile(void) {
    return vb6_BSTR_FromStr(g_appHelpFile ? g_appHelpFile : L"");
}
void vb6_AppSetHelpFile(BSTR v) {
    BSTR copy = (v && v[0]) ? vb6_BSTR_FromStr(v) : NULL;
    if (g_appHelpFile) SysFreeString(g_appHelpFile);
    g_appHelpFile = copy;
}

/* ---- 只读常量族 ---- */
int32_t vb6_App_StartMode(void)         { return 0; }    /* vbSModeStandalone */
int32_t vb6_App_NonModalAllowed(void)   { return -1; }   /* True */
int32_t vb6_App_UnattendedApp(void)     { return 0; }    /* False */
int32_t vb6_App_RetainedProject(void)   { return 0; }    /* False */

/* ---- TaskVisible ---- */
int32_t vb6_App_TaskVisible(void) { return g_appTaskVisible ? -1 : 0; }
void vb6_AppSetTaskVisible(int32_t v) {
    g_appTaskVisible = v ? -1 : 0;
}

/* ---- OLE 忙/挂起提示设置 ---- */
int32_t vb6_App_OleServerBusyTimeout(void) { return g_appOleServerBusyTimeout; }
void vb6_AppSetOleServerBusyTimeout(int32_t v) {
    if (v < 0) { vb6_ErrRaiseNumber(380); return; }
    g_appOleServerBusyTimeout = v;
}
int32_t vb6_App_OleServerBusyRaiseError(void) { return g_appOleServerBusyRaiseError ? -1 : 0; }
void vb6_AppSetOleServerBusyRaiseError(int32_t v) {
    g_appOleServerBusyRaiseError = v ? -1 : 0;
}
BSTR vb6_App_OleServerBusyMsgTitle(void) {
    if (g_appOleServerBusyMsgTitle && g_appOleServerBusyMsgTitle[0])
        return vb6_BSTR_FromStr(g_appOleServerBusyMsgTitle);
    return vb6_App_Title();  /* 未显式设置时跟随当前 App.Title */
}
void vb6_AppSetOleServerBusyMsgTitle(BSTR v) {
    BSTR copy = (v && v[0]) ? vb6_BSTR_FromStr(v) : NULL;
    if (g_appOleServerBusyMsgTitle) SysFreeString(g_appOleServerBusyMsgTitle);
    g_appOleServerBusyMsgTitle = copy;
}
BSTR vb6_App_OleServerBusyMsgText(void) {
    return vb6_BSTR_FromStr(g_appOleServerBusyMsgText ? g_appOleServerBusyMsgText : L"");
}
void vb6_AppSetOleServerBusyMsgText(BSTR v) {
    BSTR copy = (v && v[0]) ? vb6_BSTR_FromStr(v) : NULL;
    if (g_appOleServerBusyMsgText) SysFreeString(g_appOleServerBusyMsgText);
    g_appOleServerBusyMsgText = copy;
}
int32_t vb6_App_OleRequestPendingTimeout(void) { return g_appOleRequestPendingTimeout; }
void vb6_AppSetOleRequestPendingTimeout(int32_t v) {
    if (v < 0) { vb6_ErrRaiseNumber(380); return; }
    g_appOleRequestPendingTimeout = v;
}
BSTR vb6_App_OleRequestPendingMsgTitle(void) {
    if (g_appOleRequestPendingMsgTitle && g_appOleRequestPendingMsgTitle[0])
        return vb6_BSTR_FromStr(g_appOleRequestPendingMsgTitle);
    return vb6_App_Title();
}
void vb6_AppSetOleRequestPendingMsgTitle(BSTR v) {
    BSTR copy = (v && v[0]) ? vb6_BSTR_FromStr(v) : NULL;
    if (g_appOleRequestPendingMsgTitle) SysFreeString(g_appOleRequestPendingMsgTitle);
    g_appOleRequestPendingMsgTitle = copy;
}
BSTR vb6_App_OleRequestPendingMsgText(void) {
    return vb6_BSTR_FromStr(g_appOleRequestPendingMsgText ? g_appOleRequestPendingMsgText : L"");
}
void vb6_AppSetOleRequestPendingMsgText(BSTR v) {
    BSTR copy = (v && v[0]) ? vb6_BSTR_FromStr(v) : NULL;
    if (g_appOleRequestPendingMsgText) SysFreeString(g_appOleRequestPendingMsgText);
    g_appOleRequestPendingMsgText = copy;
}

/* ---- 日志族: LogMode / LogPath / StartLogging / LogEvent ----
 * VB6Mini 实测 (独立 EXE):
 *   默认 LogMode=1 (vbLogOff), LogPath=""。
 *   常量: vbLogAuto=0, vbLogOff=1, vbLogToFile=2, vbLogToNT=3。
 *   StartLogging target, mode:
 *     mode 0 (Auto) -> 落 LogMode=3 (ToNT), LogPath=""
 *     mode 1 (Off)  -> LogMode=1, LogPath=""
 *     mode 2 (File) -> 建/追加打开 target (空串 -> "vbevents.log"), LogMode=2, LogPath=target
 *     mode 3 (NT)   -> LogMode=3, LogPath=""
 *     其它 mode     -> err 380, 状态不变
 *     File 路径打不开 -> err 76 (Path not found), LogMode=2, LogPath=""
 *   LogEvent msg[, eventtype]: eventtype 1=Error / 2=Warning / 4=Information(缺省),
 *     其它值 -> err 380. LogMode=2 时按固定格式追加文本行。 */
int32_t vb6_App_LogMode(void) { return g_appLogMode; }
BSTR vb6_App_LogPath(void) {
    return vb6_BSTR_FromStr(g_appLogPath ? g_appLogPath : L"");
}

void vb6_App_StartLogging(BSTR path, int32_t mode) {
    if (mode < 0 || mode > 3) { vb6_ErrRaiseNumber(380); return; }
    g_appLogExplicit = 1;
    if (mode == 0) mode = 3;  /* Auto 在独立 EXE 下实测落到 ToNT (3) */
    if (mode == 2) {
        const wchar_t* target = (path && path[0]) ? path : L"vbevents.log";
        HANDLE h = CreateFileW(target, GENERIC_WRITE,
                               FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                               OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
        if (h == INVALID_HANDLE_VALUE) {
            DWORD e = GetLastError();
            g_appLogMode = 2;
            app_setBstr(&g_appLogPath, L"");
            if (e == ERROR_PATH_NOT_FOUND || e == ERROR_FILE_NOT_FOUND) vb6_ErrRaiseNumber(76);
            else if (e == ERROR_ACCESS_DENIED) vb6_ErrRaiseNumber(75);
            else vb6_ErrRaiseNumber(76);
            return;
        }
        CloseHandle(h);
        g_appLogMode = 2;
        app_setBstr(&g_appLogPath, target);
        return;
    }
    g_appLogMode = mode;
    app_setBstr(&g_appLogPath, L"");
}

void vb6_App_LogEvent(BSTR buffer, int32_t eventType) {
    if (eventType != 1 && eventType != 2 && eventType != 4) {
        vb6_ErrRaiseNumber(380);
        return;
    }
    if (g_appLogMode == 1 && !g_appLogExplicit) {
        /* 从未调用 StartLogging 时首次 LogEvent: VB6Mini 实测 LogMode 1 -> 3 */
        g_appLogMode = 3;
    }
    if (g_appLogMode != 2) return;  /* vbLogOff / vbLogToNT (无事件源, 不落盘) */
    const wchar_t* target = (g_appLogPath && g_appLogPath[0]) ? g_appLogPath : L"vbevents.log";
    const wchar_t* label = (eventType == 1) ? L"Error"
                         : (eventType == 2) ? L"Warning" : L"Information";
    const wchar_t* msg = buffer ? buffer : L"";
    wchar_t head[1200];
    _snwprintf(head, 1199, L"%-12lsApplication %ls: Thread ID: %lu ,Logged: ",
               label, target, (unsigned long)GetCurrentThreadId());
    head[1199] = L'\0';
    size_t total = wcslen(head) + wcslen(msg) + 2 + 1;   /* +2 换行 +1 结尾 NUL */
    wchar_t* line = (wchar_t*)malloc(total * sizeof(wchar_t));
    if (!line) return;
    wcscpy(line, head);
    wcscat(line, msg);
    wcscat(line, L"\r\n");
    int ansiLen = WideCharToMultiByte(CP_ACP, 0, line, -1, NULL, 0, NULL, NULL);
    if (ansiLen > 1) {
        char* abuf = (char*)malloc((size_t)ansiLen);
        if (abuf) {
            WideCharToMultiByte(CP_ACP, 0, line, -1, abuf, ansiLen, NULL, NULL);
            HANDLE h = CreateFileW(target, FILE_APPEND_DATA,
                                   FILE_SHARE_READ | FILE_SHARE_WRITE, NULL,
                                   OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, NULL);
            if (h != INVALID_HANDLE_VALUE) {
                DWORD written = 0;
                WriteFile(h, abuf, (DWORD)(ansiLen - 1), &written, NULL);
                CloseHandle(h);
            }
            free(abuf);
        }
    }
    free(line);
}

// 第387格: 六枚信息串的返回侧所有权 —— 每枚都新造一份（vb6_BSTR_FromStr），归调用方所有。
// 这里刻意**不**包一层 `app_copyBstr` 小助手：keeps 哨兵的所有权推导只认函数体里的
// mint 调用（`vb6_BSTR_FromStr`/`Concat` 那一族），隔一层就推导不出 owned ⇒ 发码侧不会回收
// （每读一次漏一枚 BSTR），而 name 直接写在 return 里就没有这层盲区。
BSTR vb6_App_CompanyName(void)      { return vb6_BSTR_FromStr(g_appCompany ? g_appCompany : L""); }
BSTR vb6_App_ProductName(void)      { return vb6_BSTR_FromStr(g_appProduct ? g_appProduct : L""); }
BSTR vb6_App_FileDescription(void)  { return vb6_BSTR_FromStr(g_appFileDesc ? g_appFileDesc : L""); }
BSTR vb6_App_LegalCopyright(void)   { return vb6_BSTR_FromStr(g_appCopyright ? g_appCopyright : L""); }
BSTR vb6_App_LegalTrademarks(void)  { return vb6_BSTR_FromStr(g_appTrademarks ? g_appTrademarks : L""); }
BSTR vb6_App_Comments(void)         { return vb6_BSTR_FromStr(g_appComments ? g_appComments : L""); }

// ---- 单例 IDispatch ----
// 只答属性读（GetIDsOfNames + Invoke/DISPATCH_PROPERTYGET）。引用计数只记不释放：
// 这是进程级静态对象，`Set o = App` / `Set o = Nothing` 走的是宿主槽的
// AddRef/Release，若在这里真释放就会把静态存储干掉；计到 0 也只是回到基线。
typedef struct vb6_AppDispatch {
    const IDispatchVtbl* lpVtbl;
    LONG ref;
} vb6_AppDispatch;

static vb6_AppDispatch g_appDispatch = { NULL, 1 };

#define APP_D_Major           1
#define APP_D_Minor           2
#define APP_D_Revision        3
#define APP_D_Path            4
#define APP_D_EXEName         5
#define APP_D_Title           6
#define APP_D_HelpFile        7
#define APP_D_hInstance       8
#define APP_D_PrevInstance    9
#define APP_D_LogPath        10
#define APP_D_CompanyName    11
#define APP_D_ProductName    12
#define APP_D_FileDescription 13
#define APP_D_LegalCopyright 14
#define APP_D_LegalTrademarks 15
#define APP_D_Comments       16
#define APP_D_StartMode      17
#define APP_D_TaskVisible    18
#define APP_D_OleServerBusyTimeout    19
#define APP_D_OleServerBusyMsgTitle   20
#define APP_D_OleServerBusyMsgText    21
#define APP_D_OleServerBusyRaiseError 22
#define APP_D_OleRequestPendingTimeout   23
#define APP_D_OleRequestPendingMsgTitle  24
#define APP_D_OleRequestPendingMsgText   25
#define APP_D_NonModalAllowed 26
#define APP_D_LogMode         27
#define APP_D_UnattendedApp   28
#define APP_D_ThreadID        29
#define APP_D_RetainedProject 30
#define APP_D_StartLogging    31
#define APP_D_LogEvent        32

static const wchar_t* const kAppNames[] = {
    L"", L"Major", L"Minor", L"Revision", L"Path", L"EXEName", L"Title",
    L"HelpFile", L"hInstance", L"PrevInstance", L"LogPath", L"CompanyName",
    L"ProductName", L"FileDescription", L"LegalCopyright", L"LegalTrademarks", L"Comments",
    L"StartMode", L"TaskVisible",
    L"OleServerBusyTimeout", L"OleServerBusyMsgTitle", L"OleServerBusyMsgText",
    L"OleServerBusyRaiseError",
    L"OleRequestPendingTimeout", L"OleRequestPendingMsgTitle", L"OleRequestPendingMsgText",
    L"NonModalAllowed", L"LogMode", L"UnattendedApp", L"ThreadID", L"RetainedProject",
    L"StartLogging", L"LogEvent"
};

static HRESULT STDMETHODCALLTYPE app_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}

static ULONG STDMETHODCALLTYPE app_AddRef(IDispatch* self) {
    vb6_AppDispatch* o = (vb6_AppDispatch*)self;
    return (ULONG)InterlockedIncrement(&o->ref);
}

static ULONG STDMETHODCALLTYPE app_Release(IDispatch* self) {
    vb6_AppDispatch* o = (vb6_AppDispatch*)self;
    LONG n = InterlockedDecrement(&o->ref);
    if (n < 1) { o->ref = 1; n = 1; }   /* 静态单例：永不撤销 */
    return (ULONG)(n - 1);
}

static HRESULT STDMETHODCALLTYPE app_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}

static HRESULT STDMETHODCALLTYPE app_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                  LCID lcid, ITypeInfo** ppTInfo) {
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}

static HRESULT STDMETHODCALLTYPE app_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                   LPOLESTR* rgszNames, UINT cNames,
                                                   LCID lcid, DISPID* rgDispId) {
    if (!rgDispId || !rgszNames) return E_INVALIDARG;
    for (UINT i = 0; i < cNames; i++) {
        rgDispId[i] = DISPID_UNKNOWN;
        for (int d = 1; d < (int)(sizeof(kAppNames) / sizeof(kAppNames[0])); d++) {
            if (_wcsicmp(rgszNames[i], kAppNames[d]) == 0) { rgDispId[i] = d; break; }
        }
    }
    return (rgDispId[0] == DISPID_UNKNOWN) ? DISP_E_UNKNOWNNAME : S_OK;
}

static int32_t app_variantToLong(const VARIANT* v) {
    if (!v) return 0;
    return vb6_VariantToLong(*(const vb6_VARIANT*)v);
}

static BSTR app_variantToBstr(const VARIANT* v) {
    if (!v) return NULL;
    if (v->vt == VT_BSTR) return v->bstrVal;
    if (v->vt == VT_EMPTY || v->vt == VT_NULL) return NULL;
    return NULL;
}

static HRESULT STDMETHODCALLTYPE app_Invoke(IDispatch* self, DISPID dispIdMember,
                                            REFIID riid, LCID lcid, WORD wFlags,
                                            DISPPARAMS* pDispParams, VARIANT* pVarResult,
                                            EXCEPINFO* pExcepInfo, UINT* puArgErr) {
    const int isGet = (wFlags & DISPATCH_PROPERTYGET) != 0;
    const int isPut = (wFlags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
    const int isMethod = (wFlags & DISPATCH_METHOD) != 0;
    if (!isGet && !isPut && !isMethod) return DISP_E_MEMBERNOTFOUND;
    VARIANT* args = (pDispParams && pDispParams->cArgs > 0) ? pDispParams->rgvarg : NULL;
    UINT argc = pDispParams ? pDispParams->cArgs : 0;
    if (pVarResult) VariantInit(pVarResult);

    if (isPut) {
        if (argc < 1 || !args) return DISP_E_BADPARAMCOUNT;
        switch (dispIdMember) {
            case APP_D_Title:
                vb6_SetAppTitle(args[0].vt == VT_BSTR && args[0].bstrVal ? args[0].bstrVal : L"");
                return S_OK;
            case APP_D_TaskVisible:
                vb6_AppSetTaskVisible(app_variantToLong(&args[0]));
                return S_OK;
            case APP_D_OleServerBusyTimeout:
                vb6_AppSetOleServerBusyTimeout(app_variantToLong(&args[0]));
                return S_OK;
            case APP_D_OleServerBusyRaiseError:
                vb6_AppSetOleServerBusyRaiseError(app_variantToLong(&args[0]));
                return S_OK;
            case APP_D_OleRequestPendingTimeout:
                vb6_AppSetOleRequestPendingTimeout(app_variantToLong(&args[0]));
                return S_OK;
            case APP_D_HelpFile:
                vb6_AppSetHelpFile(app_variantToBstr(&args[0]));
                return S_OK;
            case APP_D_OleServerBusyMsgTitle:
                vb6_AppSetOleServerBusyMsgTitle(app_variantToBstr(&args[0]));
                return S_OK;
            case APP_D_OleServerBusyMsgText:
                vb6_AppSetOleServerBusyMsgText(app_variantToBstr(&args[0]));
                return S_OK;
            case APP_D_OleRequestPendingMsgTitle:
                vb6_AppSetOleRequestPendingMsgTitle(app_variantToBstr(&args[0]));
                return S_OK;
            case APP_D_OleRequestPendingMsgText:
                vb6_AppSetOleRequestPendingMsgText(app_variantToBstr(&args[0]));
                return S_OK;
            default:
                return DISP_E_MEMBERNOTFOUND;
        }
    }

    if (isMethod && (dispIdMember == APP_D_StartLogging || dispIdMember == APP_D_LogEvent)) {
        switch (dispIdMember) {
            case APP_D_StartLogging: {
                if (argc < 2) return DISP_E_BADPARAMCOUNT;
                BSTR target = app_variantToBstr(&args[1]);
                int32_t mode = app_variantToLong(&args[0]);
                vb6_App_StartLogging(target, mode);
                return S_OK;
            }
            case APP_D_LogEvent: {
                if (argc < 1) return DISP_E_BADPARAMCOUNT;
                BSTR msg = (argc >= 2) ? app_variantToBstr(&args[1]) : app_variantToBstr(&args[0]);
                int32_t ev = (argc >= 2) ? app_variantToLong(&args[0]) : 4;
                vb6_App_LogEvent(msg, ev);
                return S_OK;
            }
            default:
                return DISP_E_MEMBERNOTFOUND;
        }
    }

    /* 属性读 (DISPATCH_PROPERTYGET) */
    if (!pVarResult) return S_OK;   /* 语句位只求副作用 */
    switch (dispIdMember) {
        case APP_D_Major:        pVarResult->vt = VT_I2; pVarResult->iVal = (SHORT)g_appMajor; return S_OK;
        case APP_D_Minor:        pVarResult->vt = VT_I2; pVarResult->iVal = (SHORT)g_appMinor; return S_OK;
        case APP_D_Revision:     pVarResult->vt = VT_I2; pVarResult->iVal = (SHORT)g_appRevision; return S_OK;
        case APP_D_Path:         pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_Path(); return S_OK;
        case APP_D_EXEName:      pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_EXEName(); return S_OK;
        case APP_D_Title:        pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_Title(); return S_OK;
        case APP_D_HelpFile:     pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_HelpFile(); return S_OK;
        case APP_D_LogPath:      pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_LogPath(); return S_OK;
        case APP_D_hInstance:
            /* b990: HINSTANCE 是指针宽 (LongPtr). VB6 的 Long 只是 32 位遗产; 晚绑定
               必须回整枚 intptr_t (x64 -> VT_I8, x86 -> VT_I4), 与静态折叠
               vb6_App_hInstance() 的 intptr_t 同宽, 不许截成低 32 位. */
#if defined(_WIN64) || defined(__x86_64__)
            pVarResult->vt = VT_I8;
            pVarResult->llVal = (LONGLONG)(intptr_t)vb6_App_hInstance(); return S_OK;
#else
            pVarResult->vt = VT_I4;
            pVarResult->lVal = (LONG)(intptr_t)vb6_App_hInstance(); return S_OK;
#endif
        case APP_D_PrevInstance: pVarResult->vt = VT_BOOL;
                                 pVarResult->boolVal = vb6_App_PrevInstance() ? VARIANT_TRUE : VARIANT_FALSE;
                                 return S_OK;
        case APP_D_CompanyName:     pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_CompanyName(); return S_OK;
        case APP_D_ProductName:     pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_ProductName(); return S_OK;
        case APP_D_FileDescription: pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_FileDescription(); return S_OK;
        case APP_D_LegalCopyright:  pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_LegalCopyright(); return S_OK;
        case APP_D_LegalTrademarks: pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_LegalTrademarks(); return S_OK;
        case APP_D_Comments:        pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_Comments(); return S_OK;
        case APP_D_StartMode:       pVarResult->vt = VT_I2; pVarResult->iVal = (SHORT)vb6_App_StartMode(); return S_OK;
        case APP_D_TaskVisible:     pVarResult->vt = VT_BOOL;
                                    pVarResult->boolVal = vb6_App_TaskVisible() ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
        case APP_D_OleServerBusyTimeout:
            pVarResult->vt = VT_I4; pVarResult->lVal = vb6_App_OleServerBusyTimeout(); return S_OK;
        case APP_D_OleServerBusyMsgTitle:
            pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_OleServerBusyMsgTitle(); return S_OK;
        case APP_D_OleServerBusyMsgText:
            pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_OleServerBusyMsgText(); return S_OK;
        case APP_D_OleServerBusyRaiseError:
            pVarResult->vt = VT_BOOL;
            pVarResult->boolVal = vb6_App_OleServerBusyRaiseError() ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
        case APP_D_OleRequestPendingTimeout:
            pVarResult->vt = VT_I4; pVarResult->lVal = vb6_App_OleRequestPendingTimeout(); return S_OK;
        case APP_D_OleRequestPendingMsgTitle:
            pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_OleRequestPendingMsgTitle(); return S_OK;
        case APP_D_OleRequestPendingMsgText:
            pVarResult->vt = VT_BSTR; pVarResult->bstrVal = vb6_App_OleRequestPendingMsgText(); return S_OK;
        case APP_D_NonModalAllowed:
            pVarResult->vt = VT_BOOL;
            pVarResult->boolVal = vb6_App_NonModalAllowed() ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
        case APP_D_LogMode:
            pVarResult->vt = VT_I4; pVarResult->lVal = vb6_App_LogMode(); return S_OK;
        case APP_D_UnattendedApp:
            pVarResult->vt = VT_BOOL;
            pVarResult->boolVal = vb6_App_UnattendedApp() ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
        case APP_D_ThreadID:
            pVarResult->vt = VT_I4; pVarResult->lVal = (LONG)GetCurrentThreadId(); return S_OK;
        case APP_D_RetainedProject:
            pVarResult->vt = VT_BOOL;
            pVarResult->boolVal = vb6_App_RetainedProject() ? VARIANT_TRUE : VARIANT_FALSE; return S_OK;
        default:
            return DISP_E_MEMBERNOTFOUND;
    }
}

static const IDispatchVtbl g_appVtbl = {
    app_QueryInterface,
    app_AddRef,
    app_Release,
    app_GetTypeInfoCount,
    app_GetTypeInfo,
    app_GetIDsOfNames,
    app_Invoke
};

void* vb6_App_Object(void) {
    if (!g_appDispatch.lpVtbl) g_appDispatch.lpVtbl = &g_appVtbl;
    return (void*)&g_appDispatch;
}

// ============================================================
// P18-C: Clipboard 对象
// ============================================================
// docs/vb6_ctlprops.md Clipboard 段: Clear / GetData / GetFormat / GetText / SetData / SetText。
// 文本统一走 Unicode (CF_UNICODETEXT); VB6 的 vbCFText(1) 在 C3 里映射到这枚 Unicode 档,
// 不写 ANSI CF_TEXT (外部仅存 CF_TEXT 时读侧保留兼容折算)。
#define VB6_CLIP_CF_TEXT          1
#define VB6_CLIP_CF_BITMAP        2
#define VB6_CLIP_CF_METAFILEPICT  3
#define VB6_CLIP_CF_DIB           8
#define VB6_CLIP_CF_PALETTE       9
#define VB6_CLIP_CF_ENHMETAFILE   14
#define VB6_CLIP_CF_HDROP         15
#define VB6_CLIP_CF_LINK          0xBF00
#define VB6_CLIP_CF_RTF           0xBF01

/* VB6 的 &HBF00/&HBF01 在源码里是 16 位有符号值 (-16640/-16639)，这里统一折成无符号比较键。 */
static int32_t clip_normFormat(int32_t format) {
    uint32_t u = (uint32_t)format & 0xFFFFu;
    if (u == 0xBF00u) return VB6_CLIP_CF_LINK;
    if (u == 0xBF01u) return VB6_CLIP_CF_RTF;
    return format;
}

static UINT clip_cfRtf(void) {
    return (UINT)RegisterClipboardFormatW(L"Rich Text Format");
}
static UINT clip_cfLink(void) {
    return (UINT)RegisterClipboardFormatW(L"Link Source");
}

/* VB6 vbCF* 格式号 -> Win32 剪贴板格式号。返回 0 表示不认识的格式。 */
static int clip_mapFormat(int32_t format, UINT* outCf) {
    if (!outCf) return 0;
    format = clip_normFormat(format);
    switch (format) {
        case 1:                     *outCf = CF_UNICODETEXT; return 1;
        case VB6_CLIP_CF_BITMAP:    *outCf = CF_BITMAP; return 1;
        case VB6_CLIP_CF_METAFILEPICT: *outCf = CF_METAFILEPICT; return 1;
        case VB6_CLIP_CF_DIB:       *outCf = CF_DIB; return 1;
        case VB6_CLIP_CF_PALETTE:   *outCf = CF_PALETTE; return 1;
        case VB6_CLIP_CF_ENHMETAFILE: *outCf = CF_ENHMETAFILE; return 1;
        case VB6_CLIP_CF_HDROP:     *outCf = CF_HDROP; return 1;
        case VB6_CLIP_CF_LINK:      *outCf = clip_cfLink(); return 1;
        case VB6_CLIP_CF_RTF:       *outCf = clip_cfRtf(); return 1;
        default: return 0;
    }
}

/* 分配一枚以 NUL 结尾的 Unicode 剪贴板全局内存。 */
static HGLOBAL clip_allocUtf16(const wchar_t* text, int len, int withBom) {
    if (len < 0) len = 0;
    size_t chars = (size_t)len + (withBom ? 2 : 1);
    HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, chars * sizeof(wchar_t));
    if (!hMem) return NULL;
    wchar_t* p = (wchar_t*)GlobalLock(hMem);
    if (!p) { GlobalFree(hMem); return NULL; }
    size_t pos = 0;
    if (withBom) p[pos++] = 0xFEFF;
    if (text && len > 0) memcpy(p + pos, text, (size_t)len * sizeof(wchar_t));
    pos += (size_t)len;
    p[pos] = 0;
    GlobalUnlock(hMem);
    return hMem;
}

/* 读全局 UTF-16 串 (可跳过自写的 RTF BOM)。 */
static BSTR clip_readUtf16Handle(HANDLE hData, int skipBom) {
    if (!hData) return SysAllocString(L"");
    wchar_t* p = (wchar_t*)GlobalLock(hData);
    if (!p) return SysAllocString(L"");
    SIZE_T bytes = GlobalSize(hData);
    size_t chars = bytes / sizeof(wchar_t);
    size_t off = 0;
    if (skipBom && chars > 0 && p[0] == 0xFEFF) off = 1;
    size_t n = off;
    while (n < chars && p[n] != 0) n++;
    BSTR result = SysAllocStringLen(p + off, (UINT)(n - off));
    GlobalUnlock(hData);
    return result ? result : SysAllocString(L"");
}

/* 读 ANSI/ACP 全局串并折成 Unicode BSTR (兼容外部仅放 CF_TEXT/旧 RTF 的剪贴板)。 */
static BSTR clip_readAnsiHandle(HANDLE hData) {
    if (!hData) return SysAllocString(L"");
    const char* p = (const char*)GlobalLock(hData);
    if (!p) return SysAllocString(L"");
    SIZE_T bytes = GlobalSize(hData);
    size_t n = 0;
    while (n < bytes && p[n] != 0) n++;
    int wlen = 0;
    if (n > 0) wlen = MultiByteToWideChar(CP_ACP, 0, p, (int)n, NULL, 0);
    BSTR result = SysAllocString(L"");
    if (wlen > 0) {
        wchar_t* wbuf = (wchar_t*)malloc(((size_t)wlen + 1) * sizeof(wchar_t));
        if (wbuf) {
            MultiByteToWideChar(CP_ACP, 0, p, (int)n, wbuf, wlen);
            wbuf[wlen] = 0;
            BSTR tmp = SysAllocStringLen(wbuf, (UINT)wlen);
            if (tmp) { SysFreeString(result); result = tmp; }
            free(wbuf);
        }
    }
    GlobalUnlock(hData);
    return result;
}

void vb6_Clipboard_Clear(void) {
    if (OpenClipboard(NULL)) { EmptyClipboard(); CloseClipboard(); }
}

void vb6_Clipboard_SetText(BSTR text, int32_t format) {
    format = clip_normFormat(format);
    if (format == VB6_CLIP_CF_LINK) { vb6_ErrRaiseNumber(294); return; }
    if (format != 1 && format != VB6_CLIP_CF_RTF) { vb6_ErrRaiseNumber(460); return; }
    const wchar_t* src = text ? (const wchar_t*)text : L"";
    int len = text ? (int)SysStringLen(text) : 0;
    UINT cf = (format == VB6_CLIP_CF_RTF) ? clip_cfRtf() : CF_UNICODETEXT;
    int withBom = (format == VB6_CLIP_CF_RTF) ? 1 : 0;
    if (!OpenClipboard(NULL)) return;
    EmptyClipboard();
    HGLOBAL hMem = clip_allocUtf16(src, len, withBom);
    if (hMem) {
        if (!SetClipboardData(cf, hMem)) GlobalFree(hMem);
    }
    CloseClipboard();
}

BSTR vb6_Clipboard_GetText(int32_t format) {
    format = clip_normFormat(format);
    if (format == 1) {
        if (!OpenClipboard(NULL)) return SysAllocString(L"");
        BSTR result = SysAllocString(L"");
        if (IsClipboardFormatAvailable(CF_UNICODETEXT)) {
            BSTR tmp = clip_readUtf16Handle(GetClipboardData(CF_UNICODETEXT), 0);
            if (tmp) { SysFreeString(result); result = tmp; }
        } else if (IsClipboardFormatAvailable(CF_TEXT)) {
            BSTR tmp = clip_readAnsiHandle(GetClipboardData(CF_TEXT));
            if (tmp) { SysFreeString(result); result = tmp; }
        }
        CloseClipboard();
        return result ? result : SysAllocString(L"");
    }
    if (format == VB6_CLIP_CF_RTF) {
        UINT cf = clip_cfRtf();
        if (!IsClipboardFormatAvailable(cf)) return SysAllocString(L"");
        if (!OpenClipboard(NULL)) return SysAllocString(L"");
        BSTR result = SysAllocString(L"");
        HANDLE hData = GetClipboardData(cf);
        if (hData) {
            SIZE_T bytes = GlobalSize(hData);
            wchar_t* p = (wchar_t*)GlobalLock(hData);
            if (p) {
                if (bytes >= sizeof(wchar_t) * 2 && p[0] == 0xFEFF) {
                    BSTR tmp = clip_readUtf16Handle(hData, 1);
                    GlobalUnlock(hData);
                    if (tmp) { SysFreeString(result); result = tmp; }
                    CloseClipboard();
                    return result ? result : SysAllocString(L"");
                }
                GlobalUnlock(hData);
                BSTR tmp = clip_readAnsiHandle(hData);
                if (tmp) { SysFreeString(result); result = tmp; }
            }
        }
        CloseClipboard();
        return result ? result : SysAllocString(L"");
    }
    if (format == VB6_CLIP_CF_LINK) return SysAllocString(L"");
    vb6_ErrRaiseNumber(460);
    return SysAllocString(L"");
}

static HGLOBAL clip_bitmapToDib(HBITMAP hBmp) {
    BITMAP bm;
    if (!hBmp || !GetObjectW(hBmp, sizeof(bm), &bm)) return NULL;
    if (bm.bmWidth <= 0 || bm.bmHeight <= 0) return NULL;
    HDC dc = GetDC(NULL);
    if (!dc) return NULL;
    BITMAPINFOHEADER bi;
    memset(&bi, 0, sizeof(bi));
    bi.biSize = sizeof(BITMAPINFOHEADER);
    bi.biWidth = bm.bmWidth;
    bi.biHeight = bm.bmHeight;
    bi.biPlanes = 1;
    bi.biBitCount = 32;
    bi.biCompression = BI_RGB;
    DWORD stride = (DWORD)(((bm.bmWidth * 32 + 31) / 32) * 4);
    DWORD imgSize = stride * (DWORD)bm.bmHeight;
    bi.biSizeImage = imgSize;
    SIZE_T total = sizeof(BITMAPINFOHEADER) + imgSize;
    HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, total);
    if (!hMem) { ReleaseDC(NULL, dc); return NULL; }
    void* p = GlobalLock(hMem);
    if (!p) { GlobalFree(hMem); ReleaseDC(NULL, dc); return NULL; }
    memset(p, 0, total);
    memcpy(p, &bi, sizeof(bi));
    void* bits = (char*)p + sizeof(BITMAPINFOHEADER);
    if (!GetDIBits(dc, hBmp, 0, (UINT)bm.bmHeight, bits, (BITMAPINFO*)&bi, DIB_RGB_COLORS)) {
        GlobalUnlock(hMem);
        GlobalFree(hMem);
        ReleaseDC(NULL, dc);
        return NULL;
    }
    memcpy(p, &bi, sizeof(bi));
    GlobalUnlock(hMem);
    ReleaseDC(NULL, dc);
    return hMem;
}

// Clipboard.SetData picture[, format] —— VB6 的格式面 (VB6Mini 实测):
//   bitmap 图只收 0/2/8 (2=vbCFBitmap, 8=vbCFDIB, 缺省按 2); 3/14/15/1 交 461。
//   写 CF_BITMAP + CF_DIB 两份, 这样 GetFormat(2)/GetFormat(8) 都答真 (同 VB6 行为);
//   所有句柄都复制一份再交剪贴板, IPicture 本体仍归调用方。
void vb6_Clipboard_SetData(void* pPicture, int32_t format) {
    if (!pPicture) { vb6_ErrRaiseNumber(91); return; }
    format = clip_normFormat(format);
    if (format == 0) format = VB6_CLIP_CF_BITMAP;
    if (format != VB6_CLIP_CF_BITMAP && format != VB6_CLIP_CF_DIB
        && format != VB6_CLIP_CF_METAFILEPICT && format != VB6_CLIP_CF_ENHMETAFILE) {
        vb6_ErrRaiseNumber(461);
        return;
    }
    IPicture* pPic = (IPicture*)pPicture;
    OLE_HANDLE hOle = 0;
    SHORT ptype = 0;
    if (pPic->lpVtbl->get_Type) pPic->lpVtbl->get_Type(pPic, &ptype);
    if (pPic->lpVtbl->get_Handle) pPic->lpVtbl->get_Handle(pPic, &hOle);
    if (!hOle) { vb6_ErrRaiseNumber(461); return; }
    if (ptype == 0) ptype = PICTYPE_BITMAP;

    if (ptype == PICTYPE_ENHMETAFILE && format == VB6_CLIP_CF_ENHMETAFILE) {
        HENHMETAFILE hCopy = CopyEnhMetaFileW((HENHMETAFILE)(uintptr_t)hOle, NULL);
        if (!hCopy) { vb6_ErrRaiseNumber(461); return; }
        if (!OpenClipboard(NULL)) { DeleteEnhMetaFile(hCopy); return; }
        EmptyClipboard();
        if (!SetClipboardData(CF_ENHMETAFILE, hCopy)) DeleteEnhMetaFile(hCopy);
        CloseClipboard();
        return;
    }
    if (ptype != PICTYPE_BITMAP
        || (format != VB6_CLIP_CF_BITMAP && format != VB6_CLIP_CF_DIB)) {
        vb6_ErrRaiseNumber(461);
        return;
    }
    HBITMAP hSrc = (HBITMAP)(uintptr_t)hOle;
    HBITMAP hCopy = (HBITMAP)CopyImage((HANDLE)hSrc, IMAGE_BITMAP, 0, 0, 0);
    HGLOBAL hDib = clip_bitmapToDib(hSrc);
    if (!hCopy && !hDib) { vb6_ErrRaiseNumber(461); return; }
    if (!OpenClipboard(NULL)) {
        if (hCopy) DeleteObject(hCopy);
        if (hDib) GlobalFree(hDib);
        return;
    }
    EmptyClipboard();
    if (hCopy) {
        if (!SetClipboardData(CF_BITMAP, hCopy)) DeleteObject(hCopy);
    }
    if (hDib) {
        if (!SetClipboardData(CF_DIB, hDib)) GlobalFree(hDib);
    }
    CloseClipboard();
}

// Clipboard.GetData([format]) —— VB6 的返回是 Variant(L), 内容是剪贴板句柄数值:
//   Text/Clear 时 0 句柄的 0/2/3/8/9/14 交 Long 0 (无错); 1/15/&HBF00/&HBF01/负数/未知交 460。
//   (与 VB6Mini 真机读数一致; 文本请走 GetText, 其内容是 Unicode Text。)
vb6_VARIANT vb6_Clipboard_GetData(int32_t format) {
    if (format == 0) format = VB6_CLIP_CF_BITMAP;
    if (format != VB6_CLIP_CF_BITMAP && format != VB6_CLIP_CF_METAFILEPICT
        && format != VB6_CLIP_CF_DIB && format != VB6_CLIP_CF_PALETTE
        && format != VB6_CLIP_CF_ENHMETAFILE) {
        vb6_ErrRaiseNumber(460);
        return vb6_VariantEmpty();
    }
    UINT cf = 0;
    if (!clip_mapFormat(format, &cf)) return vb6_VariantLong(0);
    HANDLE hData = NULL;
    if (OpenClipboard(NULL)) {
        hData = GetClipboardData(cf);
        CloseClipboard();
    }
    /* b990: GetData 交回的是 HBITMAP/HENHMETAFILE 等内核句柄 —— 指针宽 (x64 64 位).
       VB6 32 位里它是 Long, 但 x64 按 int32 截断就拿不到可用句柄. TypeName 仍答 "Long". */
#if defined(_WIN64) || defined(__x86_64__)
    return vb6_VariantLongLong((int64_t)(intptr_t)hData);
#else
    return vb6_VariantLong((int32_t)(intptr_t)hData);
#endif
}

int32_t vb6_Clipboard_GetFormat(int32_t format) {
    format = clip_normFormat(format);
    if (format == 1) {
        int avail = IsClipboardFormatAvailable(CF_UNICODETEXT)
                 || IsClipboardFormatAvailable(CF_TEXT)
                 || IsClipboardFormatAvailable(CF_OEMTEXT);
        return avail ? -1 : 0;
    }
    if (format == 0 || format < 0) return 0;
    UINT cf = 0;
    if (clip_mapFormat(format, &cf)) {
        if (format == VB6_CLIP_CF_LINK) {
            int avail = IsClipboardFormatAvailable(cf)
                     || IsClipboardFormatAvailable((UINT)RegisterClipboardFormatW(L"Link"))
                     || IsClipboardFormatAvailable(CF_HDROP);
            return avail ? -1 : 0;
        }
        return IsClipboardFormatAvailable(cf) ? -1 : 0;
    }
    if (format <= 0xFFFF) return IsClipboardFormatAvailable((UINT)format) ? -1 : 0;
    return 0;
}

/* ---- Clipboard 晚绑定单例 IDispatch ---- */
typedef struct vb6_ClipboardDispatch {
    const IDispatchVtbl* lpVtbl;
    LONG ref;
} vb6_ClipboardDispatch;

static vb6_ClipboardDispatch g_clipboardDispatch = { NULL, 1 };

#define CLIP_D_Clear     131072
#define CLIP_D_GetData   131073
#define CLIP_D_SetData   131074
#define CLIP_D_GetText   131075
#define CLIP_D_SetText   131076
#define CLIP_D_GetFormat 131077

static const wchar_t* const kClipNames[] = {
    L"", L"Clear", L"GetData", L"SetData", L"GetText", L"SetText", L"GetFormat"
};
static const DISPID kClipIds[] = {
    0, CLIP_D_Clear, CLIP_D_GetData, CLIP_D_SetData, CLIP_D_GetText, CLIP_D_SetText, CLIP_D_GetFormat
};

static HRESULT STDMETHODCALLTYPE clip_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    *ppv = NULL;
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE clip_AddRef(IDispatch* self) {
    vb6_ClipboardDispatch* o = (vb6_ClipboardDispatch*)self;
    return (ULONG)InterlockedIncrement(&o->ref);
}
static ULONG STDMETHODCALLTYPE clip_Release(IDispatch* self) {
    vb6_ClipboardDispatch* o = (vb6_ClipboardDispatch*)self;
    LONG n = InterlockedDecrement(&o->ref);
    if (n < 1) { o->ref = 1; n = 1; }
    return (ULONG)(n - 1);
}
static HRESULT STDMETHODCALLTYPE clip_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE clip_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                   LCID lcid, ITypeInfo** ppTInfo) {
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE clip_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                    LPOLESTR* rgszNames, UINT cNames,
                                                    LCID lcid, DISPID* rgDispId) {
    if (!rgDispId || !rgszNames) return E_INVALIDARG;
    for (UINT i = 0; i < cNames; i++) {
        rgDispId[i] = DISPID_UNKNOWN;
        for (int d = 1; d < (int)(sizeof(kClipNames) / sizeof(kClipNames[0])); d++) {
            if (_wcsicmp(rgszNames[i], kClipNames[d]) == 0) { rgDispId[i] = kClipIds[d]; break; }
        }
    }
    return (rgDispId[0] == DISPID_UNKNOWN) ? DISP_E_UNKNOWNNAME : S_OK;
}
static int32_t clip_variantToLong(const VARIANT* v) {
    if (!v) return 0;
    return vb6_VariantToLong(*(const vb6_VARIANT*)v);
}
static BSTR clip_variantToBstrCopy(const VARIANT* v) {
    if (!v) return SysAllocString(L"");
    if (v->vt == VT_BSTR && v->bstrVal) return SysAllocString(v->bstrVal);
    if (v->vt == VT_EMPTY || v->vt == VT_NULL) return SysAllocString(L"");
    BSTR s = vb6_VariantToString(*(const vb6_VARIANT*)v);
    return s ? s : SysAllocString(L"");
}
static void* clip_variantToPicture(const VARIANT* v, IPicture** outPic, int* outRelease) {
    if (outPic) *outPic = NULL;
    if (outRelease) *outRelease = 0;
    if (!v) return NULL;
    IUnknown* unk = NULL;
    if (v->vt == VT_DISPATCH && v->pdispVal) unk = (IUnknown*)v->pdispVal;
    else if (v->vt == VT_UNKNOWN && v->punkVal) unk = v->punkVal;
    if (!unk) return NULL;
    IPicture* pic = NULL;
    if (SUCCEEDED(unk->lpVtbl->QueryInterface(unk, &IID_IPicture, (void**)&pic)) && pic) {
        if (outPic) *outPic = pic;
        if (outRelease) *outRelease = 1;
        return (void*)pic;
    }
    return NULL;
}
static HRESULT STDMETHODCALLTYPE clip_Invoke(IDispatch* self, DISPID dispIdMember,
                                             REFIID riid, LCID lcid, WORD wFlags,
                                             DISPPARAMS* pDispParams, VARIANT* pVarResult,
                                             EXCEPINFO* pExcepInfo, UINT* puArgErr) {
    if (!(wFlags & (DISPATCH_METHOD | DISPATCH_PROPERTYGET))) return DISP_E_MEMBERNOTFOUND;
    VARIANT* args = (pDispParams && pDispParams->cArgs > 0) ? pDispParams->rgvarg : NULL;
    UINT argc = pDispParams ? pDispParams->cArgs : 0;
    if (pVarResult) VariantInit(pVarResult);

    if (dispIdMember == CLIP_D_Clear) {
        if (argc != 0) return DISP_E_BADPARAMCOUNT;
        vb6_Clipboard_Clear();
        return S_OK;
    }
    if (dispIdMember == CLIP_D_SetText) {
        if (argc < 1 || argc > 2 || !args) return DISP_E_BADPARAMCOUNT;
        BSTR text = clip_variantToBstrCopy(&args[argc >= 2 ? 1 : 0]);
        int32_t fmt = (argc >= 2) ? clip_variantToLong(&args[0]) : 1;
        vb6_Clipboard_SetText(text, fmt);
        SysFreeString(text);
        return S_OK;
    }
    if (dispIdMember == CLIP_D_SetData) {
        if (argc < 1 || argc > 2 || !args) return DISP_E_BADPARAMCOUNT;
        int32_t fmt = (argc >= 2) ? clip_variantToLong(&args[0]) : 2;
        IPicture* pic = NULL; int rel = 0;
        void* p = clip_variantToPicture(&args[argc >= 2 ? 1 : 0], &pic, &rel);
        vb6_Clipboard_SetData(p, fmt);
        if (rel && pic) pic->lpVtbl->Release(pic);
        return S_OK;
    }
    if (dispIdMember == CLIP_D_GetText) {
        if (argc > 1 || (argc == 1 && !args)) return DISP_E_BADPARAMCOUNT;
        int32_t fmt = (argc >= 1) ? clip_variantToLong(&args[0]) : 1;
        BSTR s = vb6_Clipboard_GetText(fmt);
        if (pVarResult) { pVarResult->vt = VT_BSTR; pVarResult->bstrVal = s; }
        else SysFreeString(s);
        return S_OK;
    }
    if (dispIdMember == CLIP_D_GetFormat) {
        if (argc != 1 || !args) return DISP_E_BADPARAMCOUNT;
        int32_t r = vb6_Clipboard_GetFormat(clip_variantToLong(&args[0]));
        if (pVarResult) { pVarResult->vt = VT_BOOL; pVarResult->boolVal = r ? VARIANT_TRUE : VARIANT_FALSE; }
        return S_OK;
    }
    if (dispIdMember == CLIP_D_GetData) {
        if (argc > 1 || (argc == 1 && !args)) return DISP_E_BADPARAMCOUNT;
        int32_t fmt = (argc >= 1) ? clip_variantToLong(&args[0]) : 2;
        vb6_VARIANT v = vb6_Clipboard_GetData(fmt);
        if (pVarResult) {
            pVarResult->vt = VT_EMPTY;
            if (v.vt == vb6_vtLong) { pVarResult->vt = VT_I4; pVarResult->lVal = v.lVal; }
            else if (v.vt == (vb6_vartype)VT_I8) { pVarResult->vt = VT_I8; pVarResult->llVal = v.llVal; }
        }
        return S_OK;
    }
    return DISP_E_MEMBERNOTFOUND;
}

static const IDispatchVtbl g_clipboardVtbl = {
    clip_QueryInterface,
    clip_AddRef,
    clip_Release,
    clip_GetTypeInfoCount,
    clip_GetTypeInfo,
    clip_GetIDsOfNames,
    clip_Invoke
};

void* vb6_Clipboard_Object(void) {
    if (!g_clipboardDispatch.lpVtbl) g_clipboardDispatch.lpVtbl = &g_clipboardVtbl;
    return (void*)&g_clipboardDispatch;
}
// ============================================================
// P18-C: Screen 对象
// ============================================================
#define VB6_TWIPS_PER_INCH 1440

int32_t vb6_Screen_Width(void) {
    HDC dc = GetDC(NULL);
    int w = GetDeviceCaps(dc, HORZRES);
    int dpi = GetDeviceCaps(dc, LOGPIXELSX);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)(w * (double)VB6_TWIPS_PER_INCH / dpi) : w * 15;
}

int32_t vb6_Screen_Height(void) {
    HDC dc = GetDC(NULL);
    int h = GetDeviceCaps(dc, VERTRES);
    int dpi = GetDeviceCaps(dc, LOGPIXELSY);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)(h * (double)VB6_TWIPS_PER_INCH / dpi) : h * 15;
}

int32_t vb6_Screen_MouseX(void) {
    POINT pt; GetCursorPos(&pt);
    HDC dc = GetDC(NULL);
    int dpi = GetDeviceCaps(dc, LOGPIXELSX);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)(pt.x * (double)VB6_TWIPS_PER_INCH / dpi) : pt.x * 15;
}

int32_t vb6_Screen_MouseY(void) {
    POINT pt; GetCursorPos(&pt);
    HDC dc = GetDC(NULL);
    int dpi = GetDeviceCaps(dc, LOGPIXELSY);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)(pt.y * (double)VB6_TWIPS_PER_INCH / dpi) : pt.y * 15;
}

void* vb6_Screen_ActiveControl(void) {
    return (void*)GetFocus();
}

void* vb6_Screen_ActiveForm(void) {
    HWND hwnd = GetFocus();
    while (hwnd && !IsWindowVisible(hwnd)) hwnd = GetParent(hwnd);
    while (hwnd) {
        HWND parent = GetParent(hwnd);
        if (!parent || parent == GetDesktopWindow()) break;
        if (GetWindowLongPtrA(hwnd, GWLP_HWNDPARENT) == 0) break;
        hwnd = (HWND)GetWindowLongPtrA(hwnd, GWLP_HWNDPARENT);
        if (!hwnd) break;
    }
    return (void*)hwnd;
}

int32_t vb6_Screen_TwipsPerPixelX(void) {
    HDC dc = GetDC(NULL);
    int dpi = GetDeviceCaps(dc, LOGPIXELSX);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)((double)VB6_TWIPS_PER_INCH / dpi + 0.5) : 15;
}

int32_t vb6_Screen_TwipsPerPixelY(void) {
    HDC dc = GetDC(NULL);
    int dpi = GetDeviceCaps(dc, LOGPIXELSY);
    ReleaseDC(NULL, dc);
    return dpi > 0 ? (int32_t)((double)VB6_TWIPS_PER_INCH / dpi + 0.5) : 15;
}

// Fix 161f: Screen.MousePointer 全局读/写。与控件级 vb6_Get/SetMousePointer
// (窗口 prop, vb6forms_style.c) 不同, Screen 的是 **VB6 全局**鼠标指针:
// CWaitCursor 这类类的用法 = Class_Initialize 存旧值 → ShowCursor(vbHourglass)
// → Class_Terminate 恢复。这里保存全局值并立即 SetCursor 生效。
static int32_t g_screenMousePointer = 0;

int32_t vb6_Screen_MousePointer(void) {
    return g_screenMousePointer;
}

void vb6_Screen_SetMousePointer(int32_t pointer) {
    g_screenMousePointer = pointer;
    // 99 = Custom ( vbCustom) 不动; 其余按 VB6 值映射系统光标。
    if (pointer == 99) return;
    LPCWSTR name = IDC_ARROW;
    switch (pointer) {
        case 2:  name = IDC_CROSS;   break;
        case 3:  name = IDC_IBEAM;   break;
        case 5:  case 6: case 7: case 8: case 9:
                 name = IDC_SIZEALL; break;
        case 10: name = IDC_UPARROW; break;
        case 11: name = IDC_WAIT;    break;
        case 0:  case 1: default:    break;   // Default/Arrow
    }
    SetCursor(LoadCursorW(NULL, name));
}

// ============================================================
// P18-C: Printer 对象
// ============================================================
// b997: per-object Printer state. Slot 0 = default `Printer` singleton; slot
// i+1 = `Printers(i)` pool object (vb6_PrinterDisp.index >= 0). printerDispInvoke
// switches g_printerActSlot around the call, so every vb6_Printer_* entry (and
// the g_printer* macros below) targets the object being dispatched. Static
// `Printer.X` always runs on slot 0 (the default printer).
#define VB6_MAX_PRINTERS 128
typedef struct vb6_PrinterState {
    HDC dc;
    int started;
    DOCINFOW docInfo;
    int curX;
    int curY;
    int32_t page;
    int32_t scaleMode;          /* 1 = vbTwips (VB6 default) */
    double scaleLeft, scaleTop, scaleWidth, scaleHeight;
    int32_t orientation, paperSize, zoom, paperBin, colorMode, duplex;
    int32_t trackDefault, rightToLeft, fontTransparent;
    int32_t copies, printQuality;
    vb6_ComIface_Font* font;
    /* b997: drawing state (formerly file statics in vb6forms_draw.c) */
    int32_t drawX, drawY, drawFg, drawWidth;
    int32_t drawStyle, fillStyle, fillColor, drawMode;
    int32_t fillExplicit;       /* b997: FillStyle/FillColor ever set (else legacy fill) */
    /* b997: setup properties fed into the print job DEVMODE */
    uint32_t setupSet;
    int32_t zoomApplied;
    BSTR pinnedDevice;          /* TrackDefault=False pins the first job device */
    int inited;
} vb6_PrinterState;

#define DP_SETUP_ORIENT     0x01u
#define DP_SETUP_PAPER      0x02u
#define DP_SETUP_BIN        0x04u
#define DP_SETUP_COLOR      0x08u
#define DP_SETUP_DUPLEX     0x10u

static vb6_PrinterState g_printerStates[VB6_MAX_PRINTERS + 1];
static int g_printerActSlot = 0;

static vb6_PrinterState* vb6_printerSlot(int slot) {
    vb6_PrinterState* s = &g_printerStates[slot];
    if (!s->inited) {
        memset(s, 0, sizeof(*s));
        s->inited = 1;
        s->page = 1;
        s->scaleMode = 1;
        s->orientation = 1;
        s->paperSize = 9;
        s->colorMode = 1;
        s->trackDefault = -1;
        s->fontTransparent = 0;
        s->copies = 1;
        s->drawFg = -1;
        s->drawWidth = 1;
        s->drawStyle = 0;
        s->fillStyle = 1;
        s->fillColor = 0;
        s->drawMode = 13;
    }
    return s;
}
static vb6_PrinterState* vb6_PrinterCur(void) { return vb6_printerSlot(g_printerActSlot); }

#define g_printerDC              (vb6_PrinterCur()->dc)
#define g_printerStarted         (vb6_PrinterCur()->started)
#define g_docInfo                (vb6_PrinterCur()->docInfo)
#define g_printerCurrentX        (vb6_PrinterCur()->curX)
#define g_printerCurrentY        (vb6_PrinterCur()->curY)
#define g_printerPage            (vb6_PrinterCur()->page)
#define g_printerScaleMode       (vb6_PrinterCur()->scaleMode)
#define g_printerScaleLeft       (vb6_PrinterCur()->scaleLeft)
#define g_printerScaleTop        (vb6_PrinterCur()->scaleTop)
#define g_printerScaleWidth      (vb6_PrinterCur()->scaleWidth)
#define g_printerScaleHeight     (vb6_PrinterCur()->scaleHeight)
#define g_printerOrientation     (vb6_PrinterCur()->orientation)
#define g_printerPaperSize       (vb6_PrinterCur()->paperSize)
#define g_printerZoom            (vb6_PrinterCur()->zoom)
#define g_printerPaperBin        (vb6_PrinterCur()->paperBin)
#define g_printerColorMode       (vb6_PrinterCur()->colorMode)
#define g_printerDuplex          (vb6_PrinterCur()->duplex)
#define g_printerTrackDefault    (vb6_PrinterCur()->trackDefault)
#define g_printerRightToLeft     (vb6_PrinterCur()->rightToLeft)
#define g_printerFontTransparent (vb6_PrinterCur()->fontTransparent)
#define g_printerFont            (vb6_PrinterCur()->font)
#define g_printerCopies          (vb6_PrinterCur()->copies)
#define g_printerPrintQuality    (vb6_PrinterCur()->printQuality)

static int vb6_PrinterResolveDevice(BSTR* outDev, BSTR* outPort);
static DEVMODEW* vb6_PrinterBuildDevMode(vb6_PrinterState* s, const wchar_t* dev);
static void vb6_PrinterApplyZoom(HDC dc);

static void vb6_Printer_EnsureDC(void) {
    if (!g_printerDC) {
        BSTR dev = NULL, port = NULL;
        if (vb6_PrinterResolveDevice(&dev, &port) && dev) {
            DEVMODEW* dm = vb6_PrinterBuildDevMode(vb6_PrinterCur(), dev);
            g_printerDC = CreateDCW(L"WINSPOOL", dev, port, dm);
            if (!g_printerDC) g_printerDC = CreateDCW(L"WINSPOOL", dev, port, NULL);
            if (dm) free(dm);
        }
        if (!g_printerDC) g_printerDC = CreateDCW(L"WINSPOOL", NULL, NULL, NULL);
        if (dev) SysFreeString(dev);
        if (port) SysFreeString(port);
    }
    if (g_printerDC && !g_printerStarted) {
        memset(&g_docInfo, 0, sizeof(g_docInfo));
        g_docInfo.cbSize = sizeof(g_docInfo);
        g_docInfo.lpszDocName = L"VB6 Print Job";
        StartDocW(g_printerDC, &g_docInfo);
        StartPage(g_printerDC);
        g_printerStarted = 1;
        g_printerCurrentX = 0;
        g_printerCurrentY = 0;
        g_printerPage = 1;
        vb6_PrinterApplyZoom(g_printerDC);
    }
}

static HFONT vb6_Printer_FontHFont(HDC dc);
void vb6_Printer_Print(BSTR text) {
    vb6_Printer_EnsureDC();
    if (!g_printerDC) return;
    HFONT hf = vb6_Printer_FontHFont(g_printerDC);
    HGDIOBJ hOld = hf ? SelectObject(g_printerDC, hf) : NULL;
    int oldBk = SetBkMode(g_printerDC, g_printerFontTransparent ? TRANSPARENT : OPAQUE);
    int rtl = g_printerRightToLeft != 0;
    DWORD oldAlign = 0;
    if (rtl) oldAlign = SetTextAlign(g_printerDC, TA_LEFT | TA_RTLREADING);
    TextOutW(g_printerDC, g_printerCurrentX, g_printerCurrentY, text, SysStringLen(text));
    SIZE sz;
    GetTextExtentPoint32W(g_printerDC, text, SysStringLen(text), &sz);
    g_printerCurrentY += sz.cy;
    if (rtl) SetTextAlign(g_printerDC, oldAlign);
    SetBkMode(g_printerDC, oldBk);
    if (hOld) SelectObject(g_printerDC, hOld);
    if (hf) DeleteObject(hf);
}

void vb6_Printer_EndDoc(void) {
    if (g_printerDC && g_printerStarted) {
        EndPage(g_printerDC);
        EndDoc(g_printerDC);
        g_printerStarted = 0;
    }
    if (g_printerDC) { DeleteDC(g_printerDC); g_printerDC = NULL; }
    g_printerPage = 1;
    vb6_PrinterCur()->zoomApplied = 0;
}

void vb6_Printer_NewPage(void) {
    if (g_printerDC && g_printerStarted) {
        EndPage(g_printerDC);
        StartPage(g_printerDC);
        g_printerCurrentX = 0;
        g_printerCurrentY = 0;
        g_printerPage++;
        vb6_PrinterCur()->zoomApplied = 0;
        vb6_PrinterApplyZoom(g_printerDC);
    }
}

int32_t vb6_Printer_Width(void) {
    vb6_Printer_EnsureDC();
    if (!g_printerDC) return 0;
    // P20-44: VB6 Printer.Width返回twips(1440/inch), 不是pixels
    int px = GetDeviceCaps(g_printerDC, PHYSICALWIDTH);
    int dpi = GetDeviceCaps(g_printerDC, LOGPIXELSX);
    return dpi > 0 ? (int32_t)((int64_t)px * 1440 / dpi) : px;
}

int32_t vb6_Printer_Height(void) {
    vb6_Printer_EnsureDC();
    if (!g_printerDC) return 0;
    // P20-44: VB6 Printer.Height返回twips(1440/inch), 不是pixels
    int px = GetDeviceCaps(g_printerDC, PHYSICALHEIGHT);
    int dpi = GetDeviceCaps(g_printerDC, LOGPIXELSY);
    return dpi > 0 ? (int32_t)((int64_t)px * 1440 / dpi) : px;
}

int32_t vb6_Printer_CurrentX(void) { return g_printerCurrentX; }
int32_t vb6_Printer_CurrentY(void) { return g_printerCurrentY; }
void vb6_Printer_SetCurrentX(int32_t x) { g_printerCurrentX = x; }
void vb6_Printer_SetCurrentY(int32_t y) { g_printerCurrentY = y; }

// Task #39: Printer / Printers 内置全局对象 (声明见 vb6rtl_builtin.h)。
// cDlg.cls 的 `If Not Printer Is Nothing Then ... hDC = Printer.hDC` 与
// `For Each iPrn In Printers` 此前分别生成 me->Printer (C2039) / Printers
// (C2065) — 裸名拦截 (cgen_expr_ident_builtin.inc) 之后由此三个 RTL 入口承接。
// b994: 裸值 (`Set x = Printer` / `Is Nothing`) 交 Printer IDispatch 单例, 不再交
// HDC 哨兵 (那是 `Printer.hDC` 专用; 无打印机时恒 NULL ⇒ Set 得 Nothing)。
void* vb6_Printer_Object(void) {
    return vb6_Printer_Dispatch();
}

// b994: 裸 `Screen` 交 Screen IDispatch 单例 (`Set x = Screen` 得到真对象;
// 以前返 NULL 哨兵 ⇒ Nothing)。
void* vb6_Screen_Object(void) {
    return vb6_Screen_Dispatch();
}

void* vb6_Printer_hDC(void) {
    vb6_Printer_EnsureDC();
    return (void*)g_printerDC;
}

// b994: 裸 `Printers` (`Set x = Printers` / `For Each p In Printers`) 交 Printers
// IDispatch 单例 (带 Count / Item / _NewEnum); 原先交空 RTL Collection.
void* vb6_Printers_Collection(void) {
    return vb6_Printers_Dispatch();
}

// b997: bare `Forms` in object context (`Set x = Forms`) returns the Forms
// collection IDispatch singleton (same object as VB.Global.Forms / g.Forms).
void* vb6_Forms_Collection(void) {
    return vb6_Forms_Dispatch();
}

// C2224 Printer/Printers 数据属性族 (声明与理由见 vb6rtl_builtin.h)。
// Item 结构体里的两个 BSTR 用进程级共享空串: 它们只被当**结构体字段**读
// (vb6_BSTR_Assign 复制落地, 发码侧不把字段当 mint 回收)。
static BSTR vb6_prn_EmptyStr(void) {
    static BSTR s_empty = NULL;
    if (!s_empty) s_empty = SysAllocString(L"");
    return s_empty;
}

/* b994: 真实打印机枚举 (EnumPrintersW level 2) —— Printers.Count / Printers(i)
   的数据源。进程级缓存 (首问懒加载); 无打印机时 Count=0 (For Each 零次, 与旧口径一致).
   Printers_Item 结构体字段只被读 (vb6_BSTR_Assign 复制), 别名缓存 BSTR 安全. */
typedef struct vb6_PrinterEntry {
    BSTR device;
    BSTR port;
    BSTR driver;
} vb6_PrinterEntry;

static vb6_PrinterEntry g_printerList[VB6_MAX_PRINTERS];
static int32_t g_printerListCount = -1;   /* -1 = 尚未枚举 */

static void vb6_PrinterListEnsure(void) {
    if (g_printerListCount >= 0) return;
    g_printerListCount = 0;
    DWORD needed = 0, returned = 0;
    EnumPrintersW(PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS, NULL, 2,
                  NULL, 0, &needed, &returned);
    if (needed == 0) return;
    BYTE* buf = (BYTE*)malloc(needed);
    if (!buf) return;
    if (EnumPrintersW(PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS, NULL, 2,
                      buf, needed, &needed, &returned) && returned > 0) {
        PRINTER_INFO_2W* arr = (PRINTER_INFO_2W*)buf;
        int32_t n = (int32_t)returned;
        if (n > VB6_MAX_PRINTERS) n = VB6_MAX_PRINTERS;
        for (int32_t i = 0; i < n; i++) {
            g_printerList[i].device = SysAllocString(arr[i].pPrinterName ? arr[i].pPrinterName : L"");
            g_printerList[i].port   = SysAllocString(arr[i].pPortName ? arr[i].pPortName : L"");
            g_printerList[i].driver = SysAllocString(arr[i].pDriverName ? arr[i].pDriverName : L"");
        }
        g_printerListCount = n;
    }
    free(buf);
}

/* 默认打印机名 (owned BSTR; 无默认/无打印机 => NULL) */
static BSTR vb6_PrinterDefaultName(void) {
    DWORD n = 0;
    GetDefaultPrinterW(NULL, &n);
    if (n == 0) return NULL;
    wchar_t* buf = (wchar_t*)malloc((size_t)n * sizeof(wchar_t));
    if (!buf) return NULL;
    BSTR res = NULL;
    if (GetDefaultPrinterW(buf, &n)) res = SysAllocString(buf);
    free(buf);
    return res;
}

static BSTR vb6_PrinterDefaultPort(void) {
    BSTR def = vb6_PrinterDefaultName();
    BSTR res = NULL;
    if (def) {
        vb6_PrinterListEnsure();
        for (int32_t i = 0; i < g_printerListCount; i++) {
            if (g_printerList[i].device
                && _wcsicmp(g_printerList[i].device, def) == 0) {
                res = SysAllocString(g_printerList[i].port ? g_printerList[i].port : L"");
                break;
            }
        }
        SysFreeString(def);
    }
    return res ? res : SysAllocString(L"");
}

/* 按索引取设备名/端口 (owned BSTR, 调用方收): index<0 = 默认打印机; 越界 => 空串 */
static BSTR vb6_PrinterNameAt(int32_t index) {
    if (index < 0) {
        BSTR d = vb6_PrinterDefaultName();
        return d ? d : SysAllocString(L"");
    }
    vb6_PrinterListEnsure();
    if (index >= 0 && index < g_printerListCount) {
        return SysAllocString(g_printerList[index].device ? g_printerList[index].device : L"");
    }
    return SysAllocString(L"");
}

static BSTR vb6_PrinterPortAt(int32_t index) {
    if (index < 0) return vb6_PrinterDefaultPort();
    vb6_PrinterListEnsure();
    if (index >= 0 && index < g_printerListCount) {
        return SysAllocString(g_printerList[index].port ? g_printerList[index].port : L"");
    }
    return SysAllocString(L"");
}

/* b997: Microsoft Print to PDF / XPS writer / Fax pop a modal "Save Print Output
   As" dialog on StartDoc when driven from a non-interactive test host. The test
   harness sets C3_NO_PRINT_DIALOG=1 so these virtual prompt devices resolve to
   "no printer" (the NULL-DC no-op the pre-b997 code hit on CI); real printers are
   unaffected and unset keeps the normal VB6 dialog behaviour. */
static int vb6_PrinterSuppressVirtual(const wchar_t* dev) {
    const char* env;
    if (!dev) return 0;
    env = getenv("C3_NO_PRINT_DIALOG");
    if (!env || !*env) return 0;
    return _wcsicmp(dev, L"Microsoft Print to PDF") == 0
        || _wcsicmp(dev, L"Microsoft XPS Document Writer") == 0
        || _wcsicmp(dev, L"Fax") == 0;
}

/* b997: device/port for the active slot. Slot 0 = default printer (TrackDefault
   False pins the first resolved device); slot i+1 = Printers(i) enumerated device. */
static int vb6_PrinterResolveDevice(BSTR* outDev, BSTR* outPort) {
    *outDev = NULL;
    *outPort = NULL;
    vb6_PrinterState* s = vb6_PrinterCur();
    if (g_printerActSlot < 1) {
        if (s->trackDefault == 0 && s->pinnedDevice) {
            if (vb6_PrinterSuppressVirtual(s->pinnedDevice)) return 0;
            *outDev = SysAllocString(s->pinnedDevice);
            vb6_PrinterListEnsure();
            for (int32_t i = 0; i < g_printerListCount; i++) {
                if (g_printerList[i].device && _wcsicmp(g_printerList[i].device, s->pinnedDevice) == 0) {
                    *outPort = SysAllocString(g_printerList[i].port ? g_printerList[i].port : L"");
                    break;
                }
            }
            return *outDev != NULL;
        }
        BSTR dev = vb6_PrinterDefaultName();
        if (!dev) return 0;
        if (vb6_PrinterSuppressVirtual(dev)) { SysFreeString(dev); return 0; }
        if (s->trackDefault == 0) s->pinnedDevice = SysAllocString(dev);
        *outDev = dev;
        vb6_PrinterListEnsure();
        for (int32_t i = 0; i < g_printerListCount; i++) {
            if (g_printerList[i].device && _wcsicmp(g_printerList[i].device, dev) == 0) {
                *outPort = SysAllocString(g_printerList[i].port ? g_printerList[i].port : L"");
                break;
            }
        }
        return 1;
    }
    vb6_PrinterListEnsure();
    int32_t idx = g_printerActSlot - 1;
    if (idx >= g_printerListCount || !g_printerList[idx].device) return 0;
    if (vb6_PrinterSuppressVirtual(g_printerList[idx].device)) return 0;
    *outDev = SysAllocString(g_printerList[idx].device);
    *outPort = SysAllocString(g_printerList[idx].port ? g_printerList[idx].port : L"");
    return *outDev != NULL;
}

/* b997: fold the Printer setup properties into a DEVMODE for CreateDCW so the
   job actually prints with Orientation / PaperSize / PaperBin / ColorMode / Duplex. */
static DEVMODEW* vb6_PrinterBuildDevMode(vb6_PrinterState* s, const wchar_t* dev) {
    if (!dev || !*dev || !s || s->setupSet == 0) return NULL;
    LONG sz = DocumentPropertiesW(NULL, NULL, (LPWSTR)dev, NULL, NULL, 0);
    if (sz <= 0) return NULL;
    DEVMODEW* dm = (DEVMODEW*)malloc((size_t)sz);
    if (!dm) return NULL;
    memset(dm, 0, (size_t)sz);
    if (DocumentPropertiesW(NULL, NULL, (LPWSTR)dev, dm, NULL, DM_OUT_BUFFER) != IDOK) {
        free(dm);
        return NULL;
    }
    DWORD fields = 0;
    if ((s->setupSet & DP_SETUP_ORIENT) && (s->orientation == 1 || s->orientation == 2)) {
        dm->dmOrientation = (short)s->orientation;
        fields |= DM_ORIENTATION;
    }
    if ((s->setupSet & DP_SETUP_PAPER) && s->paperSize > 0) {
        dm->dmPaperSize = (short)s->paperSize;
        fields |= DM_PAPERSIZE;
    }
    if ((s->setupSet & DP_SETUP_BIN) && s->paperBin > 0) {
        dm->dmDefaultSource = (short)s->paperBin;
        fields |= DM_DEFAULTSOURCE;
    }
    if ((s->setupSet & DP_SETUP_COLOR) && (s->colorMode == 1 || s->colorMode == 2)) {
        dm->dmColor = (s->colorMode == 1) ? DMCOLOR_MONOCHROME : DMCOLOR_COLOR;
        fields |= DM_COLOR;
    }
    if ((s->setupSet & DP_SETUP_DUPLEX) && s->duplex >= 1 && s->duplex <= 3) {
        dm->dmDuplex = (short)s->duplex;
        fields |= DM_DUPLEX;
    }
    if (fields == 0) {
        free(dm);
        return NULL;
    }
    dm->dmFields |= fields;
    return dm;
}

/* b997: Printer.Zoom percent -> world transform scale on the job DC. */
static void vb6_PrinterApplyZoom(HDC dc) {
    vb6_PrinterState* s;
    XFORM xf;
    int32_t z;
    if (!dc) return;
    s = vb6_PrinterCur();
    z = s->zoom;
    memset(&xf, 0, sizeof(xf));
    if (z > 0 && z != 100) {
        xf.eM11 = (FLOAT)z / 100.0f;
        xf.eM22 = (FLOAT)z / 100.0f;
        if (SetGraphicsMode(dc, GM_ADVANCED)) {
            if (SetWorldTransform(dc, &xf)) s->zoomApplied = 1;
        }
        return;
    }
    if (s->zoomApplied) {
        xf.eM11 = 1.0f;
        xf.eM22 = 1.0f;
        if (SetGraphicsMode(dc, GM_ADVANCED)) SetWorldTransform(dc, &xf);
        s->zoomApplied = 0;
    }
}

/* b997: temporary DC for read-only metrics when no job DC exists yet (never
   StartDoc: measuring/enumerating must not enqueue a spool job). */
static HDC vb6_PrinterTempDC(void) {
    HDC dc = NULL;
    BSTR dev = NULL, port = NULL;
    if (g_printerDC) return NULL;
    if (vb6_PrinterResolveDevice(&dev, &port) && dev) {
        DEVMODEW* dm = vb6_PrinterBuildDevMode(vb6_PrinterCur(), dev);
        dc = CreateDCW(L"WINSPOOL", dev, port, dm);
        if (dm) free(dm);
    }
    if (!dc) dc = CreateDCW(L"WINSPOOL", NULL, NULL, NULL);
    if (dev) SysFreeString(dev);
    if (port) SysFreeString(port);
    return dc;
}

int32_t vb6_Printers_Count(void) {
    vb6_PrinterListEnsure();
    return g_printerListCount;
}

vb6_PrinterInfo vb6_Printers_Item(int32_t index) {
    vb6_PrinterInfo info;
    vb6_PrinterListEnsure();
    if (index >= 0 && index < g_printerListCount) {
        info.DeviceName = g_printerList[index].device;
        info.Port = g_printerList[index].port;
    } else {
        info.DeviceName = vb6_prn_EmptyStr();
        info.Port = vb6_prn_EmptyStr();
    }
    info.Copies = g_printerCopies;
    info.PrintQuality = g_printerPrintQuality;
    return info;
}

// 这两枚是**出口**：按 owned BSTR 交卷（K13 的 owned 名单在册），调用方语句末会放它
// ⇒ 每次都得新造一枚，不能交共享的那一枚（否则回收刀放掉全局空串 ⇒ 堆损坏）。
BSTR vb6_Printer_DeviceName(void) { return vb6_PrinterNameAt(-1); }
BSTR vb6_Printer_Port(void) { return vb6_PrinterPortAt(-1); }
int32_t vb6_Printer_Copies(void) { return g_printerCopies; }
void vb6_Printer_SetCopies(int32_t copies) { g_printerCopies = copies; }
int32_t vb6_Printer_PrintQuality(void) { return g_printerPrintQuality; }
void vb6_Printer_SetPrintQuality(int32_t quality) { g_printerPrintQuality = quality; }

// File_PrintXP.frm:422/423 的源量纲参数。Default ScaleMode = 1 (vbTwips); b996
// adds the stored state + setter so Printer.ScaleMode is read/write (static and
// late-bound) alongside the Scale custom coordinate system.
int32_t vb6_Printer_ScaleMode(void) { return g_printerScaleMode; }

// b995: _Printer optional members (KillDoc / TextWidth / TextHeight / ScaleX /
// ScaleY / PaintPicture). Static Printer.<member> and the late-bound Invoke arm
// both land on these.

// KillDoc: abort the current print job immediately (VB6 "Immediately terminates the
// current print job"). No DC / no started job => safe no-op (cert tests run without
// opening a real job).
void vb6_Printer_KillDoc(void) {
    if (g_printerDC && g_printerStarted) {
        AbortDoc(g_printerDC);
        g_printerStarted = 0;
    }
    if (g_printerDC) { DeleteDC(g_printerDC); g_printerDC = NULL; }
    g_printerCurrentX = 0;
    g_printerCurrentY = 0;
    g_printerPage = 1;
}

// TextWidth/TextHeight: measure the string with the printer DC's current font and
// return twips (Printer.ScaleMode default = 1). If no job DC exists yet, use a
// temporary WINSPOOL DC WITHOUT StartDoc so measuring does not enqueue a spool job.
static int vb6_Printer_MeasureText(BSTR text, int wantWidth) {
    if (!text) return 0;
    HDC dc = g_printerDC;
    int ownDc = 0;
    if (!dc) {
        dc = vb6_PrinterTempDC();
        if (!dc) return 0;
        ownDc = 1;
    }
    HFONT hf = vb6_Printer_FontHFont(dc);
    HGDIOBJ hOld = hf ? SelectObject(dc, hf) : NULL;
    SIZE sz = { 0, 0 };
    GetTextExtentPoint32W(dc, text, SysStringLen(text), &sz);
    int dpi = GetDeviceCaps(dc, wantWidth ? LOGPIXELSX : LOGPIXELSY);
    if (dpi <= 0) dpi = 96;
    if (hOld) SelectObject(dc, hOld);
    if (hf) DeleteObject(hf);
    if (ownDc) DeleteDC(dc);
    return wantWidth ? (int)MulDiv(sz.cx, 1440, dpi) : (int)MulDiv(sz.cy, 1440, dpi);
}
double vb6_Printer_TextWidth(BSTR text) { return (double)vb6_Printer_MeasureText(text, 1); }
double vb6_Printer_TextHeight(BSTR text) { return (double)vb6_Printer_MeasureText(text, 0); }

// ScaleX/ScaleY: single conversion authority vb6_ScaleUnitX/Y (same as form/UC).
double vb6_Printer_ScaleX(double x, int32_t fromScale, int32_t toScale) {
    return vb6_ScaleUnitX(x, fromScale, toScale);
}
double vb6_Printer_ScaleY(double y, int32_t fromScale, int32_t toScale) {
    return vb6_ScaleUnitY(y, fromScale, toScale);
}

// PaintPicture: destination x/y/w/h are Printer ScaleMode units (twips by default),
// missing/zero width/height use the picture's natural HIMETRIC size, optional
// source rect X2/Y2/W2/H2 are HIMETRIC (IPicture::Render y-up convention).
static int vb6_Printer_TwipsToPx(double v, int dpi) {
    double px = v * (double)dpi / 1440.0;
    return (int)(px >= 0 ? px + 0.5 : px - 0.5);
}
static int vb6_Printer_VarPresents(const VARIANT* v) {
    return v && v->vt != VT_ERROR && v->vt != VT_EMPTY;
}
static void vb6_Printer_PaintPictureV(const VARIANT* vPic,
                                      const VARIANT* vx, const VARIANT* vy,
                                      const VARIANT* vw, const VARIANT* vh,
                                      const VARIANT* vx2, const VARIANT* vy2,
                                      const VARIANT* vw2, const VARIANT* vh2) {
    IPicture* pPic = NULL;
    if (!vPic || vPic->vt != VT_DISPATCH || !vPic->pdispVal) return;
    IUnknown* unk = (IUnknown*)vPic->pdispVal;
    if (FAILED(unk->lpVtbl->QueryInterface(unk, &IID_IPicture, (void**)&pPic)) || !pPic)
        return;
    vb6_Printer_EnsureDC();
    HDC dc = g_printerDC;
    if (!dc) { pPic->lpVtbl->Release(pPic); return; }
    HFONT hf = vb6_Printer_FontHFont(dc);
    HGDIOBJ hOldF = hf ? SelectObject(dc, hf) : NULL;
    int dpiX = GetDeviceCaps(dc, LOGPIXELSX); if (dpiX <= 0) dpiX = 96;
    int dpiY = GetDeviceCaps(dc, LOGPIXELSY); if (dpiY <= 0) dpiY = 96;
    OLE_XSIZE_HIMETRIC hmW = 0;
    OLE_YSIZE_HIMETRIC hmH = 0;
    pPic->lpVtbl->get_Width(pPic, &hmW);
    pPic->lpVtbl->get_Height(pPic, &hmH);
    int x = 0, y = 0, w = 0, h = 0;
    if (vb6_Printer_VarPresents(vx)) x = vb6_Printer_TwipsToPx(vb6_VariantToDouble(*(const vb6_VARIANT*)vx), dpiX);
    if (vb6_Printer_VarPresents(vy)) y = vb6_Printer_TwipsToPx(vb6_VariantToDouble(*(const vb6_VARIANT*)vy), dpiY);
    if (vb6_Printer_VarPresents(vw)) w = vb6_Printer_TwipsToPx(vb6_VariantToDouble(*(const vb6_VARIANT*)vw), dpiX);
    if (vb6_Printer_VarPresents(vh)) h = vb6_Printer_TwipsToPx(vb6_VariantToDouble(*(const vb6_VARIANT*)vh), dpiY);
    if (w <= 0) w = vb6_HimetricToPxOnDc((int)hmW, dpiX);
    if (h <= 0) h = vb6_HimetricToPxOnDc((int)hmH, dpiY);
    int swHm = (int)hmW, shHm = (int)hmH;
    int sxHm = 0, syHm = (int)hmH;
    if (vb6_Printer_VarPresents(vw2)) {
        int t = (int)vb6_VariantToDouble(*(const vb6_VARIANT*)vw2);
        if (t > 0) swHm = t;
    }
    if (vb6_Printer_VarPresents(vh2)) {
        int t = (int)vb6_VariantToDouble(*(const vb6_VARIANT*)vh2);
        if (t > 0) shHm = t;
    }
    if (vb6_Printer_VarPresents(vx2)) sxHm = (int)vb6_VariantToDouble(*(const vb6_VARIANT*)vx2);
    if (vb6_Printer_VarPresents(vy2)) syHm = (int)hmH - (int)vb6_VariantToDouble(*(const vb6_VARIANT*)vy2);
    pPic->lpVtbl->Render(pPic, dc, x, y, w, h,
                         (OLE_XPOS_HIMETRIC)sxHm, (OLE_YPOS_HIMETRIC)syHm,
                         (OLE_XSIZE_HIMETRIC)swHm, (OLE_YSIZE_HIMETRIC)(-shHm), NULL);
    if (hOldF) SelectObject(dc, hOldF);
    if (hf) DeleteObject(hf);
    pPic->lpVtbl->Release(pPic);
}
void vb6_Printer_PaintPictureAt(int argc, void** argv) {
    if (argc < 1 || !argv) return;
    const VARIANT* a[9] = { NULL };
    for (int i = 0; i < 9 && i < argc; i++) a[i] = (const VARIANT*)argv[i];
    vb6_Printer_PaintPictureV(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8]);
}

// ============================================================
// b996: _Printer remaining properties + Scale custom coordinate system
// ============================================================
static int32_t vb6_Printer_PaperTwips(int vert) {
    int owned = 0;
    HDC dc = g_printerDC;
    if (!dc) {
        dc = vb6_PrinterTempDC();
        if (dc) owned = 1;
    }
    if (!dc) return 0;
    int px = GetDeviceCaps(dc, vert ? PHYSICALHEIGHT : PHYSICALWIDTH);
    int dpi = GetDeviceCaps(dc, vert ? LOGPIXELSY : LOGPIXELSX);
    if (owned) DeleteDC(dc);
    return dpi > 0 ? (int32_t)((int64_t)px * 1440 / dpi) : px;
}

int32_t vb6_Printer_Page(void) { return g_printerPage; }

static void vb6_Printer_EnterUserScale(void) {
    if (g_printerScaleMode == 0) return;
    g_printerScaleLeft = 0.0;
    g_printerScaleTop = 0.0;
    g_printerScaleWidth = (double)vb6_Printer_PaperTwips(0);
    g_printerScaleHeight = (double)vb6_Printer_PaperTwips(1);
    g_printerScaleMode = 0;
}

void vb6_Printer_SetScaleMode(int32_t mode) {
    if (mode < 0 || mode > 7) return;
    if (mode == 0) {
        vb6_Printer_EnterUserScale();
        return;
    }
    g_printerScaleMode = mode;
    g_printerScaleLeft = 0.0;
    g_printerScaleTop = 0.0;
    g_printerScaleWidth = 0.0;
    g_printerScaleHeight = 0.0;
}

float vb6_Printer_ScaleLeft(void) {
    return (float)(g_printerScaleMode == 0 ? g_printerScaleLeft : 0.0);
}
float vb6_Printer_ScaleTop(void) {
    return (float)(g_printerScaleMode == 0 ? g_printerScaleTop : 0.0);
}
float vb6_Printer_ScaleWidth(void) {
    if (g_printerScaleMode == 0) return (float)g_printerScaleWidth;
    int32_t w = vb6_Printer_PaperTwips(0);
    return (float)(w ? vb6_ScaleUnitX((double)w, 1, g_printerScaleMode) : 0.0);
}
float vb6_Printer_ScaleHeight(void) {
    if (g_printerScaleMode == 0) return (float)g_printerScaleHeight;
    int32_t h = vb6_Printer_PaperTwips(1);
    return (float)(h ? vb6_ScaleUnitY((double)h, 1, g_printerScaleMode) : 0.0);
}
void vb6_Printer_SetScaleLeft(double v) { vb6_Printer_EnterUserScale(); g_printerScaleLeft = v; }
void vb6_Printer_SetScaleTop(double v) { vb6_Printer_EnterUserScale(); g_printerScaleTop = v; }
void vb6_Printer_SetScaleWidth(double v) { vb6_Printer_EnterUserScale(); g_printerScaleWidth = v; }
void vb6_Printer_SetScaleHeight(double v) { vb6_Printer_EnterUserScale(); g_printerScaleHeight = v; }

void vb6_Printer_ApplyScale(int32_t hasXY, double x1, double y1, double x2, double y2) {
    if (!hasXY) {
        g_printerScaleMode = 1;
        g_printerScaleLeft = 0.0;
        g_printerScaleTop = 0.0;
        g_printerScaleWidth = 0.0;
        g_printerScaleHeight = 0.0;
        return;
    }
    g_printerScaleLeft = x1;
    g_printerScaleTop = y1;
    g_printerScaleWidth = x2 - x1;
    g_printerScaleHeight = y2 - y1;
    g_printerScaleMode = 0;
}

/* Read-only TwipsPerPixelX/Y: derived from the printer DC DPI (96 fallback). */
static double vb6_Printer_TwipsPerPixel(int vert) {
    int owned = 0;
    HDC dc = g_printerDC;
    if (!dc) {
        dc = vb6_PrinterTempDC();
        if (dc) owned = 1;
    }
    int dpi = dc ? GetDeviceCaps(dc, vert ? LOGPIXELSY : LOGPIXELSX) : 0;
    if (owned) DeleteDC(dc);
    if (dpi <= 0) dpi = 96;
    return 1440.0 / (double)dpi;
}
float vb6_Printer_TwipsPerPixelX(void) { return (float)vb6_Printer_TwipsPerPixel(0); }
float vb6_Printer_TwipsPerPixelY(void) { return (float)vb6_Printer_TwipsPerPixel(1); }

/* Read-only FontCount / Fonts(index): b998 - font-family enumeration is cached
   PER DEVICE (not process-wide). Printers(i) slots and the default Printer may
   point at different drivers, so the first queried device must never decide the
   font list for all slots. Key = resolved device name of the active slot. */
#define VB6_MAX_PRINTER_FONTS 512
#define VB6_MAX_FONT_CACHES   32
typedef struct vb6_PrinterFontCache {
    wchar_t dev[256];
    BSTR names[VB6_MAX_PRINTER_FONTS];
    int32_t count;              /* -1 = unused slot */
} vb6_PrinterFontCache;
static vb6_PrinterFontCache g_printerFontCaches[VB6_MAX_FONT_CACHES];
static vb6_PrinterFontCache* g_printerFontEnumTarget = NULL;

static void vb6_PrinterFontCacheFree(vb6_PrinterFontCache* c) {
    if (!c) return;
    for (int32_t i = 0; i < c->count; i++) {
        if (c->names[i]) { SysFreeString(c->names[i]); c->names[i] = NULL; }
    }
    c->count = -1;
    c->dev[0] = 0;
}

static int CALLBACK vb6_PrinterFontEnumProc(const LOGFONTW* lf, const TEXTMETRICW* tm,
                                            DWORD type, LPARAM lp) {
    (void)tm; (void)type; (void)lp;
    vb6_PrinterFontCache* c = g_printerFontEnumTarget;
    if (!c || !lf || !lf->lfFaceName[0]) return 1;
    if (lf->lfFaceName[0] == L'@') return 1;
    for (int32_t i = 0; i < c->count; i++) {
        if (c->names[i] && _wcsicmp(c->names[i], lf->lfFaceName) == 0) return 1;
    }
    if (c->count < VB6_MAX_PRINTER_FONTS) {
        c->names[c->count++] = SysAllocString(lf->lfFaceName);
    }
    return 1;
}

static int g_printerFontCachesInited = 0;
static int g_printerFontCacheHit = 0;
static vb6_PrinterFontCache* vb6_PrinterFontsEnsure(const wchar_t* dev) {
    if (!g_printerFontCachesInited) {
        g_printerFontCachesInited = 1;
        for (int i = 0; i < VB6_MAX_FONT_CACHES; i++) g_printerFontCaches[i].count = -1;
    }
    const wchar_t* key = dev ? dev : L"";
    g_printerFontCacheHit = 0;
    for (int i = 0; i < VB6_MAX_FONT_CACHES; i++) {
        if (g_printerFontCaches[i].count >= 0
            && _wcsicmp(g_printerFontCaches[i].dev, key) == 0) {
            g_printerFontCacheHit = 1;
            return &g_printerFontCaches[i];
        }
    }
    /* Take a free slot, else recycle the last entry. */
    vb6_PrinterFontCache* c = NULL;
    for (int i = 0; i < VB6_MAX_FONT_CACHES; i++) {
        if (g_printerFontCaches[i].count < 0) { c = &g_printerFontCaches[i]; break; }
    }
    if (!c) { c = &g_printerFontCaches[VB6_MAX_FONT_CACHES - 1]; vb6_PrinterFontCacheFree(c); }
    wcsncpy(c->dev, key, 255);
    c->dev[255] = 0;
    c->count = 0;
    HDC dc = g_printerDC;
    int owned = 0;
    if (!dc) {
        dc = vb6_PrinterTempDC();
        if (dc) owned = 1;
    }
    if (dc) {
        LOGFONTW lf;
        memset(&lf, 0, sizeof(lf));
        lf.lfCharSet = DEFAULT_CHARSET;
        g_printerFontEnumTarget = c;
        EnumFontFamiliesExW(dc, &lf, vb6_PrinterFontEnumProc, 0, 0);
        g_printerFontEnumTarget = NULL;
        if (owned) DeleteDC(dc);
    }
    return c;
}

static vb6_PrinterFontCache* vb6_PrinterFontsForCur(void) {
    BSTR dev = NULL, port = NULL;
    unsigned keyHash = 0;
    vb6_PrinterResolveDevice(&dev, &port);
    const wchar_t* key = dev ? (const wchar_t*)dev : L"";
    for (const wchar_t* p = key; *p; p++) keyHash = keyHash * 131u + (unsigned)*p;
    vb6_PrinterFontCache* c = vb6_PrinterFontsEnsure(key);
    if (getenv("C3_FONT_TRACE"))
        printf("[C3_FONT] keyHash=%u count=%d reused=%d\n",
               keyHash, (int)c->count, g_printerFontCacheHit);
    if (dev) SysFreeString(dev);
    if (port) SysFreeString(port);
    return c;
}
int32_t vb6_Printer_FontCount(void) { return vb6_PrinterFontsForCur()->count; }
BSTR vb6_Printer_Fonts(int32_t index) {
    vb6_PrinterFontCache* c = vb6_PrinterFontsForCur();
    if (index < 0 || index >= c->count) return SysAllocString(L"");
    return SysAllocString(c->names[index] ? c->names[index] : L"");
}

/* Read-only DriverName: from the cached EnumPrintersW DRIVER_INFO_2 table. */
static BSTR vb6_PrinterDriverAt(int32_t index) {
    if (index < 0) {
        BSTR def = vb6_PrinterDefaultName();
        BSTR res = NULL;
        if (def) {
            vb6_PrinterListEnsure();
            for (int32_t i = 0; i < g_printerListCount; i++) {
                if (g_printerList[i].device && _wcsicmp(g_printerList[i].device, def) == 0) {
                    res = SysAllocString(g_printerList[i].driver ? g_printerList[i].driver : L"");
                    break;
                }
            }
            SysFreeString(def);
        }
        return res ? res : SysAllocString(L"");
    }
    vb6_PrinterListEnsure();
    if (index >= 0 && index < g_printerListCount)
        return SysAllocString(g_printerList[index].driver ? g_printerList[index].driver : L"");
    return SysAllocString(L"");
}
BSTR vb6_Printer_DriverName(void) { return vb6_PrinterDriverAt(-1); }

/* Printer.Font: a real StdFont pseudo-object shared with the Font* scalar shortcuts. */
extern void* vb6_UC_NewFont(void);
extern void  vb6_UC_FontAssign(void* dst, void* src);
extern int32_t vb6_UC_IsFont(const void* p);
extern vb6_ComIface_Font* vb6_uc_fontOf(void* p);

static vb6_ComIface_Font* vb6_Printer_FontState(void) {
    if (!g_printerFont) g_printerFont = (vb6_ComIface_Font*)vb6_UC_NewFont();
    return g_printerFont;
}
void* vb6_Printer_FontObj(void) { return (void*)vb6_Printer_FontState(); }
void vb6_Printer_SetFontObj(void* font) {
    if (!font || !vb6_UC_IsFont(font)) return;
    vb6_ComIface_Font* dst = vb6_Printer_FontState();
    if (dst) vb6_UC_FontAssign(dst, font);
}
BSTR vb6_Printer_FontName(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState();
    return SysAllocString(f && f->Name ? f->Name : L"");
}
void vb6_Printer_SetFontName(BSTR name) {
    vb6_ComIface_Font* f = vb6_Printer_FontState();
    if (!f || !name) return;
    BSTR cp = SysAllocString(name);
    if (f->Name) SysFreeString(f->Name);
    f->Name = cp;
}
float vb6_Printer_FontSize(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState();
    return f ? (float)f->Size : 0.0f;
}
void vb6_Printer_SetFontSize(double size) {
    vb6_ComIface_Font* f = vb6_Printer_FontState();
    if (f) f->Size = (float)size;
}
static void vb6_Printer_SetFontFlag(int which, int32_t on) {
    vb6_ComIface_Font* f = vb6_Printer_FontState();
    if (!f) return;
    int16_t v = on ? 1 : 0;
    switch (which) {
    case 0: f->Bold = v; f->Weight = v ? 700 : 400; break;
    case 1: f->Italic = v; break;
    case 2: f->Strikethrough = v; break;
    case 3: f->Underline = v; break;
    default: break;
    }
}
int32_t vb6_Printer_FontBold(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState(); return f && f->Bold ? -1 : 0;
}
void vb6_Printer_SetFontBold(int32_t on) { vb6_Printer_SetFontFlag(0, on); }
int32_t vb6_Printer_FontItalic(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState(); return f && f->Italic ? -1 : 0;
}
void vb6_Printer_SetFontItalic(int32_t on) { vb6_Printer_SetFontFlag(1, on); }
int32_t vb6_Printer_FontStrikethru(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState(); return f && f->Strikethrough ? -1 : 0;
}
void vb6_Printer_SetFontStrikethru(int32_t on) { vb6_Printer_SetFontFlag(2, on); }
int32_t vb6_Printer_FontUnderline(void) {
    vb6_ComIface_Font* f = vb6_Printer_FontState(); return f && f->Underline ? -1 : 0;
}
void vb6_Printer_SetFontUnderline(int32_t on) { vb6_Printer_SetFontFlag(3, on); }
int32_t vb6_Printer_FontTransparent(void) { return g_printerFontTransparent; }
void vb6_Printer_SetFontTransparent(int32_t on) { g_printerFontTransparent = on ? -1 : 0; }

/* HFONT derived from Printer.Font state; NULL until a Font property is touched
   (keeps the pre-b996 default DC font path untouched for existing callers). */
static HFONT vb6_Printer_FontHFont(HDC dc) {
    vb6_ComIface_Font* f = g_printerFont;
    if (!f) return NULL;
    int dpiY = dc ? GetDeviceCaps(dc, LOGPIXELSY) : 96;
    if (dpiY <= 0) dpiY = 96;
    LOGFONTW lf;
    memset(&lf, 0, sizeof(lf));
    lf.lfHeight = -(int)(f->Size * (double)dpiY / 72.0 + 0.5);
    lf.lfWeight = f->Bold ? 700 : (f->Weight ? f->Weight : 400);
    lf.lfItalic = f->Italic ? 1 : 0;
    lf.lfUnderline = f->Underline ? 1 : 0;
    lf.lfStrikeOut = f->Strikethrough ? 1 : 0;
    lf.lfCharSet = (BYTE)(f->Charset ? f->Charset : DEFAULT_CHARSET);
    wcsncpy(lf.lfFaceName, f->Name ? f->Name : L"MS Sans Serif", LF_FACESIZE - 1);
    return CreateFontIndirectW(&lf);
}

/* b997: HFONT handle helper shared with vb6forms_draw.c (Line/Circle/PSet) and
   PaintPicture so Printer.Font also applies to the non-text drawing paths. */
void* vb6_Printer_FontHandle(void* dc) {
    return (void*)vb6_Printer_FontHFont((HDC)dc);
}

/* b997: Printer drawing-state accessors (formerly statics in vb6forms_draw.c) —
   now stored per Printer slot so Printers(i) objects keep their own pen state. */
int32_t vb6_Printer_DrawGetCurrentX(void) { return vb6_PrinterCur()->drawX; }
int32_t vb6_Printer_DrawGetCurrentY(void) { return vb6_PrinterCur()->drawY; }
void    vb6_Printer_DrawSetCurrentX(int32_t x) { vb6_PrinterCur()->drawX = x; }
void    vb6_Printer_DrawSetCurrentY(int32_t y) { vb6_PrinterCur()->drawY = y; }
int32_t vb6_Printer_DrawGetForeColor(void) { return vb6_PrinterCur()->drawFg; }
void    vb6_Printer_DrawSetForeColor(int32_t c) { vb6_PrinterCur()->drawFg = c; }
int32_t vb6_Printer_DrawGetWidth(void) { return vb6_PrinterCur()->drawWidth; }
void    vb6_Printer_DrawSetWidth(int32_t w) { vb6_PrinterCur()->drawWidth = w < 1 ? 1 : w; }
int32_t vb6_Printer_DrawGetStyle(void) { return vb6_PrinterCur()->drawStyle; }
void    vb6_Printer_DrawSetStyle(int32_t v) { vb6_PrinterCur()->drawStyle = v; }
int32_t vb6_Printer_DrawGetFillStyle(void) { return vb6_PrinterCur()->fillStyle; }
void    vb6_Printer_DrawSetFillStyle(int32_t v) {
    vb6_PrinterCur()->fillStyle = v;
    vb6_PrinterCur()->fillExplicit = 1;
}
int32_t vb6_Printer_DrawGetFillColor(void) { return vb6_PrinterCur()->fillColor; }
void    vb6_Printer_DrawSetFillColor(int32_t v) {
    vb6_PrinterCur()->fillColor = v;
    vb6_PrinterCur()->fillExplicit = 1;
}
/* b997: whether FillStyle/FillColor were ever set; untouched Printer keeps the
   legacy FillColor-unset brush (Line BF fills with the line colour, Circle hollow). */
int32_t vb6_Printer_GetFillExplicit(void) { return vb6_PrinterCur()->fillExplicit; }
int32_t vb6_Printer_DrawGetMode(void) { return vb6_PrinterCur()->drawMode; }
void    vb6_Printer_DrawSetMode(int32_t v) { vb6_PrinterCur()->drawMode = v; }

/* Printer setup properties (stored state + b997 DEVMODE dirty bits / Zoom / TrackDefault). */
int32_t vb6_Printer_Orientation(void) { return g_printerOrientation; }
void vb6_Printer_SetOrientation(int32_t v) {
    if (v == 1 || v == 2) { g_printerOrientation = v; vb6_PrinterCur()->setupSet |= DP_SETUP_ORIENT; }
}
int32_t vb6_Printer_PaperSize(void) { return g_printerPaperSize; }
void vb6_Printer_SetPaperSize(int32_t v) {
    if (v > 0) { g_printerPaperSize = v; vb6_PrinterCur()->setupSet |= DP_SETUP_PAPER; }
}
int32_t vb6_Printer_Zoom(void) { return g_printerZoom; }
void vb6_Printer_SetZoom(int32_t v) {
    g_printerZoom = v;
    if (g_printerStarted && g_printerDC) vb6_PrinterApplyZoom(g_printerDC);
    else vb6_PrinterCur()->zoomApplied = 0;
}
int32_t vb6_Printer_PaperBin(void) { return g_printerPaperBin; }
void vb6_Printer_SetPaperBin(int32_t v) {
    g_printerPaperBin = v;
    if (v > 0) vb6_PrinterCur()->setupSet |= DP_SETUP_BIN;
    else vb6_PrinterCur()->setupSet &= ~DP_SETUP_BIN;
}
int32_t vb6_Printer_ColorMode(void) { return g_printerColorMode; }
void vb6_Printer_SetColorMode(int32_t v) {
    if (v == 1 || v == 2) { g_printerColorMode = v; vb6_PrinterCur()->setupSet |= DP_SETUP_COLOR; }
}
int32_t vb6_Printer_Duplex(void) { return g_printerDuplex; }
void vb6_Printer_SetDuplex(int32_t v) {
    g_printerDuplex = v;
    if (v >= 1 && v <= 3) vb6_PrinterCur()->setupSet |= DP_SETUP_DUPLEX;
    else vb6_PrinterCur()->setupSet &= ~DP_SETUP_DUPLEX;
}
int32_t vb6_Printer_TrackDefault(void) { return g_printerTrackDefault; }
void vb6_Printer_SetTrackDefault(int32_t v) {
    vb6_PrinterState* s = vb6_PrinterCur();
    s->trackDefault = v ? -1 : 0;
    if (v && s->pinnedDevice) { SysFreeString(s->pinnedDevice); s->pinnedDevice = NULL; }
}
int32_t vb6_Printer_RightToLeft(void) { return g_printerRightToLeft; }
void vb6_Printer_SetRightToLeft(int32_t v) { g_printerRightToLeft = v ? -1 : 0; }


// ============================================================
// P18-C: Forms 集合
// ============================================================
#define VB6_MAX_FORMS 64
static HWND g_formList[VB6_MAX_FORMS] = {0};
static int g_formCount = 0;
static int g_msgLoopDepth = 0;   // Fix 188: 正在运行的消息循环层数 (含模态嵌套)
/* C30-9 实测 (江西省医保药品查询系统 frmlogin.frm:191-192):
 *   `Unload Me` 紧跟 `Main.Show` —— VB6 里这仍是干净的登录转场，我们却退出码 0 直接消失。
 * 原因: 卸载当时 g_formCount 真归零 (Main 还没 Show 出来)，旧的 PostQuitMessage(0) 把一条
 * WM_QUIT 投进了队列且**不会撤销**: 同一事件里随后的 Main.Show 把主窗体建好 (trace 里
 * 能看到 parent=VB6_Form_Main 的控件在设属性)，主泵一转到 GetMessage 就吞下那条 quit 收工。
 * VB6 的判据是「**泵空闲时**一个窗体都不剩」⇒ 这里改成挂起意头: Unregister 只置位，
 * Register 一有窗体就撤销，泵顶每次重新问。 */
static int g_formQuitPending = 0;

void vb6_Forms_LoopDepth(int delta) { g_msgLoopDepth += delta; }  // Fix 188

/* 主泵每轮先问这一句。**只置位不投 quit** 就是为了给同一个事件里后发生的
 * `Main.Show` 留撤销机会 (Register 一有窗体就清)。
 * 不要求 g_formCount==0: Fix 144 那一支 (启动窗体 WM_DESTROY 请求退出) 的语义
 * 本来就不看还剩几个窗体 (关闭启动窗体 = 程序结束)，只是改成延迟判。 */
int vb6_Forms_QuitPending(void) { return g_formQuitPending; }

/* 生成码 (cgen_form_wndproc_dispatch.inc 的 Fix 144) 在启动窗体 WM_DESTROY 里
 * 调这一枚代替旧的 PostQuitMessage(0)。区别只在于：这条意头**还能被撤销**。 */
void vb6_Forms_RequestQuit(void) {
    /* 账 #305 第四百三刀: 启动窗体销毁 ≠ 程序结束 —— VB6 真实语义是「一个窗体都不剩才退」。
     * 旧写法无条件置 quit, 于是「先 Show 子窗体再 Unload Me」的转场 (McListBox.ctl cmdDone:
     * frmListBox.Show 后 Unload Me) 会在子窗体已可见 (g_formCount 仍 >0) 时被误判退出。
     * WM_DESTROY 里 vb6_Forms_Unregister 已先一步把本窗体摘出列表, 故此处 g_formCount 反映
     * 「除本窗体外还剩几个」。只在 0 时置 quit, 与 Unregister 的 g_formCount==0 同一口径。
     * C30-9 的「Unload Me 紧跟 Main.Show」仍成立: 那支里 Unload 时 g_formCount 已 0 → 置位,
     * 随后 Show 的 Register 清掉; 本改动只挡住「还有别的窗体活着」这一误退。 */
    if (g_formCount == 0) g_formQuitPending = 1;
}

void vb6_Forms_Register(void* hwnd_, const char* name) {
    if (g_formCount < VB6_MAX_FORMS) { g_formList[g_formCount++] = (HWND)hwnd_; }
    g_formQuitPending = 0;   /* C30-9: 又有一枚窗体在 => 撤销上一发卸载挂起的退出意头 */
    /* Fix 112: 窗体 HWND 也是宿主对象 (Me.ScaleWidth / Me.Controls / Me.hwnd)
       账 #257: 名字一并交进去 —— 以前这里恒传 NULL，于是窗体自己的 `.Name` 两条读法
       都答空串，排版器那句 `If oCtrl.Container.Name = oForm.Name` 靠「空 = 空」真空通过。 */
    /* 账 #305 第三百四十三刀 (二): typeName 传**窗体本名** (frmDocument 等) ——
     * VB6 的 TypeName(窗体实例) 答的是类名, 不是 "Form"; GUISample 的
     * `TypeName(ActiveForm) = "frmDocument"` 判据靠它。 */
    vb6_HostObj_Register(hwnd_, name, name && *name ? name : "Form", 1, -1);
}
void vb6_Forms_Unregister(void* hwnd_) {
    HWND hwnd = (HWND)hwnd_;
    /* 第三百六十三刀: 窗体 WM_DESTROY 这一站回收整棵树的控件字体（子窗口此时还没灭）。
       放在摘列表**之前**且不依赖命中列表: 非启动窗体 / 未登记的窗口也要收。 */
    vb6_ControlFontsReleaseTree(hwnd_);
    for (int i = 0; i < g_formCount; i++) {
        if (g_formList[i] == hwnd) {
            g_formList[i] = g_formList[--g_formCount];
            g_formList[g_formCount] = NULL;
            // Fix 188: VB6 语义是"最后一个窗体卸载 ⇒ 程序结束"。后端 Fix 144 只在
            // **启动窗体**的 WM_DESTROY 里发 PostQuitMessage, 而 `Startup = Sub Main`
            // 的工程没有启动窗体 ⇒ 没人投递 WM_QUIT, 关窗后 GetMessage 永久阻塞,
            // 进程带着存活线程驻留 (VBFlexGridDemo 实测: 窗口已销毁但 20s 后仍 6 线程)。
            // C30-9: 这里**不再**当场 PostQuitMessage —— 那条 quit 撤不回来, 于是
            // `Unload Me` / `Main.Show` 这种同一事件里的转场会被判死 (实测退出码 0)。
            // 改成置位, 由主泵顶部 vb6_Forms_QuitPending() 判; Register 一有窗体就清。
            // `g_msgLoopDepth > 0` 那道闸照旧保留: 泵没在跑时置位无人消费, 反而是
            // Sub Main 里 `Load x: Unload x:` 之后才 Show 的工程会被自己的历史意头判死。
            if (g_formCount == 0 && g_msgLoopDepth > 0) g_formQuitPending = 1;
            return;
        }
    }
}

int32_t vb6_Forms_Count(void) { return g_formCount; }
void* vb6_Forms_Item(int32_t index) {
    if (index >= 0 && index < g_formCount) return (void*)g_formList[index];
    return NULL;
}

/* Fix 146: 当前活动窗体 (VB6 Screen.ActiveForm 语义).
 * 用途: 给 Show 出来的子窗体指定 Owner. Owner 为 NULL 时模态窗体无法禁用
 * 调用者 — 主窗体仍可点击, 于是能在模态循环中重入打开第二个模态窗体
 * (实测: 在 preset themes 模态窗打开时再点子窗体按钮 → 嵌套创建 → 崩溃). */
void* vb6_Forms_GetActive(void) {
    for (int i = g_formCount - 1; i >= 0; i--) {
        if (g_formList[i] && IsWindow(g_formList[i]) && IsWindowVisible(g_formList[i]))
            return (void*)g_formList[i];
    }
    if (g_formCount > 0) return (void*)g_formList[g_formCount - 1];
    return NULL;
}


// ============================================================
// b992: VB.Global 的 Screen / Printer / Forms / Printers 晚绑定对象
//   b990 的 VB.Global (vbglobal_Invoke) 对这四个成员返回 Empty: 静态 `Screen.Width`
//   走编译期折叠, 而 `Dim g As VB.Global: g.Screen.Width` / `Set x = g.Printer`
//   这类晚绑定拿不到对象。这里给四者各建一枚 IDispatch 单例 (名字表 + Invoke,
//   GetTypeInfoCount=0), 成员转发到本文件既有具名出口 (vb6_Screen_* / vb6_Printer_* /
//   vb6_Forms_* / vb6_Printers_*); 指针/句柄 (ActiveControl/ActiveForm/hDC) 按
//   x64 VT_I8 / x86 VT_I4 回值, 不截 32 位。单例引用计数只记不释放 (与 App/Clipboard 同款)。
// ============================================================
typedef HRESULT (*vb6_NamedDispInvokeFn)(void* self, DISPID id, WORD wFlags,
                                         DISPPARAMS* pdp, VARIANT* pVarResult);
/* b993: _NewEnum (DISPID -4) 可选回调; 往 pVarResult 写 VT_UNKNOWN 的 IEnumVARIANT (refCount=1) */
typedef HRESULT (*vb6_NamedDispNewEnumFn)(void* self, VARIANT* pVarResult);

typedef struct vb6_NamedDisp {
    const IDispatchVtbl* lpVtbl;
    LONG ref;
    const wchar_t* const* names;   /* names[0] unused; names[1..nameCount-1] => DISPID 1.. */
    int nameCount;
    DISPID defaultDispId;          /* DISPID_VALUE -> this DISPID; DISPID_UNKNOWN = none */
    vb6_NamedDispInvokeFn invoke;
    vb6_NamedDispNewEnumFn newEnum; /* b993: NULL = 不支持 _NewEnum */
} vb6_NamedDisp;

/* b994: Printer 晚绑定对象带索引: -1 = 默认 Printer 单例, >=0 = Printers(i) 元素
   (g_printerPool). base 必须首字段 —— vb6_namedDisp_Invoke 传的 self 即 &base. */
typedef struct vb6_PrinterDisp {
    vb6_NamedDisp base;
    int32_t index;
} vb6_PrinterDisp;

static HRESULT STDMETHODCALLTYPE vb6_namedDisp_QueryInterface(IDispatch* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vb6_namedDisp_AddRef(IDispatch* self) {
    return (ULONG)InterlockedIncrement(&((vb6_NamedDisp*)self)->ref);
}
static ULONG STDMETHODCALLTYPE vb6_namedDisp_Release(IDispatch* self) {
    vb6_NamedDisp* o = (vb6_NamedDisp*)self;
    LONG n = InterlockedDecrement(&o->ref);
    if (n < 1) { o->ref = 1; n = 1; }   /* 静态单例：永不撤销 */
    return (ULONG)(n - 1);
}
static HRESULT STDMETHODCALLTYPE vb6_namedDisp_GetTypeInfoCount(IDispatch* self, UINT* pctinfo) {
    (void)self;
    if (pctinfo) *pctinfo = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vb6_namedDisp_GetTypeInfo(IDispatch* self, UINT iTInfo,
                                                           LCID lcid, ITypeInfo** ppTInfo) {
    (void)self; (void)iTInfo; (void)lcid;
    if (ppTInfo) *ppTInfo = NULL;
    return E_NOTIMPL;
}
static HRESULT STDMETHODCALLTYPE vb6_namedDisp_GetIDsOfNames(IDispatch* self, REFIID riid,
                                                             LPOLESTR* rgszNames, UINT cNames,
                                                             LCID lcid, DISPID* rgDispId) {
    vb6_NamedDisp* o = (vb6_NamedDisp*)self;
    (void)riid; (void)lcid;
    if (!rgszNames || !rgDispId) return E_POINTER;
    for (UINT i = 0; i < cNames; i++) {
        rgDispId[i] = DISPID_UNKNOWN;
        if (!rgszNames[i]) continue;
        /* b993: _NewEnum 必须答 OLE 固定 DISPID -4 (vb6_ForEach_Init 硬发 -4 调 Invoke) */
        if (o->newEnum && _wcsicmp(rgszNames[i], L"_NewEnum") == 0) {
            rgDispId[i] = (DISPID)-4;
            continue;
        }
        for (int d = 1; d < o->nameCount; d++) {
            if (_wcsicmp(rgszNames[i], o->names[d]) == 0) { rgDispId[i] = (DISPID)d; break; }
        }
    }
    return (rgDispId[0] == DISPID_UNKNOWN) ? DISP_E_UNKNOWNNAME : S_OK;
}
static HRESULT STDMETHODCALLTYPE vb6_namedDisp_Invoke(IDispatch* self, DISPID dispIdMember,
                                                      REFIID riid, LCID lcid, WORD wFlags,
                                                      DISPPARAMS* pdp, VARIANT* pVarResult,
                                                      EXCEPINFO* pexcep, UINT* puArgErr) {
    vb6_NamedDisp* o = (vb6_NamedDisp*)self;
    (void)riid; (void)lcid; (void)pexcep; (void)puArgErr;
    if (pVarResult) VariantInit(pVarResult);
    if (!(wFlags & (DISPATCH_METHOD | DISPATCH_PROPERTYGET
                    | DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)))
        return DISP_E_MEMBERNOTFOUND;
    if (dispIdMember == DISPID_VALUE && o->defaultDispId != DISPID_UNKNOWN)
        dispIdMember = o->defaultDispId;
    if (dispIdMember == (DISPID)-4 && o->newEnum)
        return o->newEnum(o, pVarResult);
    if (dispIdMember < 1 || dispIdMember >= o->nameCount) return DISP_E_MEMBERNOTFOUND;
    return o->invoke(o, dispIdMember, wFlags, pdp, pVarResult);
}
static const IDispatchVtbl g_vb6NamedDispVtbl = {
    vb6_namedDisp_QueryInterface,
    vb6_namedDisp_AddRef,
    vb6_namedDisp_Release,
    vb6_namedDisp_GetTypeInfoCount,
    vb6_namedDisp_GetTypeInfo,
    vb6_namedDisp_GetIDsOfNames,
    vb6_namedDisp_Invoke
};

/* 实参取用: COM 约定 rgvarg 逆序, fromFirst=0 是首个形参 */
static const VARIANT* vb6_ndArg(DISPPARAMS* pdp, UINT fromFirst) {
    if (!pdp || !pdp->rgvarg || pdp->cArgs <= fromFirst) return NULL;
    return &pdp->rgvarg[pdp->cArgs - 1 - fromFirst];
}
static int32_t vb6_ndIsPut(WORD wFlags) {
    return (wFlags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) != 0;
}
static int32_t vb6_ndLong(const VARIANT* v) {
    if (!v) return 0;
    return vb6_VariantToLong(*(const vb6_VARIANT*)v);
}
static double vb6_ndDouble(const VARIANT* v) {
    if (!v) return 0.0;
    return vb6_VariantToDouble(*(const vb6_VARIANT*)v);
}
/* b994: 可选实参缺省判定 (调用方省略 / VT_ERROR(ParamNotfound) / VT_EMPTY 都算缺省) */
static int32_t vb6_ndPresent(const VARIANT* v) {
    return v && v->vt != VT_ERROR && v->vt != VT_EMPTY;
}
static void* vb6_ndObj(const VARIANT* v) {
    if (!v) return NULL;
    return vb6_VariantToObjectVal(*(const vb6_VARIANT*)v);
}
static void vb6_ndSetI4(VARIANT* out, int32_t v) {
    if (out) { out->vt = VT_I4; out->lVal = (LONG)v; }
}
/* b995: R4 (Single) result for TextWidth/TextHeight/ScaleX/ScaleY (typelib return R4) */
static void vb6_ndSetR4(VARIANT* out, double v) {
    if (out) { out->vt = VT_R4; out->fltVal = (float)v; }
}
static void vb6_ndSetBool(VARIANT* out, int v) {
    if (out) { out->vt = VT_BOOL; out->boolVal = v ? VARIANT_TRUE : VARIANT_FALSE; }
}
static void vb6_ndSetPtr(VARIANT* out, void* p) {
    if (!out) return;
#if defined(_WIN64) || defined(__x86_64__)
    out->vt = VT_I8; out->llVal = (LONGLONG)(intptr_t)p;
#else
    out->vt = VT_I4; out->lVal = (LONG)(intptr_t)p;
#endif
}
static void vb6_ndSetBstr(VARIANT* out, BSTR s) {
    if (!out) { if (s) SysFreeString(s); return; }
    out->vt = VT_BSTR; out->bstrVal = s;
}
static void vb6_ndSetObj(VARIANT* out, void* obj) {
    if (!out) return;
    { vb6_VARIANT v = vb6_VariantObject(obj); memcpy(out, &v, sizeof(v)); }
}
/* 宿主窗口 (窗体/控件 HWND) 包装器: vb6_UC_WrapHostObject 交出的初始引用直接归
   收到槽的那一头 (与 For Each 枚举同款), 不再 AddRef —— 否则 VariantClear 只退到 1,
   包装器永不释放。空 HWND => Nothing (VT_DISPATCH NULL)。 */
/* vb6_UC_WrapHostObject lives in vb6forms_uc_internal.h; declare it here so the call
   does not hit implicit-int (would truncate the 64-bit wrapper pointer to 32 bits). */
void* vb6_UC_WrapHostObject(void* obj);
static void vb6_ndSetHostObj(VARIANT* out, void* hwnd) {
    if (!out) return;
    if (!hwnd) { out->vt = VT_DISPATCH; out->pdispVal = NULL; return; }
    { void* wrap = vb6_UC_WrapHostObject(hwnd);
      out->vt = VT_DISPATCH;
      out->pdispVal = (IDispatch*)wrap; }
}
static BSTR vb6_ndArgBstr(const VARIANT* v, int* owned) {
    *owned = 0;
    if (!v) return NULL;
    if (v->vt == VT_BSTR) return v->bstrVal;
    *owned = 1;
    return vb6_VariantToString(*(const vb6_VARIANT*)v);
}

/* ---- Screen ---- */
#define ND_SCREEN_WIDTH           1
#define ND_SCREEN_HEIGHT          2
#define ND_SCREEN_MOUSEX          3
#define ND_SCREEN_MOUSEY          4
#define ND_SCREEN_TWIPSPERPIXELX  5
#define ND_SCREEN_TWIPSPERPIXELY  6
#define ND_SCREEN_ACTIVECONTROL   7
#define ND_SCREEN_ACTIVEFORM      8
#define ND_SCREEN_MOUSEPOINTER    9
#define ND_SCREEN_MOUSEICON      10

static const wchar_t* const kScreenDispNames[] = {
    L"", L"Width", L"Height", L"MouseX", L"MouseY",
    L"TwipsPerPixelX", L"TwipsPerPixelY", L"ActiveControl", L"ActiveForm",
    L"MousePointer", L"MouseIcon"
};

static HRESULT screenDispInvoke(void* self, DISPID id, WORD wFlags,
                                DISPPARAMS* pdp, VARIANT* out) {
    (void)self;
    if (vb6_ndIsPut(wFlags)) {
        const VARIANT* a = vb6_ndArg(pdp, 0);
        switch (id) {
        case ND_SCREEN_MOUSEPOINTER:
            vb6_Screen_SetMousePointer(vb6_ndLong(a));
            return S_OK;
        case ND_SCREEN_MOUSEICON:
            vb6_Screen_MouseIcon = vb6_ndObj(a);
            return S_OK;
        default:
            return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (id) {
    case ND_SCREEN_WIDTH:          vb6_ndSetI4(out, vb6_Screen_Width()); return S_OK;
    case ND_SCREEN_HEIGHT:         vb6_ndSetI4(out, vb6_Screen_Height()); return S_OK;
    case ND_SCREEN_MOUSEX:         vb6_ndSetI4(out, vb6_Screen_MouseX()); return S_OK;
    case ND_SCREEN_MOUSEY:         vb6_ndSetI4(out, vb6_Screen_MouseY()); return S_OK;
    case ND_SCREEN_TWIPSPERPIXELX: vb6_ndSetI4(out, vb6_Screen_TwipsPerPixelX()); return S_OK;
    case ND_SCREEN_TWIPSPERPIXELY: vb6_ndSetI4(out, vb6_Screen_TwipsPerPixelY()); return S_OK;
    /* ActiveControl / ActiveForm 在 VB6 是对象: 有窗口时交宿主包装, 无窗口交 Nothing */
    case ND_SCREEN_ACTIVECONTROL:  vb6_ndSetHostObj(out, vb6_Screen_ActiveControl()); return S_OK;
    case ND_SCREEN_ACTIVEFORM:     vb6_ndSetHostObj(out, vb6_Screen_ActiveForm()); return S_OK;
    case ND_SCREEN_MOUSEPOINTER:   vb6_ndSetI4(out, vb6_Screen_MousePointer()); return S_OK;
    case ND_SCREEN_MOUSEICON:      vb6_ndSetObj(out, vb6_Screen_MouseIcon); return S_OK;
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

static vb6_NamedDisp g_screenDisp = {
    NULL, 1, kScreenDispNames,
    (int)(sizeof(kScreenDispNames) / sizeof(kScreenDispNames[0])),
    DISPID_UNKNOWN, screenDispInvoke, NULL
};
void* vb6_Screen_Dispatch(void) {
    if (!g_screenDisp.lpVtbl) g_screenDisp.lpVtbl = &g_vb6NamedDispVtbl;
    return (void*)&g_screenDisp;
}

/* ---- Printer ---- */
#define ND_PRINTER_PRINT        1
#define ND_PRINTER_ENDDOC       2
#define ND_PRINTER_NEWPAGE      3
#define ND_PRINTER_WIDTH        4
#define ND_PRINTER_HEIGHT       5
#define ND_PRINTER_CURRENTX     6
#define ND_PRINTER_CURRENTY     7
#define ND_PRINTER_HDC          8
#define ND_PRINTER_DEVICENAME   9
#define ND_PRINTER_PORT        10
#define ND_PRINTER_COPIES      11
#define ND_PRINTER_PRINTQUALITY 12
#define ND_PRINTER_SCALEMODE   13
#define ND_PRINTER_DRAWWIDTH   14
#define ND_PRINTER_FORECOLOR   15
/* b994: late-bound drawing methods (static Printer.PSet etc. already go through the
   canvas table; o As Object / VB.Global.Printer now reach them through Invoke). */
#define ND_PRINTER_PSET        16
#define ND_PRINTER_LINE        17
#define ND_PRINTER_CIRCLE      18
#define ND_PRINTER_POINT       19
#define ND_PRINTER_CLS         20
/* b995: remaining _Printer optional members in late-bound Invoke */
#define ND_PRINTER_KILLDOC     21
#define ND_PRINTER_PAINT       22
#define ND_PRINTER_SCALEX      23
#define ND_PRINTER_SCALEY      24
#define ND_PRINTER_TEXTW       25
#define ND_PRINTER_TEXTH       26
/* b996: remaining _Printer properties + Scale custom coordinate system */
#define ND_PRINTER_PAGE        27
#define ND_PRINTER_FONTCOUNT   28
#define ND_PRINTER_FONTS       29
#define ND_PRINTER_TWIPSPX     30
#define ND_PRINTER_TWIPSPY     31
#define ND_PRINTER_DRIVERNAME  32
#define ND_PRINTER_FONTNAME    33
#define ND_PRINTER_FONTSIZE    34
#define ND_PRINTER_FONTBOLD    35
#define ND_PRINTER_FONTITALIC  36
#define ND_PRINTER_FONTSTRIKE  37
#define ND_PRINTER_FONTUNDER   38
#define ND_PRINTER_FONTTRANS   39
#define ND_PRINTER_SCALELEFT   40
#define ND_PRINTER_SCALETOP    41
#define ND_PRINTER_SCALEWIDTH  42
#define ND_PRINTER_SCALEHEIGHT 43
#define ND_PRINTER_DRAWSTYLE   44
#define ND_PRINTER_FILLSTYLE   45
#define ND_PRINTER_FILLCOLOR   46
#define ND_PRINTER_DRAWMODE    47
#define ND_PRINTER_ORIENTATION 48
#define ND_PRINTER_PAPERSIZE   49
#define ND_PRINTER_ZOOM        50
#define ND_PRINTER_PAPERBIN    51
#define ND_PRINTER_COLORMODE   52
#define ND_PRINTER_DUPLEX      53
#define ND_PRINTER_TRACKDEFAULT 54
#define ND_PRINTER_FONT        55
#define ND_PRINTER_RIGHTTOLEFT 56
#define ND_PRINTER_SCALE_M     57

static const wchar_t* const kPrinterDispNames[] = {
    L"", L"Print", L"EndDoc", L"NewPage", L"Width", L"Height",
    L"CurrentX", L"CurrentY", L"hDC", L"DeviceName", L"Port",
    L"Copies", L"PrintQuality", L"ScaleMode", L"DrawWidth", L"ForeColor",
    L"PSet", L"Line", L"Circle", L"Point", L"Cls",
    L"KillDoc", L"PaintPicture", L"ScaleX", L"ScaleY", L"TextWidth", L"TextHeight",
    L"Page", L"FontCount", L"Fonts", L"TwipsPerPixelX", L"TwipsPerPixelY",
    L"DriverName", L"FontName", L"FontSize", L"FontBold", L"FontItalic",
    L"FontStrikethru", L"FontUnderline", L"FontTransparent",
    L"ScaleLeft", L"ScaleTop", L"ScaleWidth", L"ScaleHeight",
    L"DrawStyle", L"FillStyle", L"FillColor", L"DrawMode",
    L"Orientation", L"PaperSize", L"Zoom", L"PaperBin", L"ColorMode",
    L"Duplex", L"TrackDefault", L"Font", L"RightToLeft", L"Scale"
};

static HRESULT printerDispInvokeBody(void* self, DISPID id, WORD wFlags,
                                     DISPPARAMS* pdp, VARIANT* out) {
    /* b994: self 是 vb6_PrinterDisp.base; index 决定 DeviceName/Port 取哪枚打印机 */
    int32_t pidx = ((vb6_PrinterDisp*)self)->index;
    if (vb6_ndIsPut(wFlags)) {
        const VARIANT* a = vb6_ndArg(pdp, 0);
        switch (id) {
        case ND_PRINTER_CURRENTX:     vb6_Printer_SetCurrentX(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_CURRENTY:     vb6_Printer_SetCurrentY(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_COPIES:       vb6_Printer_SetCopies(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_PRINTQUALITY: vb6_Printer_SetPrintQuality(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_DRAWWIDTH:    vb6_Printer_DrawSetWidth(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FORECOLOR:    vb6_Printer_DrawSetForeColor(vb6_ndLong(a)); return S_OK;
        /* b996: remaining read/write properties (Scale coordinate system, font,
           drawing state, printer setup). */
        case ND_PRINTER_SCALEMODE:    vb6_Printer_SetScaleMode(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_SCALELEFT:    vb6_Printer_SetScaleLeft(vb6_ndDouble(a)); return S_OK;
        case ND_PRINTER_SCALETOP:     vb6_Printer_SetScaleTop(vb6_ndDouble(a)); return S_OK;
        case ND_PRINTER_SCALEWIDTH:   vb6_Printer_SetScaleWidth(vb6_ndDouble(a)); return S_OK;
        case ND_PRINTER_SCALEHEIGHT:  vb6_Printer_SetScaleHeight(vb6_ndDouble(a)); return S_OK;
        case ND_PRINTER_DRAWSTYLE:    vb6_Printer_DrawSetStyle(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FILLSTYLE:    vb6_Printer_DrawSetFillStyle(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FILLCOLOR:    vb6_Printer_DrawSetFillColor(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_DRAWMODE:     vb6_Printer_DrawSetMode(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_ORIENTATION:  vb6_Printer_SetOrientation(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_PAPERSIZE:    vb6_Printer_SetPaperSize(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_ZOOM:         vb6_Printer_SetZoom(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_PAPERBIN:     vb6_Printer_SetPaperBin(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_COLORMODE:    vb6_Printer_SetColorMode(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_DUPLEX:       vb6_Printer_SetDuplex(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_TRACKDEFAULT: vb6_Printer_SetTrackDefault(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_RIGHTTOLEFT:  vb6_Printer_SetRightToLeft(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONTNAME: {
            int owned = 0;
            BSTR s = vb6_ndArgBstr(a, &owned);
            vb6_Printer_SetFontName(s);
            if (owned && s) SysFreeString(s);
            return S_OK;
        }
        case ND_PRINTER_FONTSIZE:     vb6_Printer_SetFontSize(vb6_ndDouble(a)); return S_OK;
        case ND_PRINTER_FONTBOLD:     vb6_Printer_SetFontBold(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONTITALIC:   vb6_Printer_SetFontItalic(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONTSTRIKE:   vb6_Printer_SetFontStrikethru(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONTUNDER:    vb6_Printer_SetFontUnderline(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONTTRANS:    vb6_Printer_SetFontTransparent(vb6_ndLong(a)); return S_OK;
        case ND_PRINTER_FONT:         vb6_Printer_SetFontObj(vb6_ndObj(a)); return S_OK;
        default:
            return DISP_E_MEMBERNOTFOUND;
        }
    }
    switch (id) {
    case ND_PRINTER_PRINT: {
        int owned = 0;
        BSTR s = vb6_ndArgBstr(vb6_ndArg(pdp, 0), &owned);
        vb6_Printer_Print(s);
        if (owned && s) SysFreeString(s);
        return S_OK;
    }
    case ND_PRINTER_ENDDOC:        vb6_Printer_EndDoc(); return S_OK;
    case ND_PRINTER_NEWPAGE:       vb6_Printer_NewPage(); return S_OK;
    case ND_PRINTER_WIDTH:         vb6_ndSetI4(out, vb6_Printer_Width()); return S_OK;
    case ND_PRINTER_HEIGHT:        vb6_ndSetI4(out, vb6_Printer_Height()); return S_OK;
    case ND_PRINTER_CURRENTX:      vb6_ndSetI4(out, vb6_Printer_CurrentX()); return S_OK;
    case ND_PRINTER_CURRENTY:      vb6_ndSetI4(out, vb6_Printer_CurrentY()); return S_OK;
    /* hDC 是句柄: 指针宽 (x64 VT_I8 / x86 VT_I4), 与静态折叠 `(void*)vb6_Printer_hDC()` 同宽 */
    case ND_PRINTER_HDC:           vb6_ndSetPtr(out, vb6_Printer_hDC()); return S_OK;
    case ND_PRINTER_DEVICENAME:    vb6_ndSetBstr(out, vb6_PrinterNameAt(pidx)); return S_OK;
    case ND_PRINTER_PORT:          vb6_ndSetBstr(out, vb6_PrinterPortAt(pidx)); return S_OK;
    case ND_PRINTER_COPIES:        vb6_ndSetI4(out, vb6_Printer_Copies()); return S_OK;
    case ND_PRINTER_PRINTQUALITY:  vb6_ndSetI4(out, vb6_Printer_PrintQuality()); return S_OK;
    case ND_PRINTER_SCALEMODE:     vb6_ndSetI4(out, vb6_Printer_ScaleMode()); return S_OK;
    case ND_PRINTER_DRAWWIDTH:     vb6_ndSetI4(out, vb6_Printer_DrawGetWidth()); return S_OK;
    case ND_PRINTER_FORECOLOR:     vb6_ndSetI4(out, vb6_Printer_DrawGetForeColor()); return S_OK;
    /* b994: 晚绑定绘图方法 —— 实参布局按 C3 对 `o.PSet/Line/Circle/Point/Cls` 的
       扁平化结果 (Step 关键字 parser 未下传; 起点省略的 Line 只剩终点两格). */
    case ND_PRINTER_PSET: {
        const VARIANT* ax = vb6_ndArg(pdp, 0);
        const VARIANT* ay = vb6_ndArg(pdp, 1);
        const VARIANT* ac = vb6_ndArg(pdp, 2);
        int hasColor = vb6_ndPresent(ac) ? 1 : 0;
        vb6_Printer_PSet(0, 1, vb6_ndDouble(ax), vb6_ndDouble(ay),
                         hasColor, hasColor ? vb6_ndLong(ac) : 0);
        return S_OK;
    }
    case ND_PRINTER_LINE: {
        UINT n = pdp ? pdp->cArgs : 0;
        double x1 = 0.0, y1 = 0.0, x2 = 0.0, y2 = 0.0;
        int hasColor = 0, has1 = 1;
        int32_t color = 0, style = 0;
        if (n >= 4) {
            x1 = vb6_ndDouble(vb6_ndArg(pdp, 0));
            y1 = vb6_ndDouble(vb6_ndArg(pdp, 1));
            x2 = vb6_ndDouble(vb6_ndArg(pdp, 2));
            y2 = vb6_ndDouble(vb6_ndArg(pdp, 3));
            if (n >= 5 && vb6_ndPresent(vb6_ndArg(pdp, 4))) { hasColor = 1; color = vb6_ndLong(vb6_ndArg(pdp, 4)); }
            if (n >= 6 && vb6_ndPresent(vb6_ndArg(pdp, 5))) style = vb6_ndLong(vb6_ndArg(pdp, 5));
        } else {
            has1 = 0;   /* Line -(x2, y2): 起点从 CurrentX/CurrentY 起笔 */
            x2 = vb6_ndDouble(vb6_ndArg(pdp, 0));
            y2 = vb6_ndDouble(vb6_ndArg(pdp, 1));
            if (n >= 3 && vb6_ndPresent(vb6_ndArg(pdp, 2))) { hasColor = 1; color = vb6_ndLong(vb6_ndArg(pdp, 2)); }
            if (n >= 4 && vb6_ndPresent(vb6_ndArg(pdp, 3))) style = vb6_ndLong(vb6_ndArg(pdp, 3));
        }
        vb6_Printer_Line(0, has1, x1, y1, 0, 1, x2, y2, hasColor, color, style);
        return S_OK;
    }
    case ND_PRINTER_CIRCLE: {
        UINT n = pdp ? pdp->cArgs : 0;
        double cx = vb6_ndDouble(vb6_ndArg(pdp, 0));
        double cy = vb6_ndDouble(vb6_ndArg(pdp, 1));
        double cr = vb6_ndDouble(vb6_ndArg(pdp, 2));
        int hasColor = 0, hasStart = 0, hasEnd = 0, hasAspect = 0;
        int32_t color = 0;
        double sA = 0.0, eA = 0.0, asp = 0.0;
        if (n >= 4 && vb6_ndPresent(vb6_ndArg(pdp, 3))) { hasColor = 1; color = vb6_ndLong(vb6_ndArg(pdp, 3)); }
        if (n >= 5 && vb6_ndPresent(vb6_ndArg(pdp, 4))) { hasStart = 1; sA = vb6_ndDouble(vb6_ndArg(pdp, 4)); }
        if (n >= 6 && vb6_ndPresent(vb6_ndArg(pdp, 5))) { hasEnd = 1; eA = vb6_ndDouble(vb6_ndArg(pdp, 5)); }
        if (n >= 7 && vb6_ndPresent(vb6_ndArg(pdp, 6))) { hasAspect = 1; asp = vb6_ndDouble(vb6_ndArg(pdp, 6)); }
        vb6_Printer_Circle(0, 1, cx, cy, cr, hasColor, color,
                           hasStart, sA, hasEnd, eA, hasAspect, asp);
        return S_OK;
    }
    case ND_PRINTER_POINT: {
        double px = vb6_ndDouble(vb6_ndArg(pdp, 0));
        double py = vb6_ndDouble(vb6_ndArg(pdp, 1));
        vb6_ndSetI4(out, vb6_Printer_Point(px, py));
        return S_OK;
    }
    case ND_PRINTER_CLS:
        /* 与静态 `Printer.Cls` 同一出口 (画布表 cls@Printer -> vb6_Printer_EndDoc) */
        vb6_Printer_EndDoc();
        return S_OK;
    /* b995: _Printer remaining optional members (also mapped statically on the
       Printer.<member> member-access path). Arg layout follows the flattened
       late-bound call: Picture, X1, Y1, [Width1], [Height1], [X2], [Y2], [Width2],
       [Height2], [Opcode]. Optional slots are absent/NULL/VT_ERROR/VT_EMPTY. */
    case ND_PRINTER_KILLDOC:
        vb6_Printer_KillDoc();
        return S_OK;
    case ND_PRINTER_PAINT: {
        const VARIANT* a[9] = { NULL };
        UINT n = pdp ? pdp->cArgs : 0;
        for (UINT i = 0; i < 9 && i < n; i++) a[i] = vb6_ndArg(pdp, i);
        vb6_Printer_PaintPictureV(a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8]);
        return S_OK;
    }
    case ND_PRINTER_SCALEX: {
        const VARIANT* aw = vb6_ndArg(pdp, 0);
        const VARIANT* af = vb6_ndArg(pdp, 1);
        const VARIANT* at = vb6_ndArg(pdp, 2);
        /* VB6: omitted fromScale defaults to HIMETRIC(8); omitted toScale defaults
           to the object ScaleMode (Printer default = 1 twips). */
        int32_t from = vb6_ndPresent(af) ? vb6_ndLong(af) : 8;
        int32_t to = vb6_ndPresent(at) ? vb6_ndLong(at) : vb6_Printer_ScaleMode();
        vb6_ndSetR4(out, vb6_Printer_ScaleX(vb6_ndDouble(aw), from, to));
        return S_OK;
    }
    case ND_PRINTER_SCALEY: {
        const VARIANT* ah = vb6_ndArg(pdp, 0);
        const VARIANT* af = vb6_ndArg(pdp, 1);
        const VARIANT* at = vb6_ndArg(pdp, 2);
        int32_t from = vb6_ndPresent(af) ? vb6_ndLong(af) : 8;
        int32_t to = vb6_ndPresent(at) ? vb6_ndLong(at) : vb6_Printer_ScaleMode();
        vb6_ndSetR4(out, vb6_Printer_ScaleY(vb6_ndDouble(ah), from, to));
        return S_OK;
    }
    case ND_PRINTER_TEXTW: {
        int owned = 0;
        BSTR s = vb6_ndArgBstr(vb6_ndArg(pdp, 0), &owned);
        double r = vb6_Printer_TextWidth(s);
        if (owned && s) SysFreeString(s);
        vb6_ndSetR4(out, r);
        return S_OK;
    }
    case ND_PRINTER_TEXTH: {
        int owned = 0;
        BSTR s = vb6_ndArgBstr(vb6_ndArg(pdp, 0), &owned);
        double r = vb6_Printer_TextHeight(s);
        if (owned && s) SysFreeString(s);
        vb6_ndSetR4(out, r);
        return S_OK;
    }
    /* b996: remaining _Printer read-only + read/write properties and Scale method. */
    case ND_PRINTER_PAGE:          vb6_ndSetI4(out, vb6_Printer_Page()); return S_OK;
    case ND_PRINTER_FONTCOUNT:     vb6_ndSetI4(out, vb6_Printer_FontCount()); return S_OK;
    case ND_PRINTER_FONTS:         vb6_ndSetBstr(out, vb6_Printer_Fonts(vb6_ndLong(vb6_ndArg(pdp, 0)))); return S_OK;
    case ND_PRINTER_TWIPSPX:       vb6_ndSetR4(out, vb6_Printer_TwipsPerPixelX()); return S_OK;
    case ND_PRINTER_TWIPSPY:       vb6_ndSetR4(out, vb6_Printer_TwipsPerPixelY()); return S_OK;
    case ND_PRINTER_DRIVERNAME:    vb6_ndSetBstr(out, vb6_PrinterDriverAt(pidx)); return S_OK;
    case ND_PRINTER_FONTNAME:      vb6_ndSetBstr(out, vb6_Printer_FontName()); return S_OK;
    case ND_PRINTER_FONTSIZE:      vb6_ndSetR4(out, vb6_Printer_FontSize()); return S_OK;
    case ND_PRINTER_FONTBOLD:      vb6_ndSetBool(out, vb6_Printer_FontBold()); return S_OK;
    case ND_PRINTER_FONTITALIC:    vb6_ndSetBool(out, vb6_Printer_FontItalic()); return S_OK;
    case ND_PRINTER_FONTSTRIKE:    vb6_ndSetBool(out, vb6_Printer_FontStrikethru()); return S_OK;
    case ND_PRINTER_FONTUNDER:     vb6_ndSetBool(out, vb6_Printer_FontUnderline()); return S_OK;
    case ND_PRINTER_FONTTRANS:     vb6_ndSetBool(out, vb6_Printer_FontTransparent()); return S_OK;
    case ND_PRINTER_SCALELEFT:     vb6_ndSetR4(out, vb6_Printer_ScaleLeft()); return S_OK;
    case ND_PRINTER_SCALETOP:      vb6_ndSetR4(out, vb6_Printer_ScaleTop()); return S_OK;
    case ND_PRINTER_SCALEWIDTH:    vb6_ndSetR4(out, vb6_Printer_ScaleWidth()); return S_OK;
    case ND_PRINTER_SCALEHEIGHT:   vb6_ndSetR4(out, vb6_Printer_ScaleHeight()); return S_OK;
    case ND_PRINTER_DRAWSTYLE:     vb6_ndSetI4(out, vb6_Printer_DrawGetStyle()); return S_OK;
    case ND_PRINTER_FILLSTYLE:     vb6_ndSetI4(out, vb6_Printer_DrawGetFillStyle()); return S_OK;
    case ND_PRINTER_FILLCOLOR:     vb6_ndSetI4(out, vb6_Printer_DrawGetFillColor()); return S_OK;
    case ND_PRINTER_DRAWMODE:      vb6_ndSetI4(out, vb6_Printer_DrawGetMode()); return S_OK;
    case ND_PRINTER_ORIENTATION:   vb6_ndSetI4(out, vb6_Printer_Orientation()); return S_OK;
    case ND_PRINTER_PAPERSIZE:     vb6_ndSetI4(out, vb6_Printer_PaperSize()); return S_OK;
    case ND_PRINTER_ZOOM:          vb6_ndSetI4(out, vb6_Printer_Zoom()); return S_OK;
    case ND_PRINTER_PAPERBIN:      vb6_ndSetI4(out, vb6_Printer_PaperBin()); return S_OK;
    case ND_PRINTER_COLORMODE:     vb6_ndSetI4(out, vb6_Printer_ColorMode()); return S_OK;
    case ND_PRINTER_DUPLEX:        vb6_ndSetI4(out, vb6_Printer_Duplex()); return S_OK;
    case ND_PRINTER_TRACKDEFAULT:  vb6_ndSetBool(out, vb6_Printer_TrackDefault()); return S_OK;
    case ND_PRINTER_FONT:          vb6_ndSetObj(out, vb6_Printer_FontObj()); return S_OK;
    case ND_PRINTER_RIGHTTOLEFT:   vb6_ndSetBool(out, vb6_Printer_RightToLeft()); return S_OK;
    case ND_PRINTER_SCALE_M: {
        /* 0 args => reset to twips; 4 args => (x1,y1)-(x2,y2) (C3 parser flatten);
           5 args => typelib IDispatch form (Flags, X1, Y1, X2, Y2). */
        UINT n = pdp ? pdp->cArgs : 0;
        if (n >= 5) {
            int32_t flags = vb6_ndLong(vb6_ndArg(pdp, 0));
            if (flags) {
                vb6_Printer_ApplyScale(1, vb6_ndDouble(vb6_ndArg(pdp, 1)),
                                  vb6_ndDouble(vb6_ndArg(pdp, 2)),
                                  vb6_ndDouble(vb6_ndArg(pdp, 3)),
                                  vb6_ndDouble(vb6_ndArg(pdp, 4)));
            } else {
                vb6_Printer_ApplyScale(0, 0, 0, 0, 0);
            }
        } else if (n >= 4) {
            vb6_Printer_ApplyScale(1, vb6_ndDouble(vb6_ndArg(pdp, 0)),
                              vb6_ndDouble(vb6_ndArg(pdp, 1)),
                              vb6_ndDouble(vb6_ndArg(pdp, 2)),
                              vb6_ndDouble(vb6_ndArg(pdp, 3)));
        } else {
            vb6_Printer_ApplyScale(0, 0, 0, 0, 0);
        }
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

/* b997: switch the active printer slot to the dispatched object's slot so
   Printers(i) pool objects drive their own device/job/state; static Printer
   always runs on slot 0. */
static HRESULT printerDispInvoke(void* self, DISPID id, WORD wFlags,
                                 DISPPARAMS* pdp, VARIANT* out) {
    int32_t pidx = ((vb6_PrinterDisp*)self)->index;
    int prev = g_printerActSlot;
    HRESULT hr;
    g_printerActSlot = pidx < 0 ? 0 : (pidx + 1);
    hr = printerDispInvokeBody(self, id, wFlags, pdp, out);
    g_printerActSlot = prev;
    return hr;
}

static vb6_PrinterDisp g_printerDisp = {
    { NULL, 1, kPrinterDispNames,
      (int)(sizeof(kPrinterDispNames) / sizeof(kPrinterDispNames[0])),
      DISPID_UNKNOWN, printerDispInvoke, NULL },
    -1
};
void* vb6_Printer_Dispatch(void) {
    if (!g_printerDisp.base.lpVtbl) g_printerDisp.base.lpVtbl = &g_vb6NamedDispVtbl;
    return (void*)&g_printerDisp.base;
}

/* b994: Printers(i) 晚绑定元素 —— 每枚索引一枚静态池对象 (base.index = i), 永不释放;
   与 Printer 单例共用同一 invoke 回调, DeviceName/Port 按池索引回不同设备. */
static vb6_PrinterDisp g_printerPool[VB6_MAX_PRINTERS];

static void* vb6_Printer_At(int32_t index) {
    vb6_PrinterListEnsure();
    if (index < 0 || index >= g_printerListCount || index >= VB6_MAX_PRINTERS) return NULL;
    vb6_PrinterDisp* d = &g_printerPool[index];
    if (!d->base.lpVtbl) {
        d->base.lpVtbl = &g_vb6NamedDispVtbl;
        d->base.ref = 1;
        d->base.names = kPrinterDispNames;
        d->base.nameCount = (int)(sizeof(kPrinterDispNames) / sizeof(kPrinterDispNames[0]));
        d->base.defaultDispId = DISPID_UNKNOWN;
        d->base.invoke = printerDispInvoke;
        d->base.newEnum = NULL;
        d->index = index;
    }
    return (void*)&d->base;
}

/* b994: TypeName 认 Printers(i) 池对象 (除默认 Printer 单例之外) */
int32_t vb6_Printer_IsDispatch(void* p) {
    if (!p) return 0;
    if (p == (void*)&g_printerDisp.base) return 1;
    for (int i = 0; i < VB6_MAX_PRINTERS; i++) {
        if (g_printerPool[i].base.lpVtbl && p == (void*)&g_printerPool[i].base) return 1;
    }
    return 0;
}

/* ---- b993: Forms / Printers 的 _NewEnum (IEnumVARIANT) ----
   vb6_ForEach_Init 调 DISPID -4 取得 VT_UNKNOWN 后 QI IID_IEnumVARIANT, 再 Next(1, ...)。
   元素: Forms = 每个窗体 HWND 的宿主包装器 (vb6_UC_WrapHostObject, 所有权转移, 与
   vb6_ForEach_InitForms 同款); Printers = Printer 单例 (AddRef)。空 HWND 槽跳过不计数。
   数量按建枚举时快照 (同 memEnumNew), Reset 回 0, Clone 复制游标。 */
#define VB6_CE_FORMS    0
#define VB6_CE_PRINTERS 1

typedef struct vb6_CollEnum {
    const IEnumVARIANTVtbl* lpVtbl;
    LONG refCount;
    int32_t kind;
    int32_t total;
    int32_t pos;
} vb6_CollEnum;

static const IEnumVARIANTVtbl g_vb6CollEnumVtbl;

static vb6_CollEnum* vb6_CollEnumNew(int32_t kind, int32_t total) {
    vb6_CollEnum* e = (vb6_CollEnum*)calloc(1, sizeof(vb6_CollEnum));
    if (!e) return NULL;
    e->lpVtbl = &g_vb6CollEnumVtbl;
    e->refCount = 1;
    e->kind = kind;
    e->total = total;
    e->pos = 0;
    return e;
}

static HRESULT STDMETHODCALLTYPE vb6_ce_QueryInterface(IEnumVARIANT* self, REFIID riid, void** ppv) {
    if (!ppv) return E_POINTER;
    *ppv = NULL;
    if (IsEqualIID(riid, &IID_IUnknown) || IsEqualIID(riid, &IID_IEnumVARIANT)
        || IsEqualIID(riid, &IID_IDispatch)) {
        *ppv = (void*)self;
        self->lpVtbl->AddRef(self);
        return S_OK;
    }
    return E_NOINTERFACE;
}
static ULONG STDMETHODCALLTYPE vb6_ce_AddRef(IEnumVARIANT* self) {
    return (ULONG)InterlockedIncrement(&((vb6_CollEnum*)self)->refCount);
}
static ULONG STDMETHODCALLTYPE vb6_ce_Release(IEnumVARIANT* self) {
    vb6_CollEnum* e = (vb6_CollEnum*)self;
    LONG left = InterlockedDecrement(&e->refCount);
    if (left == 0) free(e);
    return (ULONG)left;
}
static HRESULT STDMETHODCALLTYPE vb6_ce_Next(IEnumVARIANT* self, ULONG celt,
                                             VARIANT* rgVar, ULONG* pCeltFetched) {
    vb6_CollEnum* e = (vb6_CollEnum*)self;
    if (pCeltFetched) *pCeltFetched = 0;
    if (!rgVar) return E_POINTER;
    ULONG got = 0;
    while (got < celt && e->pos < e->total) {
        int32_t idx = e->pos++;
        VariantInit(&rgVar[got]);
        if (e->kind == VB6_CE_FORMS) {
            void* hwnd = vb6_Forms_Item(idx);
            if (!hwnd) continue;
            rgVar[got].vt = VT_DISPATCH;
            rgVar[got].pdispVal = (IDispatch*)vb6_UC_WrapHostObject(hwnd);
            got++;
        } else {
            void* p = vb6_Printer_At(idx);   /* b994: 按索引交 Printers(idx) 对象 */
            if (!p) continue;
            rgVar[got].vt = VT_DISPATCH;
            rgVar[got].pdispVal = (IDispatch*)p;
            ((IDispatch*)p)->lpVtbl->AddRef((IDispatch*)p);
            got++;
        }
    }
    if (pCeltFetched) *pCeltFetched = got;
    return (got == celt) ? S_OK : S_FALSE;
}
static HRESULT STDMETHODCALLTYPE vb6_ce_Skip(IEnumVARIANT* self, ULONG celt) {
    vb6_CollEnum* e = (vb6_CollEnum*)self;
    while (celt > 0 && e->pos < e->total) { e->pos++; celt--; }
    return (e->pos < e->total) ? S_OK : S_FALSE;
}
static HRESULT STDMETHODCALLTYPE vb6_ce_Reset(IEnumVARIANT* self) {
    ((vb6_CollEnum*)self)->pos = 0;
    return S_OK;
}
static HRESULT STDMETHODCALLTYPE vb6_ce_Clone(IEnumVARIANT* self, IEnumVARIANT** ppEnum) {
    vb6_CollEnum* e = (vb6_CollEnum*)self;
    if (!ppEnum) return E_POINTER;
    *ppEnum = NULL;
    vb6_CollEnum* c = vb6_CollEnumNew(e->kind, e->total);
    if (!c) return E_OUTOFMEMORY;
    c->pos = e->pos;
    *ppEnum = (IEnumVARIANT*)c;
    return S_OK;
}
static const IEnumVARIANTVtbl g_vb6CollEnumVtbl = {
    vb6_ce_QueryInterface,
    vb6_ce_AddRef,
    vb6_ce_Release,
    vb6_ce_Next,
    vb6_ce_Skip,
    vb6_ce_Reset,
    vb6_ce_Clone,
};

/* ---- Forms collection ---- */
#define ND_FORMS_COUNT 1
#define ND_FORMS_ITEM  2

static const wchar_t* const kFormsDispNames[] = { L"", L"Count", L"Item" };

static HRESULT formsDispInvoke(void* self, DISPID id, WORD wFlags,
                               DISPPARAMS* pdp, VARIANT* out) {
    (void)self;
    if (vb6_ndIsPut(wFlags)) return DISP_E_MEMBERNOTFOUND;
    switch (id) {
    case ND_FORMS_COUNT:
        vb6_ndSetI4(out, vb6_Forms_Count());
        return S_OK;
    case ND_FORMS_ITEM: {
        /* VB6 Forms 集合 0-based: Forms(0) / Forms.Item(0) 是首枚窗体 */
        int32_t idx = vb6_ndLong(vb6_ndArg(pdp, 0));
        vb6_ndSetHostObj(out, vb6_Forms_Item(idx));
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

/* b993: Forms._NewEnum —— 枚举窗体注册表, 每项交宿主包装器 (同静态 For Each f In Forms) */
static HRESULT formsNewEnum(void* self, VARIANT* out) {
    (void)self;
    if (!out) return S_OK;
    vb6_CollEnum* e = vb6_CollEnumNew(VB6_CE_FORMS, vb6_Forms_Count());
    if (!e) return E_OUTOFMEMORY;
    out->vt = VT_UNKNOWN;
    out->punkVal = (IUnknown*)e;
    return S_OK;
}

static vb6_NamedDisp g_formsDisp = {
    NULL, 1, kFormsDispNames,
    (int)(sizeof(kFormsDispNames) / sizeof(kFormsDispNames[0])),
    ND_FORMS_ITEM, formsDispInvoke, formsNewEnum
};
void* vb6_Forms_Dispatch(void) {
    if (!g_formsDisp.lpVtbl) g_formsDisp.lpVtbl = &g_vb6NamedDispVtbl;
    return (void*)&g_formsDisp;
}

/* ---- Printers collection ---- */
static const wchar_t* const kPrintersDispNames[] = { L"", L"Count", L"Item" };

static HRESULT printersDispInvoke(void* self, DISPID id, WORD wFlags,
                                  DISPPARAMS* pdp, VARIANT* out) {
    (void)self;
    if (vb6_ndIsPut(wFlags)) return DISP_E_MEMBERNOTFOUND;
    switch (id) {
    case ND_FORMS_COUNT:
        vb6_ndSetI4(out, vb6_Printers_Count());
        return S_OK;
    case ND_FORMS_ITEM: {
        /* b994: Printers(i) 0-based (与静态 Printers(i) / 语料循环同口径);
           索引缺失/越界 => Nothing (以前无条件交 Printer 单例). */
        if (!pdp || pdp->cArgs < 1) {
            if (out) { out->vt = VT_DISPATCH; out->pdispVal = NULL; }
            return S_OK;
        }
        int32_t idx = vb6_ndLong(vb6_ndArg(pdp, 0));
        void* pr = vb6_Printer_At(idx);
        if (pr) {
            vb6_ndSetObj(out, pr);
        } else if (out) {
            out->vt = VT_DISPATCH;
            out->pdispVal = NULL;
        }
        return S_OK;
    }
    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

/* b993/b994: Printers._NewEnum —— 按 EnumPrinters 的 Count 逐项交 Printers(idx) 对象. */
static HRESULT printersNewEnum(void* self, VARIANT* out) {
    (void)self;
    if (!out) return S_OK;
    vb6_CollEnum* e = vb6_CollEnumNew(VB6_CE_PRINTERS, vb6_Printers_Count());
    if (!e) return E_OUTOFMEMORY;
    out->vt = VT_UNKNOWN;
    out->punkVal = (IUnknown*)e;
    return S_OK;
}

static vb6_NamedDisp g_printersDisp = {
    NULL, 1, kPrintersDispNames,
    (int)(sizeof(kPrintersDispNames) / sizeof(kPrintersDispNames[0])),
    ND_FORMS_ITEM, printersDispInvoke, printersNewEnum
};
void* vb6_Printers_Dispatch(void) {
    if (!g_printersDisp.lpVtbl) g_printersDisp.lpVtbl = &g_vb6NamedDispVtbl;
    return (void*)&g_printersDisp;
}
