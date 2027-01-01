// vb6rtl.c - VB6运行时库最小实现
// 仅支持 hello.bas 等简单程序运行
// 2026-09-17 按家族拆分为 13 个编译单元（纯搬移，逐行未改）。
// 本文件保留：头部 include + 运行时初始化/退出 + 内存/类支持 + Variant 转换与比较 + 错误处理。
// 拆出文件与原行区间：
//   vb6rtl_string.c        40~64, 65~283, 1606~1728, 1729~1789, 4667~4698
//   vb6rtl_format.c        284~893
//   vb6rtl_conv.c          894~902, 903~918, 919~953, 1272~1327, 1328~1439, 2680~2707, 3149~3182
//   vb6rtl_misc.c          954~1271, 2512~2567
//   vb6rtl_system.c        1790~1950, 1951~1993, 1994~2065, 2066~2133, 2134~2208, 2209~2236
//   vb6rtl_compat.c        2237~2511, 2568~2679
//   vb6rtl_date.c          2708~2827, 2828~3044, 3045~3148
//   vb6rtl_array.c         3183~3373, 3374~3617
//   vb6rtl_file.c          3618~3918, 4115~4181, 4595~4666
//   vb6rtl_paramarray.c    4182~4430
//   vb6rtl_financial.c     4431~4594
//   vb6rtl_com.c           4699~4793, 4955~5327
//   vb6rtl_registry.c      4794~4954


#include "vb6rtl.h"
#include "vb6rtl_crash.h"   /* 账 #181: vb6_CrashTraceClaim */
#include <intrin.h>   // _ReturnAddress (未处理错误定位)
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

// 账 #257 第十八层后: CRT 调试堆诊断 (仅当构建带 C3_DEBUG_CRT ⇒ /MTd /D_DEBUG 时编译)。
// 堆越界/坏释放被 _CRTDBG_CHECK_ALWAYS_DF 抓到时, CRT 自带报告只给 "DAMAGE: block #N",
// 没有调用栈。这里挂一个 report hook, 在 ERROR/ASSERT 报告时补抓检测点栈, 落到
// c3_crt_heap.log (与 sym.py/.map 同源的 RVA)。自带重入保护 + 全程 Win32/stdio, 不碰堆分配。
#ifdef _DEBUG
#include <crtdbg.h>
static volatile LONG vb6_CrtHookBusy = 0;
static int vb6_CrtReportHook(int reportType, char* message, int* returnValue) {
    (void)returnValue;
    if (reportType != _CRT_ERROR && reportType != _CRT_ASSERT) return 0;
    if (InterlockedCompareExchange(&vb6_CrtHookBusy, 1, 0) != 0) return 0;  // 防重入
    do {
        HMODULE hSelf = GetModuleHandleA(NULL);
        PIMAGE_DOS_HEADER d = (PIMAGE_DOS_HEADER)hSelf;
        PIMAGE_NT_HEADERS n = (PIMAGE_NT_HEADERS)((char*)hSelf + d->e_lfanew);
        char* lo = (char*)hSelf;
        char* hi = lo + n->OptionalHeader.SizeOfImage;
        void* frames[48];
        USHORT nf = (USHORT)CaptureStackBackTrace(2, 48, frames, NULL);
        FILE* f = fopen("c3_crt_heap.log", "a");
        if (!f) break;
        fprintf(f, "[CRT_HEAP] type=%d base=%p msg=%s\n", reportType, (void*)lo,
                message ? message : "");
        for (USHORT i = 0; i < nf; i++) {
            if ((char*)frames[i] >= lo && (char*)frames[i] < hi)
                fprintf(f, "[CRT_HEAP] #%u rva=0x%lx\n", i,
                        (unsigned long)((char*)frames[i] - lo));
            else
                fprintf(f, "[CRT_HEAP] #%u %p (out)\n", i, frames[i]);
        }
        fclose(f);
    } while (0);
    InterlockedExchange(&vb6_CrtHookBusy, 0);
    return 0;  // 交回 CRT 默认处理 (继续打 stderr + 按需中断)
}
#endif

// P24-08: MessageBoxW (user32) + GetConsoleWindow (kernel32)
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "kernel32.lib")

// ============================================================
// COM互操作前向声明 (实现在vb6com.c中，避免vb6_VARIANT类型冲突)
// ============================================================
extern void* vb6_CreateObject(const wchar_t* progId);
extern void* vb6_GetObject(const wchar_t* pathName, const wchar_t* progId);
extern int32_t vb6_IsNothing(void* obj);
extern void vb6_ReleaseObject(void** objPtr);
extern void* vb6_ComCall(void* disp, const wchar_t* methodName, void* args, int32_t argc);
extern void* vb6_ComCallByDispid(void* disp, int32_t dispid, void* args, int32_t argc);
extern void* vb6_ComGetProp(void* disp, const wchar_t* propName);
extern void vb6_ComSetProp(void* disp, const wchar_t* propName, void* value);
extern void vb6_ComSetRef(void* disp, const wchar_t* propName, void* objRef);
extern void vb6_ComInit(void);
extern void vb6_ComExit(void);

// ============================================================
// 整除 / 幂运算
// ============================================================

// 整除/取模/浮点除 (vb6_IntDiv / vb6_Num_Div / vb6_Num_Mod 及无符号/64 位档)
// 已在 vb6rtl_builtin.h 定义为 static inline，生成代码可直接内联并在 /O2 下常量折叠；
// 语义注释与除零错误 11 见头文件。

double vb6_Pow(double base, double exp) {
    return pow(base, exp);
}

// ============================================================
// 运行时初始化/退出
// ============================================================

// Fix 172: 崩溃回溯钩子 —— 生成代码的 AV 只有 WER 里一个"故障偏移", 定位不到调用者。
// 装一个 VEH, 访问违例时把异常地址与栈帧**按 RVA** 打到 stderr (与 exe 首选基址
// 0x140000000 相加即可用 PDB 解析到生成的 .c 行号, 见 .temp/sym3.ps1)。
// 仅在 C3_COM_TRACE / C3_CRASH_TRACE 环境变量存在时安装, 只打印不改流程
// (继续 EXCEPTION_CONTINUE_SEARCH, WER/退出码不变)。
#ifdef _WIN32
static LONG CALLBACK vb6_CrashTraceVEH(PEXCEPTION_POINTERS ep) {
    DWORD code = ep->ExceptionRecord->ExceptionCode;
    /* 账 #181: 记轨迹本身会再触发异常 (栈溢出时 fprintf 拿 CRT 锁 /
     * CaptureStackBackTrace 再读同一批页) ⇒ 同一个故障地址只记一次
     * (账 #305 第三百十五刀: 旧口径是"每进程只记一次", 会把另一发不同的 AV 一起挡掉)。 */
    if (!vb6_CrashTraceClaim(VB6_CRASH_CLAIM_STDERR, ep->ExceptionRecord->ExceptionAddress))
        return EXCEPTION_CONTINUE_SEARCH;
    // 账 #257 第十八层诊断: 堆损坏 (STATUS_HEAP_CORRUPTION 0xC0000374 / 0xC000037D) 默认不进
    // 这里 ⇒ stderr 一片空白, 只能拿到一个无栈的退出码。把它也纳入打印集合, 至少能把
    // 现场帧打出来 (CaptureStackBackTrace 拿不到应用侧帧时, 下面 x86/x64 栈线性扫描兜底)。
    if (code == EXCEPTION_ACCESS_VIOLATION || code == EXCEPTION_IN_PAGE_ERROR
        || code == EXCEPTION_ILLEGAL_INSTRUCTION || code == EXCEPTION_INT_DIVIDE_BY_ZERO
        || code == EXCEPTION_STACK_OVERFLOW
        || code == 0xC0000374 || code == 0xC000037D) {
        HMODULE hSelf = GetModuleHandleA(NULL);
        void* frames[24];
        USHORT n = (USHORT)CaptureStackBackTrace(0, 24, frames, NULL);
        fprintf(stderr, "[C3_CRASH] code=0x%lx at rva=0x%lx base=%p frames=%u\n",
                (unsigned long)code,
                (unsigned long)((char*)ep->ExceptionRecord->ExceptionAddress - (char*)hSelf),
                (void*)hSelf, (unsigned)n);
        if (code == EXCEPTION_ACCESS_VIOLATION) {
            /* Fix 187 诊断: ExceptionInformation[0] 的取值是 0=读 / 1=写 / **8=执行(DEP)** ——
             * 8 表示 CPU 跳到了一个不可执行的地址(常见为 0, 即 call NULL), 与"读写越界"
             * 是完全不同的故障形态, 打成 write=8 会把人引向"缺空指针检查的出参"。 */
            fprintf(stderr, "[C3_CRASH]   av %s target=0x%llx\n",
                    ep->ExceptionRecord->ExceptionInformation[0] == 8 ? "EXECUTE(DEP)" :
                    ep->ExceptionRecord->ExceptionInformation[0] ? "write" : "read",
                    (unsigned long long)ep->ExceptionRecord->ExceptionInformation[1]);
        }
        /* 账 §56.67c 诊断: 只打一条「故障指令处的寄存器 + 当前帧前四个实参」。
         * 现场常常只差一个形参值就能分档 (例: pdLabel_prop_let_Caption 里
         * `[ebp+8]` 是 me, 而 `me->ucSupport` 为 0 时到底是"实例没初始化"还是
         * "拿到别的类", 只有 me 本身能说清)。只读, 不改流程。 */
#ifdef _M_IX86
        {
            PCONTEXT c = ep->ContextRecord;
            fprintf(stderr, "[C3_CRASH]   regs eip=0x%lx esp=0x%lx ebp=0x%lx eax=0x%lx ebx=0x%lx ecx=0x%lx edx=0x%lx esi=0x%lx edi=0x%lx\n",
                    (unsigned long)c->Eip, (unsigned long)c->Esp, (unsigned long)c->Ebp,
                    (unsigned long)c->Eax, (unsigned long)c->Ebx, (unsigned long)c->Ecx,
                    (unsigned long)c->Edx, (unsigned long)c->Esi, (unsigned long)c->Edi);
            __try {
                DWORD* bp = (DWORD*)(ULONG_PTR)c->Ebp;
                fprintf(stderr, "[C3_CRASH]   frame ret=0x%lx arg0=0x%lx arg1=0x%lx arg2=0x%lx\n",
                        (unsigned long)bp[1], (unsigned long)bp[2],
                        (unsigned long)bp[3], (unsigned long)bp[4]);
                /* 再沿 [ebp] 走两级: 故障点的实参常常不是分档所需的那个
                 * (例: GetCaptionText(me=0) 的分档要看**调用者**帧里的 pdLabel me)。 */
                for (int lvl = 2; lvl <= 3; lvl++) {
                    DWORD* nb = (DWORD*)(ULONG_PTR)bp[0];
                    if (!nb || (ULONG_PTR)nb <= (ULONG_PTR)bp) break;
                    fprintf(stderr, "[C3_CRASH]   frame%d ret=0x%lx arg0=0x%lx arg1=0x%lx arg2=0x%lx arg3=0x%lx\n",
                            lvl, (unsigned long)nb[1], (unsigned long)nb[2],
                            (unsigned long)nb[3], (unsigned long)nb[4], (unsigned long)nb[5]);
                    bp = nb;
                }
            } __except (EXCEPTION_EXECUTE_HANDLER) { }
        }
#else
        {
            PCONTEXT c = ep->ContextRecord;
            fprintf(stderr, "[C3_CRASH]   regs rip=0x%llx rsp=0x%llx rbp=0x%llx rax=0x%llx rcx=0x%llx rdx=0x%llx r8=0x%llx r9=0x%llx\n",
                    (unsigned long long)c->Rip, (unsigned long long)c->Rsp, (unsigned long long)c->Rbp,
                    (unsigned long long)c->Rax, (unsigned long long)c->Rcx, (unsigned long long)c->Rdx,
                    (unsigned long long)c->R8, (unsigned long long)c->R9);
        }
#endif
        /* 账 #182: 帧不落在本 exe 镜像里时**照实标出来**。VEH 里 CaptureStackBackTrace
         * 拿到的是派发链自己（ntdll 若干帧 + 处理器的返回地址），旧写法把它们一律减掉
         * 本模块基址打成 "rva=0x4376..."，看着像本模块的符号、实际是隔壁 DLL 的地址。 */
        PIMAGE_DOS_HEADER exeDos = (PIMAGE_DOS_HEADER)hSelf;
        PIMAGE_NT_HEADERS exeNt = (PIMAGE_NT_HEADERS)((char*)hSelf + exeDos->e_lfanew);
        char* exeLo = (char*)hSelf;
        char* exeHi = exeLo + exeNt->OptionalHeader.SizeOfImage;
        for (USHORT i = 0; i < n; i++) {
            if ((char*)frames[i] >= exeLo && (char*)frames[i] < exeHi) {
                fprintf(stderr, "[C3_CRASH] #%u rva=0x%lx\n", (unsigned)i,
                        (unsigned long)((char*)frames[i] - exeLo));
            } else {
                fprintf(stderr, "[C3_CRASH] #%u %p (outside exe)\n", (unsigned)i, frames[i]);
            }
        }
#if defined(_M_IX86) || defined(_M_X64)
        /* x86/x64 上 CaptureStackBackTrace 都只返回 VEH/异常派发链, 应用侧调用者全丢
         * (账 #182 之前这段只编 x86 ⇒ x64 的崩溃现场一条应用帧都没有)。
         * 追加一次栈指针线性扫描, 打印落在本模块镜像内的候选返回地址(按栈深度标 st+N)。 */
        {
#ifdef _M_IX86
            DWORD* sp = (DWORD*)ep->ContextRecord->Esp;
#else
            ULONG_PTR* sp = (ULONG_PTR*)ep->ContextRecord->Rsp;
#endif
            int printed = 0;
            for (int k = 0; k < 512 && printed < 24; k++) {
#ifdef _M_IX86
                DWORD v;
#else
                ULONG_PTR v;
#endif
                __try { v = sp[k]; }
                __except (EXCEPTION_EXECUTE_HANDLER) { break; }
                if ((char*)v >= exeLo && (char*)v < exeHi) {
                    fprintf(stderr, "[C3_CRASH]   st+%d rva=0x%lx\n", k, (unsigned long)((char*)v - exeLo));
                    printed++;
                }
            }
        }
#endif
        fflush(stderr);
    }
    return EXCEPTION_CONTINUE_SEARCH;
}
#endif

void vb6_Init(void) {
    // 初始化随机种子
    srand((unsigned int)time(NULL));
#ifdef _WIN32
    /* 账 #305 第四百二十刀: VB6 产物天生不吃 DEP (exe 头无 NX_COMPAT 位, 链接也发
     * /NXCOMPAT:NO)。但 Windows Server (CI runner) 的 DEP 默认是 OptOut —— 除显式
     * opt-out 外一律强制开启, 于是"取旧过程→自造机器码 thunk→SetWindowLong(GWL_WNDPROC)"
     * 这类 VB6 标准子类化 (McListBox.ctl / czUI / ComCtlsDemo) 把 GlobalAlloc 的堆块当
     * WndProc 时装得上、执行即 EXECUTE(DEP) 崩 (client 上 OptIn 默认关 DEP 故本地不复现)。
     * 这里在进程起点显式关掉本进程 DEP, 对齐 VB6 语义; OptOut 下 SetProcessDEPPolicy(0)
     * 成功, AlwaysOn 策略下返回 FALSE 但无副作用。 */
    SetProcessDEPPolicy(0);
    if (GetEnvironmentVariableA("C3_COM_TRACE", NULL, 0) > 0
        || GetEnvironmentVariableA("C3_CRASH_TRACE", NULL, 0) > 0) {
        AddVectoredExceptionHandler(1, vb6_CrashTraceVEH);
    }
#endif
#ifdef _DEBUG
    // 账 #257 第十八层后: C3_DEBUG_CRT=1 构建 + 运行时同变量 ⇒ 打开 CRT 调试堆全量校验。
    // CHECK_ALWAYS 让每次 alloc/free 都全堆扫描, 越界/坏释放在"下一次堆操作"即被点名
    // (block #N + before/after), report hook 另落一份检测点栈到 c3_crt_heap.log。
    if (getenv("C3_DEBUG_CRT")) {
        _CrtSetReportHook2(_CRT_RPTHOOK_INSTALL, vb6_CrtReportHook);
        int flg = _CrtSetDbgFlag(_CRTDBG_REPORT_FLAG);
        flg |= _CRTDBG_ALLOC_MEM_DF | _CRTDBG_CHECK_ALWAYS_DF | _CRTDBG_CHECK_CRT_DF;
        _CrtSetDbgFlag(flg);
        _CrtSetReportMode(_CRT_WARN,   _CRTDBG_MODE_FILE);
        _CrtSetReportMode(_CRT_ERROR,  _CRTDBG_MODE_FILE);
        _CrtSetReportMode(_CRT_ASSERT, _CRTDBG_MODE_FILE);
        _CrtSetReportFile(_CRT_WARN,   _CRTDBG_FILE_STDERR);
        _CrtSetReportFile(_CRT_ERROR,  _CRTDBG_FILE_STDERR);
        _CrtSetReportFile(_CRT_ASSERT, _CRTDBG_FILE_STDERR);
    }
#endif
    // P20-44: OLE 拖放 RTL 自测 —— **显式** C3_OLEDDB_SELFTEST=1 才跑
    // (C3_OLEDDB_TEST=1 只负责"无头驱动"链路, 不让自测混进应用启动热路径)。
    // 自测内容: 把 IDataObject/IDropTarget 的 DragEnter/DragOver/Drop 走一遍并写结果文件。
    // 无头环境没法真拖 (DoDragDrop 是模态循环), 直接调 IDropTarget 的方法才测得动。
    // 历史: 自测曾是 C3_OLEDDB_TEST=1 的隐式前置步骤, 在 frmevents GA 上偶发
    // 0xC0000005 (memmove ← do_GetData ← vb6_oleDD_SelfTest ← vb6_Init), 空输出红。
    // 拆成独立开关: 需要验 RTL 自测时手动开, 用例/应用启动不受影响。
    {
        // 用 W 版取环境变量: 输出路径可能含非 ASCII (fwprintf/_wfopen 全宽链路)
        wchar_t oleSelf43[8] = { 0 };
        wchar_t oleFlag43[8] = { 0 };
        if (GetEnvironmentVariableW(L"C3_OLEDDB_SELFTEST", oleSelf43, 8) > 0
            && GetEnvironmentVariableW(L"C3_OLEDDB_TEST", oleFlag43, 8) > 0) {
            wchar_t oleOut43[MAX_PATH] = { 0 };
            if (!GetEnvironmentVariableW(L"C3_OLEDDB_TEST_OUT", oleOut43, MAX_PATH))
                lstrcpyW(oleOut43, L"oledd_test.txt");
            extern int32_t vb6_oleDD_SelfTest(const wchar_t* outPath);
            vb6_oleDD_SelfTest(oleOut43);
        }
    }
    // comctl32 通用控件注册 (ProgressBar/StatusBar/Toolbar/ListView/TreeView)。
    // 必须在任何通用控件 CreateWindowExW 之前 —— 否则类未注册,
    // CreateWindowExW 静默返回 NULL (GetLastError()==1400), 控件凭空消失。
    vb6_ComCtl_Init();
    // VBRUN AmbientProperties: runtime defaults (see vb6rtl_com.c).
    {
        extern int32_t vb6_Ambient_LocaleID;
        extern BSTR vb6_Ambient_ScaleUnits;
        vb6_Ambient_LocaleID = (int32_t)GetUserDefaultLCID();
        if (!vb6_Ambient_ScaleUnits) vb6_Ambient_ScaleUnits = SysAllocString(L"Twips");
    }
    // 初始化COM库 (实现在vb6com.c中)
    vb6_ComInit();
}

void vb6_Exit(void) {
    // 清理COM库
    vb6_ComExit();
}

void vb6_End(void) {
    vb6_Exit();
    exit(0);
}

void vb6_Beep(void) {
#ifdef _WIN32
    // Beep() requires windows.h, use MessageBeep as fallback
    MessageBeep(0);
#else
    putchar('\a');
    fflush(stdout);
#endif
}
// P18-C: Option Compare
int g_vb6_optionCompareText = 0;  // 0=Binary(default), 1=Text
int vb6_StrCmp(const wchar_t* a, const wchar_t* b) {
    // Fix 173: VB6 里未赋值的 String (UDT 字段 / 未初始化变量) 是 **NULL BSTR**
    // (= vbNullString), 与 L"" 比较相等; 直接把 NULL 喂给 wcscmp → 读 0x0
    // → 0xC0000005。踩到点: VBFlexGrid.ctl:20425 `If Not .Format = vbNullString`
    // (GetTextDisplay 里 Format 从未赋值的列 → .Format==NULL)。
    if (!a) a = L"";
    if (!b) b = L"";
    if (g_vb6_optionCompareText) return vb6_TextCmp(a, b);
    return wcscmp(a, b);
}

// <vbeclipse>: 文本模式的**显式**比较入口。VB6 的 Option Compare 是**按模块**的编译期
// 属性, 而 g_vb6_optionCompareText 是进程唯一的全局 —— 一个 Text 模块会把同进程里
// Binary 模块的 `=`/`<>`/Select Case 语义一起带跑。因此 codegen 按"当前模块的
// Option Compare"直接选函数名 (Text 模块发 vb6_StrCmpT), 这个全局保留给
// 旧的运行期路径, 不再是判定入口。
int vb6_StrCmpT(const wchar_t* a, const wchar_t* b) {
    return vb6_TextCmp(a, b);
}

// §11.233 (第二百五十一刀): 二元比较的 VB6 口径 —— 按**两侧真实长度**逐字符比, 前缀相同则
// 长者大。真机读数 (.temp/k233p/P364b, 17 格):
//   C1 `"a" = "a "` False   C7 `"a" < "a "` True    (不补空格, 长度参与)
//   C3 `"a" = "a" & Chr$(0)` False   C4/C5/C13 同理 (NUL 是普通字符, 不是串尾)
//   C6 `Len(Chr$(0))` = 1   C11 `StrComp("a","a ",0)` = -1
// 旧实现走 wcscmp ⇒ 遇 NUL 截断, 上面那一族全错成 True。长度从 BSTR 头取 (两侧都是 BSTR,
// 发码侧已包过 vb6_BSTR_FromStr / CStr 族)。
int vb6_StrCmpL(const wchar_t* a, const wchar_t* b) {
    /* b907: NULL BSTR（vbNullString / 未赋值 String）不得替换成 L"" 再按 BSTR 读
     * 长度前缀 —— L"" 是普通宽字面量，没有 BSTR 的 4 字节长度头，读 [-1] 会越过
     * .rdata 页界 (vkListBox.GetFileKey 的 Case vbNullString ⇒ StrCmpL(NULL, NULL)
     * 实测 AV read @0x811000)。空档在下面直接按长度 0 处理。 */
    if (!a && !b) return 0;
    int32_t la = a ? vb6_BSTR_Len((BSTR)a) : 0;
    int32_t lb = b ? vb6_BSTR_Len((BSTR)b) : 0;
    int32_t n = la < lb ? la : lb;
    // 逐字符比 (不能 memcmp: 小端下高位字节先比, U+0100 vs U+00FF 会答反)。
    for (int32_t i = 0; i < n; i++) {
        if (a[i] != b[i]) return a[i] < b[i] ? -1 : 1;
    }
    if (la == lb) return 0;
    return la < lb ? -1 : 1;
}

// ============================================================
// 类支持: 实例分配/释放
// ============================================================

void* vb6_Alloc(size_t size) {
    void* p = calloc(1, size);  // calloc 自动清零 = VB6默认值初始化
    return p;
}

void vb6_Free(void* ptr) {
    free(ptr);
}

int32_t vb6_VariantToLong(vb6_VARIANT v) {
    switch (v.vt) {
        // C30-11 第六十三刀: Null 进 Long 提取 = **94**（VB6 口径）。这一枚是所有
        // “Variant → 整数”的形参站/长度站（Chr / Mid / Left / Right / Space / String /
        // InStr start 等）共用的那道门，Null 以前落 default 静默给 0。
        case vb6_vtNull:
            vb6_ErrRaise(94, vb6_BSTR_FromStr(L"VBA.Conversion"),
                         vb6_BSTR_FromStr(L"Invalid use of Null"));
            // C30-11 第八十六刀: 与 vb6_CStrStrict 同口径，给读侧一个可判的痕迹。
            // 否则 `Mid("abc", <Null>)` 会先报 94，再被 Mid 自己的 5 盖掉（真机是 94）。
            vb6_ConvFailMark();
            return 0;  /* 不可达 */
        case vb6_vtBoolean: return v.boolVal ? -1 : 0;
        case vb6_vtByte:    return (int32_t)v.bVal;
        case vb6_vtInteger: return (int32_t)v.iVal;
        case vb6_vtLong:    return v.lVal;
        case VT_I8:         return (int32_t)v.llVal;  /* Task #44: VT_I8 进 Long 按 C 截断语义 */
        /* ai/032 §6.6: 无符号两档 —— 同 C 截断语义 (UI8 以前落 default 答 0)。 */
        case (vb6_vartype)VT_UI4: return (int32_t)v.ulVal;
        /* ai/032 §6.9: SByte/UInteger 两档(此前被 _Generic 的 char:/wchar_t: 档接走成 VT_I4)。 */
        case (vb6_vartype)VT_I1:  return (int32_t)v.sbVal;
        case (vb6_vartype)VT_UI2: return (int32_t)v.usVal;
        case (vb6_vartype)VT_UI8: return (int32_t)v.ullVal;
        case vb6_vtSingle:  return (int32_t)round(v.fltVal);
        case vb6_vtDate:    return (int32_t)round(v.dblVal);  /* <vbeclipse>: VT_DATE 的数值面就是序列号 */
        case vb6_vtDouble:  return (int32_t)round(v.dblVal);
        /* 账 #305 §B143: Decimal 在这张表里没有档 ⇒ default 交 0，于是
         * `Dim i As Long` 接 CDec(5) 存进 0，而 `CDec(5) + 1` 交 1
         * (发码把它折成 vb6_VariantToLong(v)+1)。
         * 政策不新造：先经唯一出口 vb6_DecimalToR8 取数，再照本表对 double 的 round。
         * 判据只喂整数 Decimal —— 平局取整的口径还没人拍(§B77 那一格)。 */
        case vb6_vtDecimal: { double dv = 0.0; vb6_DecimalToR8(v, &dv); return (int32_t)round(dv); }
        case vb6_vtCurrency:return (int32_t)(v.cyVal / 10000);
        case vb6_vtDispatch: {
            // 账 #305 第五百零二刀: Variant 装 StdPicture 时进整数槽 = 取默认属性 Handle
            // (vkListBox.DrawItemIcon 的 `SelectObject SrcDC, Item.Icon`); 非 picture 仍答 0。
            void* h502 = vb6_PictureHandleIfPicture(v.pdispVal);
            return (int32_t)(intptr_t)h502;
        }
        case vb6_vtBSTR:    return (int32_t)vb6_Val(v.bstrVal);
        default:            return 0;
    }
}

// Variant → LongPtr (指针/句柄语义). 数值提取语义与 vb6_VariantToLong 一致,
// 但返回 intptr_t, 避免 x64 下把 64 位句柄/指针截断为 32 位.
intptr_t vb6_VariantToLongPtr(vb6_VARIANT v) {
    switch (v.vt) {
        case vb6_vtBoolean: return v.boolVal ? -1 : 0;
        case vb6_vtByte:    return (intptr_t)v.bVal;
        case vb6_vtInteger: return (intptr_t)v.iVal;
        case vb6_vtLong:    return (intptr_t)v.lVal;
        case vb6_vtSingle:  return (intptr_t)round(v.fltVal);
        case vb6_vtDate:    return (intptr_t)round(v.dblVal);  /* <vbeclipse>: 同上 */
        case vb6_vtDouble:  return (intptr_t)round(v.dblVal);
        case vb6_vtDecimal: { double dv = 0.0; vb6_DecimalToR8(v, &dv); return (intptr_t)round(dv); }  /* 账 #305 §B143: 同上 */
        case vb6_vtCurrency:return (intptr_t)(v.cyVal / 10000);
        case vb6_vtBSTR:    return (intptr_t)vb6_Val(v.bstrVal);
        case VT_I8:         return (intptr_t)v.llVal;
        case (vb6_vartype)VT_I1:  return (intptr_t)v.sbVal;   /* ai/032 §6.9: 此前被 char: 档接成 VT_I4 */
        case (vb6_vartype)VT_UI2: return (intptr_t)v.usVal;   /* ai/032 §6.9: 此前被 wchar_t: 档接成 VT_I4 */
        case (vb6_vartype)VT_UI4: return (intptr_t)v.ulVal;   /* ai/032 §6.6: 零扩展 */
        case VT_UI8: {      /* 位模式按无符号解释 */
            uint64_t uv;
            memcpy(&uv, &v.llVal, sizeof(uv));
            return (intptr_t)uv;
        }
        default:            return 0;
    }
}

// Fix 093a: Variant → Boolean (VB6 CBool 语义, True = -1). BSTR 先按
// "True"/"False" 文本判断, 其余按数值 != 0 (VB6 CBool 对数字非零即 True).
int16_t vb6_VariantToBool(vb6_VARIANT v) {
    switch (v.vt) {
        case vb6_vtBoolean:  return v.boolVal ? -1 : 0;
        case vb6_vtByte:     return v.bVal ? -1 : 0;
        case vb6_vtInteger:  return v.iVal ? -1 : 0;
        case vb6_vtLong:     return v.lVal ? -1 : 0;
        case VT_I8:          return v.llVal ? -1 : 0;  /* Task #44: LongLong/LongPtr 64 位 */
        case (vb6_vartype)VT_I1:  return v.sbVal ? -1 : 0;   /* ai/032 §6.9 */
        case (vb6_vartype)VT_UI2: return v.usVal ? -1 : 0;   /* ai/032 §6.9 */
        case (vb6_vartype)VT_UI4: return v.ulVal ? -1 : 0;   /* ai/032 §6.6: 非零即真 */
        case (vb6_vartype)VT_UI8: return v.ullVal ? -1 : 0;
        case vb6_vtSingle:   return v.fltVal != 0.0f ? -1 : 0;
        case vb6_vtDate:     return v.dblVal != 0.0 ? -1 : 0;  /* <vbeclipse>: 同上 */
        case vb6_vtDouble:   return v.dblVal != 0.0 ? -1 : 0;
        case vb6_vtDecimal: { double dv = 0.0; vb6_DecimalToR8(v, &dv); return dv != 0.0 ? -1 : 0; }  /* 账 #305 §B143: 非零即 True，本表口径 */
        case vb6_vtCurrency: return v.cyVal ? -1 : 0;
        case vb6_vtDispatch:
            // §11.276: 对象进真假站：真机 P325 C08/C16 两格都是 **True + 91/450**
            // （Nothing 也当真）。改前 Nothing 答 False、活对象答 True 但不报错。
            vb6_VariantRequireScalar(v);
            return -1;
        case vb6_vtBSTR:
            if (!v.bstrVal) return 0;
            if (_wcsicmp(v.bstrVal, L"true") == 0) return -1;
            if (_wcsicmp(v.bstrVal, L"false") == 0) return 0;
            return vb6_Val(v.bstrVal) != 0.0 ? -1 : 0;
        default:             return 0;  // Empty / Null / Error / 数组
    }
}

/* 账 #305 §B142: 槽里的 Decimal 先变成一枚合法的 OLE VARIANT(两份布局只在这里分岔)。
 * 交出去的是**副本**, 槽自己那块 CoTaskMem 谁也不借用, 所以调用侧的 VariantClear 不会碰它。
 * 账 #305 §B145: 这枚出口从 static 出来 —— 「往外读」那一族(出站的 vt 表) 与
 * 「Variant 算术」都要读同一份布局知识，第二份实现就是第二次踩同一个坑。 */
int vb6_DecimalAsVariant(vb6_VARIANT v, VARIANT *out) {
    if (v.vt != vb6_vtDecimal) return 0;
#ifdef _WIN64
    out->vt = VT_DECIMAL;
    /* 内联那一份是**同布局的匿名 struct**, 不是 DECIMAL 类型本身:
     * 直接赋值是 C2440「无法从”转换为“DECIMAL”」(报错里源类型是
     * 空的) —— 与台账 §B141 那段记的是同一条事实。所以这里按字节拷。 */
    memcpy(&out->decVal, &v.decVal, sizeof(DECIMAL));
    /* 标签在这里也补一次，与下面 x86 那臂同形：槽里可能住着「没带标签的 DECIMAL」
     * (浮点臂的 VarDecFromR8、或别处复制进来的) —— 不补 oleaut32 就静默答 0。
     * ⚠ 成员名按**这一侧的类型**写：`out->decVal` 是 SDK 的真 DECIMAL，标签叫 `wReserved`；
     * `vb6_DEC_VT` 那枚宏是给槽里那份同布局匿名 struct 用的(那里叫 `wReserved1`)，两头不许互套。 */
    out->decVal.wReserved = vb6_vtDecimal;
    return 1;
#else
    if (!v.pdecVal) return 0;
    /* x86 的 VARIANT 装 VT_DECIMAL 时**不走指针**: 那 16 字节整个被一枚 DECIMAL 盖住 ——
     * `wReserved` 压在 `vt` 上、`scale`/`sign` 在 `wReserved1` 上、`Hi32` 在 `wReserved2`+`wReserved3`
     * 上、`lo64` 正好落在数据区。上面那行宏注释里「wReserved 其实是 oleaut32 的 vt 标签」
     * 说的就是这一处重叠（实测：只填 `pdecVal` 时 oleaut32 把指针本身当成数值答出来）。
     * 所以整块按字节铺, 再把标签补成 VT_DECIMAL（老路造出来的那枚可能还是 0）。 */
    {
        DECIMAL d = *v.pdecVal;
        d.wReserved = vb6_vtDecimal;
        memcpy(out, &d, sizeof(d));
    }
    return 1;
#endif
}

/* 账 #305 §B144: 上面那枚出口的**反向一问** ——「手里这枚 OLE VARIANT 里的那 16 字节 DECIMAL
 * 住在哪」。两架构的答案都是**结构体的头**，分歧只在 SDK 怎么称呼它：x64 的 VARIANT 里
 * `decVal` 是与 `vt` 同起点的 union 成员(取 &v->decVal 就是取头)，x86 那枚 VARIANT 整个被
 * DECIMAL 盖住(头就是 v 本身)。§B144 量到的两处静默错(x64 把值放在 offset 8、x86 只交指针
 * ⇒ oleaut32 把地址当数值答出来)都是这一问被各自抄了一遍抄错的产物 —— 所以「往里读」
 * (FromComResult / FromStackVARIANT 两臂)与「服务端借用实参」今后只问这里，不再抄第二次。 */
DECIMAL *vb6_DecimalPtrFromVariant(const VARIANT *v) {
    if (!v || v->vt != VT_DECIMAL) return NULL;
#ifdef _WIN64
    return (DECIMAL *)&v->decVal;
#else
    return (DECIMAL *)v;
#endif
}

BSTR vb6_DecimalToBSTR(vb6_VARIANT v) {
    VARIANT src;
    VariantInit(&src);
    if (!vb6_DecimalAsVariant(v, &src)) return vb6_BSTR_FromStr(L"");
    /* 账 #305 §B224: 目的档 VT_BSTR 的换算走唯一出口(布尔答 True/False，不是 Automation 的 -1)。 */
    if (SUCCEEDED(vb6_ComChangeType(&src, &src, VT_BSTR))
            && src.vt == VT_BSTR && src.bstrVal) {
        BSTR r = src.bstrVal;   /* 把权抄给调用方(与其它 CStr 出口同口径), 所以不能 VariantClear */
        src.bstrVal = NULL;
        src.vt = VT_EMPTY;
        VariantClear(&src);
        return r;
    }
    VariantClear(&src);
    return vb6_BSTR_FromStr(L"");
}

int vb6_DecimalToR8(vb6_VARIANT v, double *out) {
    VARIANT src, dst;
    int ok = 0;
    if (out) *out = 0.0;
    VariantInit(&src);
    VariantInit(&dst);
    if (!vb6_DecimalAsVariant(v, &src)) return 0;
    if (SUCCEEDED(VariantChangeType(&dst, &src, 0, VT_R8)) && dst.vt == VT_R8) {
        if (out) *out = dst.dblVal;
        ok = 1;
    }
    VariantClear(&dst);
    VariantClear(&src);
    return ok;
}

double vb6_VariantToDouble(vb6_VARIANT v) {
    // §11.276: 对象值不能当数值用 —— Nothing ⇒ 91、活对象 ⇒ 450（真机 P325 C02/C03/C13）。
    // 改前这一档落 default 静默答 0，活对象那格还会拿错位字节当数值（C13 读到垃圾）。
    vb6_VariantRequireScalar(v);
    switch (v.vt) {
        case vb6_vtBoolean: return v.boolVal ? -1.0 : 0.0;
        case vb6_vtByte:    return (double)v.bVal;
        case vb6_vtInteger: return (double)v.iVal;
        case vb6_vtLong:    return (double)v.lVal;
        case VT_I8:         return (double)v.llVal;  /* Task #44: LongLong/LongPtr 64 位 */
        case (vb6_vartype)VT_I1:  return (double)v.sbVal;   /* ai/032 §6.9 */
        case (vb6_vartype)VT_UI2: return (double)v.usVal;   /* ai/032 §6.9 */
        case (vb6_vartype)VT_UI4: return (double)v.ulVal;   /* ai/032 §6.6 */
        case (vb6_vartype)VT_UI8: return (double)v.ullVal;
        case vb6_vtSingle:  return (double)v.fltVal;
        case vb6_vtDate:    return v.dblVal;  /* <vbeclipse>: 同上 */
        case vb6_vtDouble:  return v.dblVal;
        case vb6_vtCurrency:return vb6_CurrencyUnscale(v.cyVal);   /* §11.296: 不丢第 4 位小数 */
        case vb6_vtBSTR:    return vb6_Val(v.bstrVal);
        /* 账 #305 §B142: 以前这一档落 default ⇒ `CLng(CDec(5))` / `CDbl(CDec(5))` / `CInt(CDec(2.5))`
         * 全部静默答 0(三枚内置函数都是 vb6_×V 薄壳, 全部转调本函数, 所以一处漏答打掉三条)。
         * 取舍政策交给 oleaut32, 不自己写第二遍。 */
        case vb6_vtDecimal: { double dv = 0.0; vb6_DecimalToR8(v, &dv); return dv; }
        default:            return 0.0;
    }
}

BSTR vb6_VariantToString(vb6_VARIANT v) {
    return vb6_CStr(v);
}

// Fix 029: 从 Variant 中提取 SafeArray1D* (当 Variant 持有数组时).
// 用于调用点反向强制: callee 期望 vb6_SafeArray1D* 但实参是 vb6_VARIANT.
// 未分配数组的占位描述符 (cDims=0, 见 vb6rtl_array.c 的 vb6_SaUninitPlaceholder)
// 在一切提取/边界站都按「未分配」处理, 与既有 parray==NULL 同口径。
// 判据写成内联式而不是 static 辅助函数: check_owned_temp_keeps 的 K5 表把
// 「parray 交给未知所有权的函数」当成脱靶口, 新辅助函数会让这三行从提名面消失
// (实测 2026-12-07 漂移 3 行, 与语义无关)。
struct vb6_SafeArray1D* vb6_VariantToSafeArray1D(vb6_VARIANT v) {
    if ((v.vt & vb6_vtArray) && v.parray && v.parray->cDims != 0) {
        return v.parray;
    }
    /* Variant 不持有数组时返回 NULL (与 VB6 行为一致; 调用方需 NULL 检查) */
    return NULL;
}

// 账 #305 §B172 (第七十刀): UBound/LBound 的变体实参站。
//   真 VB6 IDE 读数 (2026-11-19 实测): `UBound(nv)` / `UBound(Empty)` / `UBound(nv5)`
//   三格 (nv=Null, nv5 装 5) 全是 **13 Type mismatch**, 而 C3 走上面那枚宽松提取 ——
//   非数组一律交回 NULL, 再由 UBound 报 **9 Subscript out of range**。
//   宽松版不能就地改: 它还被「Variant 里的 Byte()/PropertyBag」等路径当作探测用
//   (vb6_VariantToByteArray 的注释、vb6_Filter 的源探测)。所以另开一枚**严格**提取,
//   只在 UBound/LBound 的变体实参站用: 不是数组 (含 Null / Empty / 标量) ⇒ 抛 13。
//   注意**真数组但未分配**不走这里: 那条路首参是数组本体, 不进变体站, 仍旧 9 (口径未动)。
struct vb6_SafeArray1D* vb6_VariantToSafeArray1DStrict(vb6_VARIANT v) {
    /* 账 §11.180 (第一百九十七刀): vt 说「数组」而载体 NULL = **真数组但未分配**
       （装箱口 vb6_VariantArrayTyped 给的就是这一形，P233 A1..A8）。真机对它报 **9**
       而不是 13（`UBound(Empty)` 那一族才是 13，见上一段）。所以交回 NULL，让
       vb6_UBound/LBound 自己走 `!safeArray` 那一支抛 9。 */
    if ((v.vt & vb6_vtArray) && (!v.parray || v.parray->cDims == 0)) return NULL;
    if ((v.vt & vb6_vtArray) && v.parray) {
        return v.parray;
    }
    // 抛完 13 **必须交回一枚能用的空描述符**，不能交 NULL。
    //   理由（实测踩到）: vb6_ErrRaise 在 `On Error Resume Next` 下**只记号不跳转**
    //   （见 vb6rtl.c 的 `if (vb6_err_resume_next) return;`），于是本函数会继续返回。
    //   返回 NULL 的话调用方 vb6_UBound 自己又抛一个 **9**，把刚记下的 13 盖掉 ——
    //   探针实测 D1..D4 全报 err=9 正是这条。交回空 1D 描述符（cDims=1 + 本 RTL 标记、
    //   uBound=-1）后 UBound/LBound 直接读边界值、不再发错，Err 保住 13。
    static struct vb6_SafeArray1D vb6_saStrictEmpty1D = {
        1,                     /* cDims   */
        VB6_SA1D_FFEATURES,    /* fFeatures (C3 标记, vb6_SaIs1D 认它) */
        (int32_t)sizeof(vb6_VARIANT), /* elemSize */
        vb6_sa_variant,        /* elemType */
        NULL,                  /* data     */
        0,                     /* count    */
        0,                     /* lBound   */
        -1,                    /* uBound   */
        0                      /* isDynamic */
    };
    vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Type mismatch"));
    return &vb6_saStrictEmpty1D;
}

// §11.251 (第二百六十九刀): Join 的变体实参站。
//   两件事在**实参形状**上就分得开，所以不必让 RTL 猜：
//     ① 非数组（Null / Empty / 标量 / 字符串）：真机 b269 J01..J04、J19 全报 **13**；
//     ② 真数组但未分配（vt 带阵列位、parray 为 NULL）：交回 NULL，vb6_Join 答 ""（b274 K2/K3）。
//   这里只接 ①。交 NULL 而不是空描述符的理由：vb6_Join 的 `!arr` 那一支就是 ②，
//   而 ① 已经先把 13 记下（On Error Resume Next 下 raise 只记号），交回的空串不会盖掉它。
struct vb6_SafeArray1D* vb6_VariantToSafeArray1DJoin(vb6_VARIANT v) {
    if ((v.vt & vb6_vtArray) && v.parray && v.parray->cDims != 0) return v.parray;
    if (v.vt & vb6_vtArray) return NULL;   /* 真数组未分配 ⇒ 交给 vb6_Join 答 "" */
    vb6_ErrRaise(13, vb6_BSTR_FromStr(L"VBA.Information"),
                 vb6_BSTR_FromStr(L"Type mismatch"));
    return NULL;
}

// Fix 029: vb6_VariantToObject 的右值兼容版本.
// vb6_VariantToObject 接受 vb6_VARIANT* (要求实参左值), 而调用点包装的实参
// 经常是函数返回值 (vb6_VariantArrayGet(...) 等) 无法取址. 这里提供按值版本.
void* vb6_VariantToObjectVal(vb6_VARIANT v) {
    if (getenv("C3_IV_TRACE")) {
        fprintf(stderr, "[V2O] vt=%d pdisp=%p\n", (int)v.vt, v.pdispVal);
        fflush(stderr);
    }
    if (v.vt == vb6_vtDispatch || v.vt == vb6_vtUnknown) return v.pdispVal;
    return NULL;
}

// 账 #305 §B165 (第五十四刀): 「这一格里哪些档是**带权的**、谁分配谁释放」—— 值档的那一对出口。
// 改前这一问住两遍(Clear 里 rev11 那三行 + Assign 里 rev16 那一段)，而夹在中间的
// vb6_VariantCopy 压根不认 Decimal 那一档 ⇒ 任何「只 Copy 不 Assign」的路径在 x86 上都是把
// src 那 16 字节的**指针**搬进 dst，两边各 Clear 一次就是二次 free。这一刀把两遍合成一遍。
// 按这一条还能推出另两处调点也坏(vb6rtl_array.c 的 Variant 数组整体赋值、vb6rtl_date.c 的
// vb6_ArraySetVariant)，但 A/B 量不出来: 改前(k52 那台)与改后 x64/x86 四份读数逐字节相同(§B165)
// —— 它们是纸面隐患，不是本刀的靶子。量到真坏的是宿主环: 摘掉这一对里的 DECIMAL
// 分配，x86 当场 0xC0000374(负控 B)。
// ⚠ 对象那一档刻意不在这对出口里: 加减引用是下面两枚的事(Copy 加 / Clear 放，两枚都用
// vb6_ComIsDispatchable 判据，裸 HWND 与伪 vtable 一律跳过)。宿主环只问这一对，于是它存的
// 对象照旧借用不计数 —— 与改前一字不差，见 vb6_Host_FromWinVariant。
void vb6_VariantValueFree(vb6_VARIANT* v) {
    if (!v) return;
    /* 账 §11.179 (第一百九十六刀): 1D 数组的**私有副本** (装到里时的 OWNED 标记)
       随持有者一起走。借用档 (静态数组载体 / control array / COM 归化那一枚) 标记不同,
       一个字节不动 —— 否则会把别人的描述符 free 掉。
       ⚠ 必须先问 vt 的阵列位: x64 的 VARIANT 是个联合, `parray` 与 iVal/lVal 同槽,
       非数组档的 parray 是**秩值本身** (VariantInt(7) 的 parray == 7), 直接当指针读就是 AV。 */
    if ((v->vt & vb6_vtArray) && v->parray && vb6_SaIs1DOwned(v->parray)) {
        void* dead = v->parray;
        v->parray = NULL;
        vb6_SafeArrayDestroy1D((vb6_SafeArray1D*)dead);
    }
    if (v->vt == vb6_vtBSTR && v->bstrVal) {
        vb6_BSTR_Free(v->bstrVal);
        v->bstrVal = NULL;
    }
#ifndef _WIN64
    /* x86 的 DECIMAL 由 pdecVal 指向外部缓冲, 需释放 (原 rev11 住在这里) */
    if (v->vt == vb6_vtDecimal && v->pdecVal) {
        /* 探针 C3_FREE_GUARD=1: 这格是 x86 专属且直接进堆释放 —— McListBox 的
         * 残留崩溃是 x86 专属的 RtlFreeHeap 读野块头（指针页对齐|3），先把这格
         * 的入参打出来，并挡住 HeapValidate 不认的指针。 */
        if (getenv("C3_FREE_GUARD")) {
            void* pd = (void*)v->pdecVal;
            int ok = HeapValidate(GetProcessHeap(), 0, pd);
            fprintf(stderr, "[FREEGUARD-DEC] pdec=%p ok=%d\n", pd, ok);
            fflush(stderr);
            if (!ok) { v->pdecVal = NULL; v->vt = vb6_vtEmpty; return; }
        }
        CoTaskMemFree(v->pdecVal);
        v->pdecVal = NULL;
    }
#endif
}

// src 的值档拷进 dst: BSTR 另分配一只、x86 的 DECIMAL 另分配一只。**不动 dst 的旧值**
// (既有契约: vb6rtl_array.c 明写「必须清空(而非 Clear)后再 VariantCopy」)，对象档只搬指针。
void vb6_VariantValueCopy(vb6_VARIANT* dst, const vb6_VARIANT* src) {
    if (!dst || !src) return;
    *dst = *src;  // 浅拷贝
    /* 账 §11.179 (第一百九十六刀): 数组档也要「值拷贝」—— 真机 M3 是 r1=11 / r2=77:
       两枚 Variant 各持一份描述符, 写一边不动另一边。所以副本再拷一份 (带 OWNED 标记),
       两边的销毁权各自独立。ND 仍借用 (与装箱口 vb6_VariantArrayCopy 同一道背账)。 */
    if ((src->vt & vb6_vtArray) && src->parray && vb6_SaIs1D(src->parray)) {
        vb6_SafeArray1D* c = vb6_SaClone1D((const vb6_SafeArray1D*)src->parray);
        if (c) dst->parray = (struct vb6_SafeArray1D*)c;
    }
    if (src->vt == vb6_vtBSTR && src->bstrVal) {
        dst->bstrVal = vb6_BSTR_FromBSTR(src->bstrVal);
    }
#ifndef _WIN64
    /* x86 的 DECIMAL 由 pdecVal 指向外部缓冲: 上面只搬了指针, 这里必须另分配一只,
       否则 src 的宿主释放时会把 dst 手里的同一块 free 掉 (二次 free)。
       账 #305 §B165: 这一段原本只住在 vb6_VariantAssign 里, 现在住在这一问的唯一出口。 */
    if (src->vt == vb6_vtDecimal && src->pdecVal) {
        DECIMAL* p = (DECIMAL*)CoTaskMemAlloc(sizeof(DECIMAL));
        if (p) { *p = *src->pdecVal; dst->pdecVal = p; }
        else   { dst->vt = vb6_vtEmpty; dst->pdecVal = NULL; }
    }
#endif
}

// P8.4: Variant清理 - 释放内含BSTR等资源
void vb6_VariantClear(vb6_VARIANT* v) {
    if (!v) return;
    vb6_VariantValueFree(v);   /* 值档: BSTR + (x86)DECIMAL —— 口径只住那一枚出口 (§B165) */
    // 释放IDispatch指针
    if ((v->vt == vb6_vtDispatch || v->vt == vb6_vtUnknown) && v->pdispVal) {
        vb6_ReleaseObject(&v->pdispVal);
        v->pdispVal = NULL;
    }
    v->vt = vb6_vtEmpty;
}

// §11.275 (第二百九十三刀): `Set <Variant 容器> = Nothing` 的落点（真机 P323 A2..A11）。
// 先放旧载体（BSTR/Dispatch），再写成 **vtDispatch + 空指针** —— VB6 里 Nothing 是
// 「对象变量不指向任何对象」，不是 Empty：VarType=9、IsEmpty=False、IsObject=True、
// `v Is Nothing`=True、TypeName="Nothing"、`Error v`=91（改前四格全反）。
// 不取引用：vb6_VariantObject 那条会 AddRef，Nothing 没有对象可添。
// Clear → SetNothing 的顺序不能反：旧值若是 Dispatch/BSTR，先写 vt 就漏放。
void vb6_VariantSetNothing(vb6_VARIANT* v) {
    if (!v) return;
    vb6_VariantClear(v);
    v->vt = vb6_vtDispatch;
    v->pdispVal = NULL;
}

// §11.276 (第二百九十四刀): 对象值进标量站的那一问。真机 P325 十七格：
//   Nothing ⇒ 91、活对象 ⇒ 450（每一站都是这个对）；值仍交回空档（0 / "" / False）。
// 只给「取值」的站用（数值 / 字符串 / Len / 真假 / 赋值）；问身份的
// IsObject / VarType / TypeName / IsEmpty / IsNull / IsNothing 不走这一间。
void vb6_VariantRequireScalar(vb6_VARIANT v) {
    if (v.vt != vb6_vtDispatch) return;
    if (v.pdispVal == NULL) { vb6_ErrRaise(91, NULL, NULL); return; }
    vb6_ErrRaise(450, NULL, NULL);
}

// ============================================================
// §11.278 (第二百九十六刀): `Let v2 = v` 的读值闸。
// 真机 P327（VB6Mini）三格：
//   K07 `v2 = 7: Set v = Nothing: v2 = v` ⇒ v2 仍 7，err **91**
//   K08 同形但 v 是活 Collection              ⇒ v2 仍 7，err **450**
//   K09 `Let v2 = v`（显式 Let，v = Nothing）   ⇒ v2 仍 7，err **91**
// 即：右值持有对象时**目标槽一个字都不写**。控制流在 C3 里是「报错后继续」，
// 所以闸必须与写入分开：本出口答 0 时调用方整句跳过（发码侧把它包在 if 里）。
// 只给 Let（值语义）那一族用 —— `Set v = o` 走 vb6_VariantAssign，不过这一间
// （在 vb6_VariantAssign 里拦会误伤 For Each / Set / Dictionary 取项，见 §11.276）。
int vb6_VariantLetOK(vb6_VARIANT v) {
    if (v.vt != vb6_vtDispatch) return 1;
    vb6_VariantRequireScalar(v);
    return 0;
}

// 账 #305 第五百零二刀: §11.278 的 `Let v2 = v` 闸在 RHS 是「带默认属性的对象」
// (典型: StdPicture → 默认属性 Handle) 时不能一刀报 450 —— 真机 Let 取默认属性值。
// 这里先把临时副本就地归一成默认值 (Long 句柄 / 默认成员结果)，返回 0 时已按
// 91 (Nothing) / 450 (活对象无默认成员) 抛错，调用方的 if 跳过赋值。
int vb6_VariantLetPrepare(vb6_VARIANT* v) {
    if (!v) return 0;
    if (v->vt != vb6_vtDispatch) return 1;
    if (v->pdispVal == NULL) { vb6_ErrRaise(91, NULL, NULL); return 0; }
    void* picHandle = NULL;
    if (vb6_PictureTryHandle(v->pdispVal, &picHandle)) {
        /* b990: StdPicture.Handle 是句柄 (x64 64 位). 与 App.hInstance 同一口径:
           x64 走 VT_I8, x86 保持 VT_I4 (TypeName 两档都答 "Long")。 */
#if defined(_WIN64) || defined(__x86_64__)
        v->vt = (vb6_vartype)VT_I8;
        v->llVal = (LONGLONG)(intptr_t)picHandle;
#else
        v->vt = vb6_vtLong;
        v->lVal = (int32_t)(intptr_t)picHandle;
#endif
        return 1;
    }
    extern const wchar_t* vb6_ClassDefaultMemberOf(void* obj);
    extern void* vb6_ComGetProp(void* disp, const wchar_t* propName);
    extern void* vb6_ComGetDefaultValue(void* disp);
    const wchar_t* defName = vb6_ClassDefaultMemberOf(v->pdispVal);
    if (defName && defName[0]) {
        void* r = vb6_ComGetProp(v->pdispVal, defName);
        if (r) {
            vb6_VARIANT got = vb6_VariantFromComResult(r);
            *v = got;   /* 接管默认值 (不 Clear 借用别名) */
            return 1;
        }
    }
    void* dv = vb6_ComGetDefaultValue(v->pdispVal);
    if (dv) {
        vb6_VARIANT got = vb6_VariantFromComResult(dv);
        *v = got;
        return 1;
    }
    vb6_ErrRaise(450, NULL, NULL);
    return 0;
}
// ============================================================
// §11.277 (第二百九十五刀): **静态 Object 变量**进取值站。
// 真机 P326 十五格：Nothing（NULL 指针）⇒ **91**、活对象 ⇒ **450**，两者都交回空档
// （0 / False / ""），而 `If obj Then` 在两种情况下都走**真**分支（与 Variant 那一刀
// 同形）。IsObject / TypeName 等问身份的站不走这一间。
// 分四档只因 C 返回型不同；口径同一个（先抛再答 0）。
void vb6_ObjectRequireScalar(void* p) {
    if (p == NULL) { vb6_ErrRaise(91, NULL, NULL); return; }
    vb6_ErrRaise(450, NULL, NULL);
}

int32_t vb6_ObjectScalarLong(void* p) { vb6_ObjectRequireScalar(p); return 0; }
double  vb6_ObjectScalarDouble(void* p) { vb6_ObjectRequireScalar(p); return 0.0; }
// 真假站：先报错，再答 **真**（真机 G08/G09 两格都是 x=1）。
int32_t vb6_ObjectScalarBool(void* p) { vb6_ObjectRequireScalar(p); return -1; }
int32_t vb6_ObjectScalarLen(void* p) { vb6_ObjectRequireScalar(p); return 0; }
// §11.279 (第二百九十七刀): 串那两站（Hex/Oct）—— 真机 P330 A03–A06：报 91/450 之后
// 交回的是**空串**（不是 "0"）。
BSTR vb6_ObjectScalarStr(void* p) {
    vb6_ObjectRequireScalar(p);
    return vb6_BSTR_FromStr(L"");
}

// §11.284 (第三百零二刀): **Variant 目标**上的对象值槽 —— 真机 P340 G09–G16：
//   `v = c.Prop` / `v = GetObj()`（**不带 Set**）：Nothing ⇒ **91**、活对象 ⇒ **450**，
//   而且目标被**清成 Empty**（G13 预置 v=7 也变空，vt=0）；`Set v = …` 那一档才是
//   vt=9 + err=0（G11/G12）。旧形 `v = vb6_VariantFromValue(<void*>)` 两档都静默 vt=9。
vb6_VARIANT vb6_ObjectScalarVariant(void* p) {
    vb6_ObjectRequireScalar(p);
    return vb6_VariantEmpty();
}

/* §11.285 (第三百零三刀): **裸对象变量**（`v = lObj`，不带 Set）。
 * 真机 P341/P343（VB6Mini）：
 *   v=7 + nObj(Nothing)        ⇒ 91，目标**保持** 7（P341 G01 / P343 K07）
 *   v=7 + lObj(活 Collection)  ⇒ 450，目标**保持** 7（P341 G02 / P343 K04）
 *   有默认成员的活对象         ⇒ 目标换成默认成员的值、err=0（P343 K01: As Object 档 42）
 *   `v = Nothing` 字面量       ⇒ 目标先清成 Empty 再报 91（P341 G09）
 * 与 §11.284 的 Property Get 槽正相反：那一站 Raise 前**先清目标**（vt=0），
 * 这一站 Raise 时目标一个字都不写。C=0 时也不碰目标（由调用点决定要不要先清）。
 * 默认成员那一问走 vb6_ComGetDefaultValue：宿主伪对象（Collection/工程类）答 NULL ⇒ 450，
 * 真 IDispatch 的 DISPID_VALUE 答值 ⇒ 换目标（真机 K01 的 42 就靠这一手）。 */
void vb6_ObjectBareVariant(vb6_VARIANT* t, void* p) {
    if (!t) return;
    if (!p) { vb6_ErrRaise(91, NULL, NULL); return; }
    {
        /* §11.285（续）: 工程类实例的默认成员走宿主登记面 —— EXE 不发 coclass 方法表，
         * 也没有 DISPID_VALUE 通道；真机 P342 G01 / P343 K01 在这一形上取回 42。 */
        extern const wchar_t* vb6_ClassDefaultMemberOf(void* obj);
        extern void* vb6_ComGetProp(void* disp, const wchar_t* propName);
        const wchar_t* defName = vb6_ClassDefaultMemberOf(p);
        if (defName && defName[0]) {
            void* r = vb6_ComGetProp(p, defName);
            if (r) {
                vb6_VARIANT got = vb6_VariantFromComResult(r);
                vb6_VariantAssign(t, got);
                vb6_VariantClear(&got);
                return;
            }
        }
    }
    {
        extern void* vb6_ComGetDefaultValue(void* disp);
        void* dv = vb6_ComGetDefaultValue(p);
        if (!dv) { vb6_ErrRaise(450, NULL, NULL); return; }
        {
            vb6_VARIANT got = vb6_VariantFromComResult(dv);
            vb6_VariantAssign(t, got);
            vb6_VariantClear(&got);
        }
    }
}

// §11.282 (第三百刀): 晚绑定**成员读**的接收者闸。
// 真机 P334 E02/E09：`Abs(nObj.Count)` / `nObj.Count + 1`（nObj = Nothing）报 **91**，
// 目标 n/d 一个字都不写；同一批 E01/E10/E11 里活对象的 `.Count` 读得干净（0 / "0"）。
// 所以这一闸只判「有没有设」，与值站那两档（91/450）分开 —— 活对象在这里照常放行。
void* vb6_ObjectRequireSet(void* p) {
    if (p == NULL) vb6_ErrRaise(91, NULL, NULL);
    return p;
}

// P8.4: Variant深拷贝 - 复制BSTR等需要独立所有权的资源
void vb6_VariantCopy(vb6_VARIANT* dst, const vb6_VARIANT* src) {
    if (!dst || !src) return;
    vb6_VariantValueCopy(dst, src);   /* 值档: BSTR/(x86)DECIMAL 另分配 (§B165) */
    // Dispatch需要AddRef
    if ((src->vt == vb6_vtDispatch || src->vt == vb6_vtUnknown) && src->pdispVal) {
        // Fix <vbeclipse>: 原先注释自认 "COM AddRef would go here; just copy pointer" ——
        // 但 vb6_VariantClear 会对 vb6_vtDispatch 调 vb6_ReleaseObject, 所以浅拷贝 + 双方各
        // Clear 一次 = 过度释放 (0xC0000374)。与 vb6_VariantObject 同口径补 AddRef,
        // 使「每个持有 Variant 的槽位各自持有一份引用」成立。
        dst->pdispVal = src->pdispVal;
        vb6_ComAddRefDispatch(dst->pdispVal);
    }
}

// Fix <vbeclipse> rev16: Variant **槽位赋值**("接管"语义) —— 先释放 dst 旧内容, 再把
// src 的值深拷贝进去。与 vb6_VariantCopy 的唯一区别就是那句 Clear; BSTR 另分配 /
// Dispatch AddRef / x86 DECIMAL 另分配全部复用同一口径, 保证"每个槽各自持有一份
// 所有权"成立。
//
// 为什么必须深拷贝: 原先 Variant 数组元素赋值发的是
//   `slot = vb6_VariantFromValue((*Item))`
// 而 vb6_VariantFromValue 对 vb6_VARIANT 走 _Generic 的 vb6_VariantIdentity ——
// 纯结构体浅拷贝, 槽与调用方实参**共用同一只 BSTR / 同一个 Dispatch**。调用方
// (ByRef Variant 形参的宿主) 下一次 vb6_VariantClear(&v) 就把它 free 掉, 随后
// 同尺寸分配又复用那个地址 ⇒ 每个槽都读出"最后一次写入的值"。
// 实测 tests/ve_list (工程内 List.cls 形态): idx=0/1/2 全答 "Gamma", 按 key 也全答
// "Gamma"; 真工程 play78: Folder.Views.Item(0) 取回 1 字符垃圾 →
// m_Views.Item(<垃圾>) 落空 → NULL 解引用 (av read 0x4 @ vb6_View_prop_get_ViewId)。
// 对照: 同一份代码里的 m_Keys (String 数组) 走 vb6_BSTR_Assign 深拷贝, 所以它一直是对的。
void vb6_VariantAssign(vb6_VARIANT* dst, vb6_VARIANT src) {
    if (!dst) return;
    vb6_VariantClear(dst);
    vb6_VariantClear(dst);        /* 释放旧值 (BSTR / Dispatch / x86 DECIMAL) */
    vb6_VariantCopy(dst, &src);   /* *dst = src + BSTR 另分配 / Dispatch AddRef / x86 DECIMAL 另分配 */
}

// ============================================================
// 错误处理 (MVP: 全局标志 + setjmp/longjmp)
// ============================================================

// 全局Err对象
typedef struct vb6_ErrObject {
    int32_t number;
    BSTR description;
    BSTR source;
    // §11.219 (第二百三十六刀): HelpFile / HelpContext 也是 Err 对象上真有的两格。
    // 真机 .temp/k227p/P331：赋值能存能读（B1）、`Err.Raise` 缺参时保留（B2）、
    // `Err.Clear` 才清（B3）、五参 `Err.Raise` 直接设这两格（B4）。
    BSTR helpFile;
    int32_t helpContext;
    // Fix <vbeclipse> 2026-10-06: Err.LastDllError 快照 —— DLL 调用返回那一刻的
    // GetLastError(), 由 vb6_ErrSetLastDllError 在调用点捕获; 访问 Err.LastDllError
    // 返回此快照, 而非访问那一刻的 GetLastError() (中间 RTL/打印会重置 last-error)。
    int32_t lastDllError;
} vb6_ErrObject;

static vb6_ErrObject vb6_err = {0};

// b988: VBA.Calendar global property (0 = vbCalGreg, 1 = vbCalHijri). Codegen
// lowers both `VBA.Calendar` and `VBA.DateTime.Calendar` to this global.
int32_t vb6_VBA_Calendar = 0;

// 全局错误处理状态 (由cgen生成的代码直接使用)
int32_t vb6_err_resume_next = 0;
int32_t vb6_err_jmp_active = 0;
void* vb6_err_handler_label = NULL;

// 错误跳转缓冲区 (支持On Error GoTo label)
#include <setjmp.h>
jmp_buf* vb6_error_jmp_ptr = NULL;
int32_t vb6_error_jmp_set = 0;
// b731 (第三十刀): **落点的台账深度戳** —— 装这枚落点那一刻的台账深度。
//   与 vb6_error_jmp_ptr **平行**进出: 装帧时打戳 (vb6_err_landing_stamp)、
//   随 Save/Restore/GoToZero 一起存一起还原。
//   为什么要它 (b729 §六·次 / b730 §五 的定调): 台账的弹栈原先只能按**值匹配**
//   「栈顶那一格装的 jmp_ptr == 落点」才弹 ⇒ 弹的是一段**巧合**的连续段。
//   有了深度戳, 「这一跳跨过去的那几格」就是**装帧时台账深度之上**的那几格 ——
//   编译器/运行期已知的事实, 不必再猜。
//   -1 = 未知 (手工装的落点 / 旧的发码) ⇒ 弹栈退回 b725 的值匹配兜底。
int32_t vb6_error_jmp_depth = -1;

// P14.1.2: Resume恢复点跟踪
int32_t vb6_err_resume_point = 0;
int32_t vb6_err_resume_next_point = 0;
int32_t vb6_err_dispatch = 0;
int32_t vb6_err_in_handler = 0;
// §11.249 (第二百六十七刀): 「未结的异常」状态（见 vb6rtl_array.h 的声明注）。
int32_t vb6_err_active = 0;

// P12.3: On Error嵌套栈 — 保存/恢复错误处理状态
typedef struct vb6_ErrFrame {
    jmp_buf* jmp_ptr;
    int32_t jmp_set;
    int32_t jmp_active;
    int32_t resume_next;
    int32_t resume_point;          // P14.1.2
    int32_t resume_next_point;     // P14.1.2
    int32_t in_handler;            // P14.1.2
    int32_t active;                // §11.249: 未结异常随帧进出
    // b725 (b723/b724 续): **帧号 + 压栈时的栈指针**。
    //   · id: 每一格一个递增号 ⇒ 台账里能指名「弹错格」弹的是哪一格、
    //     它是哪一次压进去的（老格子还是本过程自己那一格）。
    //   · sp: **压这一格时**的栈指针（_AddressOfReturnAddress() ≈ 调用 SaveErrState
    //     那一刻的 SP）⇒ 与落点帧的 saved RSP 一比, 能判这格是不是「比落点更深」
    //     (= 被 longjmp 跨过去的那几格)。
    //     注: 它是**近似值** —— 同一调用点的兄弟调用会取到同一个值 ⇒ 不能当唯一钥匙
    //       （候选「按 SP 认领自己那一格」因此不成立）。
    uint32_t id;
    ULONG_PTR sp;
    // b726: **谁压的这一格** —— 压栈那一刻的调用点返回地址 (发码出来的那条
    //   `call vb6_SaveErrState` 之后的第一条指令地址) ⇒ 落在**用户过程**的代码里
    //   ⇒ 可对 .map 符号化 ⇒ 「这一格是哪个过程压的」一眼可见。
    //   注: 与 sp 一样是**绝对地址** (ASLR 之后) ⇒ 符号化前要先减模块基址;
    //     台账里另打 by_rva / push_by_rva (已减基址) 免得再自己推一遍。
    ULONG_PTR by;
    // b731: 这一格存的那份全局状态里的**落点深度戳** (与 vb6_error_jmp_depth 平行)。
    //   口径: 压这一格时, 当刻活动的那枚落点的深度戳 = **这一格自己的下标**
    //   (压它的那个过程自己那一格的下标 + 1 = 活动落点的深度)。
    //   ⇒ 弹栈/自愈时, 拿这一格就能把「全局落点」连同它的深度戳一起还原回去。
    int32_t jmp_depth;
} vb6_ErrFrame;

static vb6_ErrFrame vb6_err_stack[VB6_ERR_STACK_SIZE];
static int32_t vb6_err_stack_top = 0;
static uint32_t vb6_err_frame_seq = 0;   // b725: 帧号发号器

// b725: 错误帧台账的开关。C3_ERR_TRACE=1 时开; 缓存在静态里 (进程内不变),
// 免得在「每个带 On Error 的过程入口」这种热路径上反复问一次环境变量。
static int vb6_err_ledger_on(void) {
    static int cached = -1;
    if (cached < 0) {
        cached = (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0) ? 1 : 0;
    }
    return cached;
}

// b725: 解一枚 jmp_buf 里的 saved RIP / saved RSP。
// 偏移是**实测**的 (tools/jmpbuf/jmpbuf_probe.c, 与 MSVC <setjmp.h> 的
// _JUMP_BUFFER 一致): x64 saved Rip@0x50 / Rsp@0x10; x86 Eip@0x14 / Esp@0x10。
// 这枚帧可能已经失效 ⇒ 读它用 __try 兜住 (读不到就报 0)。
static void vb6_err_jmp_info(void* jb, unsigned long long* eip, unsigned long long* sp) {
    unsigned long long e = 0, s = 0;
    *eip = 0; *sp = 0;
    if (!jb) return;
    __try {
#if defined(_M_X64)
        e = (unsigned long long)*(const unsigned __int64*)((unsigned char*)jb + 0x50);
        s = (unsigned long long)*(const unsigned __int64*)((unsigned char*)jb + 0x10);
#elif defined(_M_IX86)
        e = (unsigned long long)*(const unsigned long*)((unsigned char*)jb + 0x14);
        s = (unsigned long long)*(const unsigned long*)((unsigned char*)jb + 0x10);
#endif
    } __except (EXCEPTION_EXECUTE_HANDLER) { e = 0; s = 0; }
    *eip = e; *sp = s;
}

// b726: 本 exe 的模块基址 —— 台账里 RVA 的口径 (ASLR 后的绝对地址 - 基址 = RVA)。
// 缓存: 进程内不变, 且这条路径只在 C3_ERR_TRACE=1 时才走。
static ULONG_PTR vb6_err_module_base(void) {
    static ULONG_PTR cached = 0;
    if (!cached) cached = (ULONG_PTR)GetModuleHandleA(NULL);
    return cached;
}

// b726: 绝对地址 → RVA。取不到基址 / 地址不在镜像之上就报 0 (别编一个假 RVA)。
static unsigned long long vb6_err_rva(unsigned long long abs) {
    unsigned long long base = (unsigned long long)vb6_err_module_base();
    if (!abs || !base || abs <= base) return 0;
    return abs - base;
}

// b726: 解「调用点返回地址」。
//   ra_slot 必须是**调用方在同一帧里**取的 _AddressOfReturnAddress() —— 那是
//   「返回地址在栈上那个格子」的地址; 这里只做解引用, 拿到**调用者**在 call 之后
//   接着执行的那条指令的地址 (⇒ 落在发码出来的那个 VB6 过程里 ⇒ 可对 .map 符号化)。
//   若在辅助函数里自己取 _AddressOfReturnAddress(), 拿到的是**辅助函数**自己的返回
//   地址 (指回 RTL 内部) ⇒ 没有意义 ⇒ 所以必须由调用方把那个格子传进来。
static unsigned long long vb6_err_site_of(void* ra_slot) {
    unsigned long long v = 0;
    if (!ra_slot) return 0;
    __try { v = (unsigned long long)*(void**)ra_slot; }
    __except (EXCEPTION_EXECUTE_HANDLER) { v = 0; }
    return v;
}

// b726: 台账一行。**三个 SP 别混**:
//   eip / sp = 这一格**所装那枚帧**的 saved RIP / saved RSP (从那枚 jmp_buf 里读的)
//              ⇒ sp 是「帧自己的」SP, 拿来跟同一次 raise 的 landing rsp 对比;
//              eip 可对 .map 符号化 ⇒ 「这一格是哪个过程压的」一眼可见。
//   push_sp  = **压这一格时**的栈指针 (fr->sp, 取自 _AddressOfReturnAddress(),
//              ≈ 调用 SaveErrState 那一刻的 SP) ⇒ 拿来判「这一格压的时候栈有多深」。
//              注: 它是**近似值** —— 同一调用点的兄弟调用会取到同一个值
//              ⇒ 不能当唯一钥匙用 (候选「按 SP 认领自己那一格」因此不成立)。
//   by / by_rva = **本次动作**的调用点返回地址 (谁压的 / 谁弹的 / 谁关的闸) 与它的
//              RVA ⇒ 台账从此是**完整审计链**: 错误栈的每一次变动都能指名是哪个过程干的。
//   push_by / push_by_rva = 这一格**被压进去时**的调用点返回地址 (= 这一格的主人)
//              与它的 RVA。push 行上 by == push_by; pop / gotozero 行上二者不同
//              ⇒ 一眼看出「弹的是谁压的」。
//   global_before / global_after = 抄全局落点 (vb6_error_jmp_ptr) 前后的两个值。
static void vb6_err_ledger(const char* what, const vb6_ErrFrame* fr, int32_t idx,
                            void* global_before, void* global_after,
                            unsigned long long by) {
    unsigned long long eip = 0, sp = 0;
    if (!vb6_err_ledger_on()) return;
    vb6_err_jmp_info((void*)fr->jmp_ptr, &eip, &sp);
    fprintf(stderr, "[C3_ERR_LEDGER] %s id=%u idx=%d jmp=%p eip=0x%llx sp=0x%llx push_sp=0x%llx by=0x%llx by_rva=0x%llx push_by=0x%llx push_by_rva=0x%llx global_before=%p global_after=%p\n",
            what, (unsigned)fr->id, (int)idx, (void*)fr->jmp_ptr, eip, sp,
            (unsigned long long)fr->sp,
            by, vb6_err_rva(by),
            (unsigned long long)fr->by, vb6_err_rva((unsigned long long)fr->by),
            (void*)global_before, (void*)global_after);
    fflush(stderr);
}

// b731 (第三十刀): **落点打戳** —— 装落点之后调一次, 把「当刻台账深度」记成这枚落点的深度戳。
//   装帧点 (发码侧 cgen_jumps.cpp 的两处 + RTL 自己的 vb6_RunVbProtected + comserver 三处)
//   写完 vb6_error_jmp_ptr 之后**必须**跟这一发 —— 漏了 ⇒ 那一枚落点的深度戳是旧的
//   ⇒ 弹栈会弹错层 ⇒ check_errframe_landing_ledger.ps1 那道哨兵就是钉这一条。
void vb6_err_landing_stamp(void) {
    vb6_error_jmp_depth = (int32_t)vb6_err_stack_top;
}

// b731 (第三十刀): **台账自愈** —— 弹掉「主人已经不在栈上」的死格, 并把它存的那份
//   全局状态还原回去 (= 撤销那个死过程对全局落点 / Resume Next / … 的影响)。
//
//   判据 (只用台账**自己记下**的事实, 不窥 jmp_buf 的字节 —— b730 的教训):
//     每一格都记着**压它那一刻的栈指针** fr->sp (= _AddressOfReturnAddress(),
//     落在压它那个过程自己的帧里)。栈向下长 ⇒ **活着的祖先帧**的 fr->sp 一定
//     **高于**当前点; 反过来, fr->sp 低于当前点 ⇒ 那一格的主人比当前点**更深**
//     ⇒ 它不是当前点的祖先 ⇒ 它的主人早已返回 / 被 native 展开越过 ⇒ 那一格是
//     **死格** (它的 vb6_RestoreErrState 永远不会再跑)。
//     口径: fr->sp 是「返回地址槽」的地址, 而返回地址是压在**调用点 SP 之下**的
//     ⇒ 调用点 SP = fr->sp + sizeof(void*) ⇒ 判据写成 fr->sp + sizeof(void*) >= cur_sp。
//
//   cur_sp = **当前点**的栈指针 (调用本函数的那个用户代码点)。它必须由**调用者**
//     算好传进来: RTL 自己的帧比当前点更深, 拿它当基准会把「同深度」的死格漏掉。
//     口径: 当前点调 RTL 时压下的返回地址槽 = cur_sp - sizeof(void*)
//     ⇒ cur_sp = _AddressOfReturnAddress() + sizeof(void*)。
//
//   为什么必须自愈 (b729 §三): 死格留在台账里 ⇒ 位置弹栈会弹**别人的**那一格
//     ⇒ 全局落点被还原成一枚**死落点** ⇒ 之后任何一次报错都 longjmp 进死帧
//     ⇒ MSVC CRT 抛 STATUS_LONGJUMP(0x80000026) ⇒ 内核包成 0xC000041D。
//
//   为什么安全 (b730 栽过的地方): 本判据**只弹「比当前点更深」的格** ——
//     活着的祖先帧 (含当前点自己那一格) 一律满足 fr->sp + sizeof(void*) >= cur_sp
//     ⇒ **一格活格都不会被误杀**; 判不准的一律**留在台账里** (宁可漏弹, 不可误杀)。
static void vb6_err_heal_dead_cells(ULONG_PTR cur_sp) {
    while (vb6_err_stack_top > 0) {
        vb6_ErrFrame* fr = &vb6_err_stack[vb6_err_stack_top - 1];
        /* 这一格的主人还在栈上 (或是当前点自己) ⇒ 活格 ⇒ 停。 */
        if (fr->sp + (ULONG_PTR)sizeof(void*) >= cur_sp) break;
        {
            void* gBefore = (void*)vb6_error_jmp_ptr;
            // b731: heal 是 **RTL 内部动作** ⇒ 没有发码侧的调用点 ⇒ by=0;
            //   「这一格是谁的」看它自己的 push_by 就够 (那一格记着压它的人)。
            vb6_err_stack_top--;
            // 还原这一格存的那份全局状态 = 撤销那个死过程留下的影响。
            vb6_error_jmp_ptr = fr->jmp_ptr;
            vb6_error_jmp_set = fr->jmp_set;
            vb6_err_jmp_active = fr->jmp_active;
            vb6_err_resume_next = fr->resume_next;
            vb6_err_resume_point = fr->resume_point;
            vb6_err_resume_next_point = fr->resume_next_point;
            vb6_err_in_handler = fr->in_handler;
            vb6_err_active = fr->active;
            // 深度戳一起还原 ⇒ 全局落点与它的深度戳始终是一对 (b731 的口径)。
            vb6_error_jmp_depth = fr->jmp_depth;
            vb6_err_ledger("heal", fr, vb6_err_stack_top, gBefore, (void*)vb6_error_jmp_ptr, 0);
        }
    }
}

void vb6_SaveErrState(void) {
    // b731: 压之前先**自愈** —— 台账顶上若压着一格死格, 先把它清掉 (连带把全局
    //   状态还原回那个死过程之前的样子) ⇒ 这一格压进去的是**修好之后**的全局状态,
    //   过程出口弹回来时也就不会把一枚死落点交还给全局。
    //   cur_sp = 本过程(调用 SaveErrState 的那个过程)调用点的栈指针
    //   (返回地址槽 + sizeof(void*) —— 返回地址是压在调用点 SP 之下 的)。
    vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));
    if (vb6_err_stack_top < VB6_ERR_STACK_SIZE) {
        void* gBefore = (void*)vb6_error_jmp_ptr;
        // b726: 「谁压的这一格」= 压栈这一刻的调用点返回地址 (发码出来的那条
        //   `call vb6_SaveErrState` 之后的地址) ⇒ 落在**用户过程**里 ⇒ 可符号化。
        unsigned long long by = vb6_err_site_of(_AddressOfReturnAddress());
        vb6_err_stack[vb6_err_stack_top].jmp_ptr = vb6_error_jmp_ptr;
        vb6_err_stack[vb6_err_stack_top].jmp_set = vb6_error_jmp_set;
        vb6_err_stack[vb6_err_stack_top].jmp_active = vb6_err_jmp_active;
        vb6_err_stack[vb6_err_stack_top].resume_next = vb6_err_resume_next;
        vb6_err_stack[vb6_err_stack_top].resume_point = vb6_err_resume_point;
        vb6_err_stack[vb6_err_stack_top].resume_next_point = vb6_err_resume_next_point;
        vb6_err_stack[vb6_err_stack_top].in_handler = vb6_err_in_handler;
        vb6_err_stack[vb6_err_stack_top].active = vb6_err_active;
        // b725: 帧号 + 压栈时的栈指针（_AddressOfReturnAddress() ≈ 调用点的 SP）。
        vb6_err_stack[vb6_err_stack_top].id = ++vb6_err_frame_seq;
        vb6_err_stack[vb6_err_stack_top].sp = (ULONG_PTR)_AddressOfReturnAddress();
        vb6_err_stack[vb6_err_stack_top].by = (ULONG_PTR)by;
        // b731: 这一格存的那份全局状态里的**落点深度戳** (与 vb6_error_jmp_depth 平行)。
        vb6_err_stack[vb6_err_stack_top].jmp_depth = vb6_error_jmp_depth;
        vb6_err_ledger("push", &vb6_err_stack[vb6_err_stack_top], vb6_err_stack_top,
                       gBefore, gBefore, by);
        vb6_err_stack_top++;
    }
}

void vb6_RestoreErrState(void) {
    // b731: 弹之前先**自愈** —— 台上若压着死格(它的主人早已返回 / 被展开越过),
    //   位置弹栈会弹**别人的**那一格 ⇒ 全局落点被还原成一枚死落点 ⇒ 下一次报错
    //   longjmp 进死帧 ⇒ STATUS_LONGJUMP ⇒ 0xC000041D。先把死格清干净,
    //   弹出来的才是本过程自己那一格。
    //   cur_sp = 本过程调用点的栈指针 (返回地址槽 + sizeof(void*))。
    vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));
    if (vb6_err_stack_top > 0) {
        void* gBefore = (void*)vb6_error_jmp_ptr;
        // b726: 「谁弹的这一格」= 弹栈这一刻的调用点返回地址 (过程出口那发
        //   `call vb6_RestoreErrState` 之后的地址) ⇒ 落在**用户过程**里 ⇒ 可符号化。
        unsigned long long by = vb6_err_site_of(_AddressOfReturnAddress());
        vb6_err_stack_top--;
        vb6_error_jmp_ptr = vb6_err_stack[vb6_err_stack_top].jmp_ptr;
        vb6_error_jmp_set = vb6_err_stack[vb6_err_stack_top].jmp_set;
        vb6_err_jmp_active = vb6_err_stack[vb6_err_stack_top].jmp_active;
        vb6_err_resume_next = vb6_err_stack[vb6_err_stack_top].resume_next;
        vb6_err_resume_point = vb6_err_stack[vb6_err_stack_top].resume_point;
        vb6_err_resume_next_point = vb6_err_stack[vb6_err_stack_top].resume_next_point;
        vb6_err_in_handler = vb6_err_stack[vb6_err_stack_top].in_handler;
        vb6_err_active = vb6_err_stack[vb6_err_stack_top].active;
        // b731: 落点深度戳与落点**成对**还原 (否则深度戳会指向别的落点那一层)。
        vb6_error_jmp_depth = vb6_err_stack[vb6_err_stack_top].jmp_depth;
        // b725: 弹的是哪一格 ⇒ 台账里能直接看出「弹的不是本过程自己那一格」。
        vb6_err_ledger("pop", &vb6_err_stack[vb6_err_stack_top], vb6_err_stack_top,
                       gBefore, (void*)vb6_error_jmp_ptr, by);
    }
}

// 账 #611: VB6 的 `On Error GoTo 0` 只**关闭当前过程**的错误处理; 此后本过程里
// 抛出的错误要继续往调用方的活动处理器传播 (VB6: 子过程关闸 ≠ 全局关闸)。
// 带 On Error 的过程入口都压过一帧 vb6_SaveErrState(), 那一帧里就是调用方的
// 状态 —— 这里不弹栈 (函数出口仍要 RestoreErrState 弹一次), 只把当前全局状态
// 换成栈顶那份。改前发码是 `vb6_err_jmp_active = 0; vb6_error_jmp_set = 0;`,
// 外层 setjmp 帧被一并作废 ⇒ 未处理错误直接 ExitProcess (JSonFast 第 5 按钮)。
//
// §11.229 (第二百四十七刀): 这个语句**也清 Err**。真机 P357 逐格读数:
//   On Error Resume Next / Err.Raise 5 / On Error GoTo 0 ⇒
//   Err.Number=0、Description=""、Source="" (A2/A3/A5), 与 Err.Clear 那格 (A7=0) 同值;
//   Windows 自带 VBScript (err0.vbs) 同一段也是 A2=0。旧注释里“GoTo 0 不清”
//   是拿 test_bstr_concat_scalar 的旧针脚当真机读数, 已按 P357 把该夹具改成 a=0。
void vb6_ErrGoToZero(void) {
    vb6_ErrClear();   /* §11.229: 真机 GoTo 0 之后 Err 全零 */
    vb6_err_resume_next = 0;
    vb6_err_active = 0;   /* §11.249: 关掉处理器 = 也就没有「可 Resume 的异常」了 */
    // b731 (第三十刀): 抄调用方那一格之前先**自愈** —— 栈顶若压着死格(它的主人
    //   早已返回 / 被展开越过), 抄进来的就是一枚**死落点** ⇒ 之后任何一次报错都
    //   longjmp 进死帧 ⇒ STATUS_LONGJUMP ⇒ 0xC000041D。自愈之后抄到的一定是活格。
    //   (位置: 必须在 vb6_ErrClear() 之后 —— S30 那道静态门要求它是本过程的第一句。)
    //   cur_sp = 本过程调用点的栈指针 (返回地址槽 + sizeof(void*))。
    vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));
    if (vb6_err_stack_top > 0) {
        const vb6_ErrFrame* caller = &vb6_err_stack[vb6_err_stack_top - 1];
        // b725: 抄之前的全局落点。**这个声明只能待在这个块的首句** ——
        //   S30 那道静态门要求 b6_ErrClear() 是本过程的**第一句**
        //   (真机 GoTo 0 先清 Err) => 声明不许夹在 { 与 b6_ErrClear() 之间。
        //   vb6_ErrClear 只清 Err 那几格, 不碰 vb6_error_jmp_ptr => 取到的值一样。
        void* gBefore = (void*)vb6_error_jmp_ptr;
        // b726: 「谁关的闸」= 这一句 (On Error GoTo 0) 的调用点返回地址 ⇒ 落在
        //   **用户过程**里 ⇒ 可符号化 (指认「哪个过程把处理器关掉了」)。
        unsigned long long by = vb6_err_site_of(_AddressOfReturnAddress());
        vb6_error_jmp_ptr = caller->jmp_ptr;
        vb6_error_jmp_set = caller->jmp_set;
        vb6_err_jmp_active = caller->jmp_active;
        vb6_err_resume_next = caller->resume_next;
        vb6_err_resume_point = caller->resume_point;
        vb6_err_resume_next_point = caller->resume_next_point;
        vb6_err_in_handler = caller->in_handler;
        // b731: 落点深度戳与落点**成对**抄过来 (GoTo 0 关的是本过程的闸,
        //   交还给调用方的那枚落点连同它的深度戳)。
        vb6_error_jmp_depth = caller->jmp_depth;
        // b725: **抄栈顶进全局**这一步要留痕 —— 这一格若是**老格子**(它的主人早就
        // 返回了、它的出口被 longjmp 跨过去了), 抄进去的全局落点就是**一枚死帧**
        // ⇒ 之后任何一次报错都 longjmp 进死帧 ⇒ STATUS_LONGJUMP ⇒ 0xC000041D。
        // b731: 自愈之后, 栈顶那一格的主人一定还在栈上 ⇒ 抄进来的落点是活的。
        vb6_err_ledger("gotozero", caller, vb6_err_stack_top - 1,
                       gBefore, (void*)vb6_error_jmp_ptr, by);
    } else {
        vb6_error_jmp_ptr = NULL;
        vb6_error_jmp_set = 0;
        vb6_err_jmp_active = 0;
        vb6_err_in_handler = 0;
        // b731: 没有落点 ⇒ 深度戳也作废 (别留一枚旧戳骗人)。
        vb6_error_jmp_depth = -1;
    }
}

// §11.249 (第二百六十七刀): `On Error GoTo -1`。
// 真机 .temp/k249p P252..P254 的分档：
//   · B3：清 Err（5 → 0），`On Error Resume Next` **仍然武装**（随后 raise 7 被呑、Err=7）；
//   · B1：handler 内 `GoTo -1` 之后再 raise 9 ⇒ 依旧进**同一个** handler（hits=2）——
//         `On Error GoTo H` 的设置不动，所以这里不碰 jmp 帧 / resume_next；
//   · B2/B5/B6：之后 `Resume` / `Resume Next` 报 **20**（`Err.Clear` 那格 C1 不报，参考：
//         结束异常态的不是 Err 的内容，而是这枚 active 旗标）；
//   · C2：那枚 20 由当前设置分派（Resume Next 下被呑、继续往下跑，末尾 Err=20）。
void vb6_ErrGoToMinus1(void) {
    vb6_ErrClear();
    vb6_err_active = 0;
}

// §11.249 (第二百六十七刀): 过程出口的「从 handler 里退出去」那一发。
// 真机 .temp/k249p P255 逐格：
//   D1 `Exit Sub` / D2 掉出 `End Sub` / D3 `Exit Function` —— 从 handler 体内离开过程，
//      调用方看到的 Err 都是 **0**（handler 里打印时还是 5）；D6（`Resume Next` 出 handler）也是 0。
//   所以不是 Exit 哪一种形式的事，是「没走 Resume 就离开了 handler」= 这枚错误算了结了。
//   上一轮 P253 B2 / P254 B6 读到的 `done err=20` 偏差就是这一发。
// 不在 handler 里（in_handler=0）一概不管：P253 B3 那种 `Resume Next` 底下退出去，Err=7 要留着。
void vb6_ErrLeaveHandler(void) {
    if (vb6_err_in_handler) {
        vb6_ErrClear();
        vb6_err_in_handler = 0;
        vb6_err_active = 0;
    }
}

// 账 #305 §B188 (第九十刀): 一截 VB 体跑在自己带的帧里, 抛出来的号交回调用方(声明见 vb6rtl_array.h)。
// 登记顺序照 §B188 第八十刀那三行协议: 先 setjmp, 成功了才登记帧 —— 体里自己写了 On Error 的照常由
// 体接住, 走到这里的是真没人管的那一类。Save/Restore 只管帧那一族, 不动 vb6_err 的内容, 所以返回时
// 号与描述都还在 Err 里, 调用方要交回去不必另存。
int32_t vb6_RunVbProtected(void (*body)(void*), void* me) {
    jmp_buf frame;
    int32_t thrown = 0;
    if (!body) return 0;
    vb6_SaveErrState();
    if (setjmp(frame) != 0) {
        thrown = vb6_ErrNumber();
    } else {
        vb6_error_jmp_ptr = &frame;
        vb6_error_jmp_set = 1;
        vb6_err_jmp_active = 1;
        vb6_err_resume_next = 0;
        // b731: 装落点之后**打戳** (记下当刻台账深度) ⇒ 那一跳的弹栈按深度走。
        vb6_err_landing_stamp();
        body(me);
    }
    vb6_RestoreErrState();
    return thrown;
}

int32_t vb6_ErrNumber(void) { return vb6_err.number; }
BSTR vb6_ErrDescription(void) { return vb6_err.description; }
// Fix <vbeclipse> 2026-10-06: Err.Clear 清空 **全部** 属性 —— 含 LastDllError。
// VB6/VBA 文档 "Clear Method (Err Object)" 的属性表逐项列出 Clear 后的取值:
//   Description ""  HelpContext 0  HelpFile ""  LastDLLError 0  Number 0  Source ""
// 且 Clear 会被 Resume / Exit Sub|Function|Property / On Error 语句**自动**调用
// (本 RTL 里 Resume 已走 vb6_ErrClear, 见 cgen_jumps.cpp)。漏掉 lastDllError 会让
// 快照跨过一次 Clear 存活, 与 VB6 不符。
void vb6_ErrClear(void) {
    vb6_err.number = 0; vb6_err.description = NULL; vb6_err.source = NULL;
    // §11.219: 文档的属性表逐项列的就是 HelpContext 0 / HelpFile ""（见上面的注释）。
    vb6_err.helpFile = NULL; vb6_err.helpContext = 0;
    vb6_err.lastDllError = 0;
    vb6_conv_fail_serial = -1;
}

// P21-27: Erl — 出错行号 (声明见 vb6rtl_class_com.h)
// 行号嵌入机制未实现 (cgen 不生成 VB 行号标签), 按 VB6 语义返回 0 —— VB6 中源码
// 不带行号时 Erl 同样返回 0。此前只有声明没有定义: 任何用到 Erl 的工程都会在
// 链接期报 LNK2019: unresolved external symbol vb6_Erl (CI vbman demo 实证)。
int32_t vb6_Erl(void) { return 0; }

BSTR vb6_ErrSource(void) { return vb6_err.source; }

// Fix <vbeclipse> 2026-10-06: Err.LastDllError 快照存取 (见 vb6_ErrObject.lastDllError)
int32_t vb6_ErrLastDllError(void) { return vb6_err.lastDllError; }
void vb6_ErrSetLastDllError(int32_t code) { vb6_err.lastDllError = code; }

// §11.219 (第二百三十六刀): Err.HelpFile / Err.HelpContext 的读写两面。
// 真机 .temp/k227p/P331: B1 赋值后能读、B2 `Err.Raise` 缺参保留、B3 `Err.Clear` 才清、
// B6 只给 context 时 file 仍空、B8 运行期 13 之后只改 context 时号与另一格都不动。
BSTR vb6_ErrHelpFile(void) { return vb6_err.helpFile; }
int32_t vb6_ErrHelpContext(void) { return vb6_err.helpContext; }
// 所有权与 Err.Source 那两枚同口径: 存真 BSTR 副本（宽字面量读侧会读成空串）。
void vb6_ErrSetHelpFile(BSTR value) {
    vb6_err.helpFile = value ? vb6_BSTR_FromStr(value) : NULL;
}
void vb6_ErrSetHelpContext(int32_t value) { vb6_err.helpContext = value; }

// C30-11 第七十九刀 (§B227): 错误序号。VB6 的 On Error Resume Next 只中止**当前语句**，
// 出错前已求值的保留、赋值不发生；C3 现在把转换失败之后的赋值照样执行 (n=0 / s="")。
// 赋值站在可能 raise 的语句里先存一份序号，随后比一次：变了 == 这条语句 raise 过 ⇒ 不写目标。
int32_t vb6_err_serial = 0;
int32_t vb6_ErrSerial(void) { return vb6_err_serial; }

// §11.245 (第二百六十三刀): 「这个序号上的错误已经被某一帧的处理器接住」的水位线。
//   真机 P405：callee 里 `On Error Resume Next` 吃掉错误后 **调用方那条语句照常完成**
//   （A2 的赋值得到 "E94"、B1 的 Print 照印）。C3 的语句级守卫只比序号，于是把
//   「已被处理」误当成「本语句 raise 过」—— 赋值不写、Print 不印（A2=OLD / B1 空白）。
//   口径：帧的 dispatch 落点（含 `On Error GoTo label` 与 `Resume Next` 两条 setjmp 出口）
//   先调 vb6_ErrMarkHandled 记下当前序号；守卫改问 vb6_ErrSame(起点)：
//   序号没动 **或** 当前序号就是「已处理」那一号 ⇒ 语句照常完成。
//   两个错误落在同一条语句里（先被吃掉一个、再来一个没接住）时序号继续前进，
//   水位线停在旧号 ⇒ 守卫照旧中止语句。
int32_t vb6_err_handled_serial = -1;
void vb6_ErrMarkHandled(void) { vb6_err_handled_serial = vb6_err_serial; }
int32_t vb6_ErrSame(int32_t mark) {
    return (mark == vb6_err_serial || vb6_err_handled_serial == vb6_err_serial) ? 1 : 0;
}

// C30-11 第八十一刀: 「最近一次错误就是那次 Variant→String 转换失败」的标记。
// 为什么需要它: `vb6_CStrStrict(Null)` 报 94 之后交回的是一只**空串**, 而 `vb6_Asc`
// 对空串要报 5 —— BSTR 层分不出这两种空。赋值站的语句级中止能挡掉大部分, 但目标
// 是 Variant 的那一形 (test_joinfilter 的 `nc = Asc(nv2)`) 不走那条守卫, 所以这里
// 再给 RTL 一个确定性判据: 转换失败时记下**当时的序号**, Asc 只有在该序号仍等于
// 当前序号 (即中间没有别的 raise) 时才[不]报 5。`Err.Clear` 把标记清掉 ——
// 那是「这一次错误已经被程序处理完」的唯一信号。
int32_t vb6_conv_fail_serial = -1;
void vb6_ConvFailMark(void) { vb6_conv_fail_serial = vb6_err_serial; }

// C30-11 第八十六刀: 「本语句里刚有一次实参转换失败」的判据。
// Mid/Left/Right/Chr 这些自己会报 5 的内建用它决定要不要 raise ——
// 实参已经是 Null（上游报了 94）时不许再拿 5 盖掉它（真机留 94）。
int vb6_ArgConvertFailed(void) {
    return (vb6_conv_fail_serial >= 0 && vb6_conv_fail_serial == vb6_err_serial) ? 1 : 0;
}

// §11.217: Err.Source 的运行期真值（工程名）与内部占位符的判别都住这一处。
// 播种由生成的入口点做（`vb6_SetErrSourceSeed(L"<.vbp Name>")`，见
// cgen_base_generate_entry.inc 的 emitErrSourceSeed）；单文件编译不播种 ⇒ seed 为空，
// 行为仍是旧口径（空串），不做任何猜测。
// 所有权: **必须是真 BSTR** —— Err.Source 的读取侧按 BSTR 取长度前缀，直接存宽字符
// 字面量会读到长度为 0（本刀实测：指针非空、打印却是空串）。所以 setter 当场拷一份，
// 播种只发生在入口点一次，进程生命期不释放。
static BSTR vb6_err_source_seed = NULL;

void vb6_SetErrSourceSeed(const wchar_t* name) {
    vb6_err_source_seed = (name && *name) ? vb6_BSTR_FromStr(name) : NULL;
}

// 两枚内部占位符（"VBA.Information" / "VBA.Conversion"）不是 VB6 的 Err.Source —— 比对只住这里。
int vb6_ErrSourceIsInternal(BSTR src) {
    if (!src) return 1;
    return wcscmp(src, L"VBA.Information") == 0 || wcscmp(src, L"VBA.Conversion") == 0;
}

// 号 → 默认描述: 只在调用方没给描述时用（真机 E9 = 11/"Division by zero"）。
// 表只登记**已经量过**的那几枚，没量的宁可留空 —— 编一句没读数的文本比空串更坏。
// §11.222 (第二百四十刀): 表从 11 枚补到 **87 枚** —— 判据是真机一键扫出来的
// (.temp/k230p/P335: For n = 1 To 4000: Err.Clear: Err.Raise n: ? Err.Description)：
// 4000 个号里只有 87 个给的是自己的文本，其余一律 VB6 的兜底句。三条边缘读数 (.temp/k230p/P336/P337/P338):
//   (a) 未登记的 1..65535 号 ⇒ "Application-defined or object-defined error"（不是空串）；
//   (b) 负数号 ⇒ "Automation error"（P336 的 -1/-5、P337 的 H5）；
//   (c) 号 = 0 或 > 65535 时 VB6 **不认这个 raise**，改报 5（P336 0/65536、P337 的 H1/H3），
//       连显式描述的 s0/d0 也丢掉；先前那两格 help 值原样留着（P338 的 K1/K2/K3）。
// 这些文本来自 VB6 运行期资源，是 en-US 的（CI 也是 en-US）；别的语言 VB6 会给别的文本，本表不追。
BSTR vb6_ErrDefaultDescription(int32_t errNum) {
    // (b) 负数号：VB6 把负数一律当 Automation 错误。
    if (errNum < 0) return vb6_BSTR_FromStr(L"Automation error");
    switch (errNum) {
        case    3: return vb6_BSTR_FromStr(L"Return without GoSub");
        case    5: return vb6_BSTR_FromStr(L"Invalid procedure call or argument");
        case    6: return vb6_BSTR_FromStr(L"Overflow");
        case    7: return vb6_BSTR_FromStr(L"Out of memory");
        case    9: return vb6_BSTR_FromStr(L"Subscript out of range");
        case   10: return vb6_BSTR_FromStr(L"This array is fixed or temporarily locked");
        case   11: return vb6_BSTR_FromStr(L"Division by zero");
        case   13: return vb6_BSTR_FromStr(L"Type mismatch");
        case   14: return vb6_BSTR_FromStr(L"Out of string space");
        case   16: return vb6_BSTR_FromStr(L"Expression too complex");
        case   17: return vb6_BSTR_FromStr(L"Can't perform requested operation");
        case   18: return vb6_BSTR_FromStr(L"User interrupt occurred");
        case   20: return vb6_BSTR_FromStr(L"Resume without error");
        case   28: return vb6_BSTR_FromStr(L"Out of stack space");
        case   35: return vb6_BSTR_FromStr(L"Sub or Function not defined");
        case   47: return vb6_BSTR_FromStr(L"Too many DLL application clients");
        case   48: return vb6_BSTR_FromStr(L"Error in loading DLL");
        case   49: return vb6_BSTR_FromStr(L"Bad DLL calling convention");
        case   51: return vb6_BSTR_FromStr(L"Internal error");
        case   52: return vb6_BSTR_FromStr(L"Bad file name or number");
        case   53: return vb6_BSTR_FromStr(L"File not found");
        case   54: return vb6_BSTR_FromStr(L"Bad file mode");
        case   55: return vb6_BSTR_FromStr(L"File already open");
        case   57: return vb6_BSTR_FromStr(L"Device I/O error");
        case   58: return vb6_BSTR_FromStr(L"File already exists");
        case   59: return vb6_BSTR_FromStr(L"Bad record length");
        case   61: return vb6_BSTR_FromStr(L"Disk full");
        case   62: return vb6_BSTR_FromStr(L"Input past end of file");
        case   63: return vb6_BSTR_FromStr(L"Bad record number");
        case   67: return vb6_BSTR_FromStr(L"Too many files");
        case   68: return vb6_BSTR_FromStr(L"Device unavailable");
        case   70: return vb6_BSTR_FromStr(L"Permission denied");
        case   71: return vb6_BSTR_FromStr(L"Disk not ready");
        case   74: return vb6_BSTR_FromStr(L"Can't rename with different drive");
        case   75: return vb6_BSTR_FromStr(L"Path/File access error");
        case   76: return vb6_BSTR_FromStr(L"Path not found");
        case   91: return vb6_BSTR_FromStr(L"Object variable or With block variable not set");
        case   92: return vb6_BSTR_FromStr(L"For loop not initialized");
        case   93: return vb6_BSTR_FromStr(L"Invalid pattern string");
        case   94: return vb6_BSTR_FromStr(L"Invalid use of Null");
        case   96: return vb6_BSTR_FromStr(L"Unable to sink events of object because the object is already firing events to the maximum number of event receivers that it supports");
        case   97: return vb6_BSTR_FromStr(L"Can not call friend function on object which is not an instance of defining class");
        case   98: return vb6_BSTR_FromStr(L"A property or method call cannot include a reference to a private object, either as an argument or as a return value");
        case  321: return vb6_BSTR_FromStr(L"Invalid file format");
        case  322: return vb6_BSTR_FromStr(L"Can't create necessary temporary file");
        case  325: return vb6_BSTR_FromStr(L"Invalid format in resource file");
        case  380: return vb6_BSTR_FromStr(L"Invalid property value");
        case  381: return vb6_BSTR_FromStr(L"Invalid property array index");
        case  382: return vb6_BSTR_FromStr(L"Set not supported at runtime");
        case  383: return vb6_BSTR_FromStr(L"Set not supported (read-only property)");
        case  385: return vb6_BSTR_FromStr(L"Need property array index");
        case  387: return vb6_BSTR_FromStr(L"Set not permitted");
        case  393: return vb6_BSTR_FromStr(L"Get not supported at runtime");
        case  394: return vb6_BSTR_FromStr(L"Get not supported (write-only property)");
        case  422: return vb6_BSTR_FromStr(L"Property not found");
        case  423: return vb6_BSTR_FromStr(L"Property or method not found");
        case  424: return vb6_BSTR_FromStr(L"Object required");
        case  429: return vb6_BSTR_FromStr(L"ActiveX component can't create object");
        case  430: return vb6_BSTR_FromStr(L"Class does not support Automation or does not support expected interface");
        case  432: return vb6_BSTR_FromStr(L"File name or class name not found during Automation operation");
        case  438: return vb6_BSTR_FromStr(L"Object doesn't support this property or method");
        case  440: return vb6_BSTR_FromStr(L"Automation error");
        case  442: return vb6_BSTR_FromStr(L"Connection to type library or object library for remote process has been lost. Press OK for dialog to remove reference.");
        case  443: return vb6_BSTR_FromStr(L"Automation object does not have a default value");
        case  445: return vb6_BSTR_FromStr(L"Object doesn't support this action");
        case  446: return vb6_BSTR_FromStr(L"Object doesn't support named arguments");
        case  447: return vb6_BSTR_FromStr(L"Object doesn't support current locale setting");
        case  448: return vb6_BSTR_FromStr(L"Named argument not found");
        case  449: return vb6_BSTR_FromStr(L"Argument not optional");
        case  450: return vb6_BSTR_FromStr(L"Wrong number of arguments or invalid property assignment");
        case  451: return vb6_BSTR_FromStr(L"Property let procedure not defined and property get procedure did not return an object");
        case  452: return vb6_BSTR_FromStr(L"Invalid ordinal");
        case  453: return vb6_BSTR_FromStr(L"Specified DLL function not found");
        case  454: return vb6_BSTR_FromStr(L"Code resource not found");
        case  455: return vb6_BSTR_FromStr(L"Code resource lock error");
        case  457: return vb6_BSTR_FromStr(L"This key is already associated with an element of this collection");
        case  458: return vb6_BSTR_FromStr(L"Variable uses an Automation type not supported in Visual Basic");
        case  459: return vb6_BSTR_FromStr(L"Object or class does not support the set of events");
        case  294: return vb6_BSTR_FromStr(L"Invalid DDE Link format");
        case  460: return vb6_BSTR_FromStr(L"Invalid clipboard format");
        case  461: return vb6_BSTR_FromStr(L"Method or data member not found");
        case  462: return vb6_BSTR_FromStr(L"The remote server machine does not exist or is unavailable");
        case  463: return vb6_BSTR_FromStr(L"Class not registered on local machine");
        case  481: return vb6_BSTR_FromStr(L"Invalid picture");
        case  482: return vb6_BSTR_FromStr(L"Printer error");
        case  735: return vb6_BSTR_FromStr(L"Can't save file to TEMP");
        case  744: return vb6_BSTR_FromStr(L"Search text not found");
        case  746: return vb6_BSTR_FromStr(L"Replacements too long");
        default:  return vb6_BSTR_FromStr(L"Application-defined or object-defined error");
    }
}

// §11.223 (第二百四十一刀): `Error(n)` 函数面 —— 与 `Err.Raise` 的默认描述同一位主人，
// 但**三条规则不一样**，所以不能直接拿 vb6_ErrDefaultDescription 的入参档当号：
// 真机 .temp/k231p/P340..P346 (VB6Mini):
//   · `Error(0)` = **vbNullString**（StrPtr=0，P341 W1），不是空 BSTR；
//   · 负数号一律兑底句 —— 注意**不是** `Err.Raise -1` 那枚 "Automation error"（P340 V4）；
//   · 正数 1..65535 查表；**`Error(65536)` 及以上报 6 (Overflow)**，而 `Err.Raise 65536` 报 5 ——
//     两个面各自一道门（P345 Z5/Z6/Z7、P341 W2）；
//   · 参数先按 VB6 的 CLng 语义收（银行家舍入：11.6→12、11.4→11、0.5→0；
//     "11"→11、"abc"/""→13；Null→94；Empty→0），见 P340 V5/V9、P343、P346 T4..T9。
BSTR vb6_ErrorFunc(int32_t n) {
    // 号的到达方式也是量过的：真机 `Error("abc")` 报 13、`Error(Null)` 报 94、`Error(Empty)` = 0，
    // 而 `Error(11.6)` = 12 —— 这就是 VB6 的 `CLng` 那一套，所以直接问 vb6_CLngV，
    // 不在这里自己写一遍字符串解析/判空。
    // 号已由发码站按 VB6 的 CLng 语义收好（见 cgen_expr_call_builtin_pre.inc）。
    if (n == 0) return NULL;
    if (n < 0) return vb6_BSTR_FromStr(L"Application-defined or object-defined error");
    if (n > 65535) { vb6_ErrRaise(6, NULL, NULL); return NULL; }
    return vb6_ErrDefaultDescription(n);
}

// 账 §56.71 续 (b723): **诊断**与**修复**共用的一处主人。
//
// · 诊断 (C3_ERR_TRACE=1): 打印 raise 号、jmp 落点、落点与当前位置的栈深差。
//     delta < 0 ⇒ 落点那枚帧在**当前栈深之下** ⇒ 它的主人早已返回 ⇒ 死帧。
//     (栈往上长 ⇒ 死帧的地址比当前点更小; 活着的祖先帧地址更大 ⇒ delta > 0。)
//
// · 修复: 这一跳若是**跨过了装了帧的中间过程**（那过程 `On Error GoTo 0`
//     关掉了自己的处理器 ⇒ 错误往外传 ⇒ longjmp 越过它），中间过程在错误栈里
//     压过的那一格就没人弹。落点过程退出时 `vb6_RestoreErrState()` 弹错一格
//     ⇒ 全局 `vb6_error_jmp_ptr` 停在**已失效**的那一格上 ⇒ 之后任何一次报错
//     都 longjmp 进死帧 ⇒ MSVC 抛 STATUS_LONGJUMP(0x80000026) ⇒ 内核包成
//     0xC000041D（PD 实测形态: ShowDialog 返回路径上崩）。
//     判据: 错误栈顶那一格存的 jmp 指针**正是**落点那枚帧 —— 那正是中间过程
//     入口时全局指着的帧 ⇒ 中间过程被跨过去了 ⇒ 这一格现在弹掉（连它压着的
//     resume_next / in_handler 等状态一起丢: 中间过程已经不在了，那份状态
//     本来就不该再被恢复）。
//
// 本机复现 (夹具 .temp/b723_repro/repro.bas, 四层):
//   Main(On Error) → MidProc(On Error) → InnerProc(On Error GoTo 0) → DeepProc(Err.Raise 5)
//   第一次报错: jmp=<MidProc 的帧> delta=+400  (活的)
//   MidProc 退出后: 错误栈少弹一格 ⇒ 全局停在 MidProc 那枚**死帧**上
//   第二次报错: jmp=<同一枚> delta=-48 (死) ⇒ longjmp 进死帧 ⇒ 进程崩
static void vb6_err_drop_skipped_frame(void* target) {
    // b731 (第三十刀): **pop-to-depth** —— 按落点自己记下的**台账深度戳**弹到那一层,
    //   不再按「值匹配连续段」弹。
    //   为什么 (b729 §六·次 / b730 §五 的定调): 「这一跳跨过去的那几格」= **装落点
    //   那一刻台账深度之上**的那几格 —— 这是已知的事实; 而值匹配要靠
    //   「那一格存的 jmp_ptr 恰好 == 落点」这个**巧合**, 一旦不巧 (死格记的是它
    //   **当时调用方的落点** ≠ 本次落点) 就弹不掉 ⇒ 台账从此错位 ⇒ 后面弹错格。
    //   深度戳的口径: 装落点那一刻的台账深度 = 装它的那个过程自己那一格的下标 + 1
    //   ⇒ 弹到那一层, 留在台顶上的是**落点主人自己那一格** ⇒ 它退出时弹的就是自己那格。
    int32_t depth = vb6_error_jmp_depth;
    if (depth >= 1 && depth <= vb6_err_stack_top) {
        while (vb6_err_stack_top > depth) {
            // b726: drop 是 **RTL 内部动作** (长跳转前把被跨过的格子弹干净) ⇒ 没有
            //   发码侧的调用点 ⇒ by=0; 这一格的主人在 push_by 里 (⇒ 被跨过的是谁)。
            vb6_err_ledger("drop", &vb6_err_stack[vb6_err_stack_top - 1], vb6_err_stack_top - 1,
                           (void*)target, (void*)target, 0);
            vb6_err_stack_top--;
        }
        return;
    }
    // b731: 深度戳不可用 (=-1: 手工装的落点 / 旧的发码) ⇒ 退回 b725 的值匹配连续段
    //   (**兜底**, 不是主路)。
    while (vb6_err_stack_top > 0 &&
           vb6_err_stack[vb6_err_stack_top - 1].jmp_ptr == target) {
        vb6_err_ledger("drop", &vb6_err_stack[vb6_err_stack_top - 1], vb6_err_stack_top - 1,
                       (void*)target, (void*)target, 0);
        vb6_err_stack_top--;
    }
}
// ============================================================
// b732 (第三十一刀): 宿主可安装的「未处理错误」落点
// ============================================================
// 病根 (b727 §七 / b729 §六 / b730 §五 / b731 §八 四处点名, 一直挂着): 两个 raise
//   出口在「没人接住」时直接 `ExitProcess(errNum)` / `exit(errNum)` ⇒ **报错即杀进程**。
//   在 PD 那种大工程里, 宿主模型的一枚缺口 (例如晚绑定读到一个不认识的成员 ⇒ 438)
//   就能把整个应用打死 —— 与死帧机制无关, 是**另一条独立的硬伤**。
// 本刀的做法 (纯 RTL ⇒ 不改发码 ⇒ 发码形状不变 ⇒ 不必登记):
//   · 宿主 (消息泵那一层) 可以装一枚「未处理错误落点」: 泵在**自己的帧里** setjmp,
//     把这枚帧登记到台账; 泵退出时弹掉。
//   · 两个 raise 尾巴**先把消息报完** (stderr / 对话框, 口径照旧), 再问台账:
//     有落点 ⇒ 把这枚错误**交回宿主** (longjmp 回泵那一层), 由宿主决定处置;
//     没有落点 ⇒ 照旧 ExitProcess / exit (口径一个字不变)。
//   · 落点带**线程归属**: 别的线程报错时**不许**跳进本线程的栈帧 (MSVC 的 longjmp
//     跨线程是未定义行为) ⇒ 记 tid, 比对才跳。
//   · 落点带**台账深度**: 接住之后要把 VB 错误台账回退到装落点那一刻的深度 ——
//     被 longjmp 跨过去的那些 On Error 帧的主人已经不在了, 留着它们下一次报错就会
//     longjmp 进死帧 (与 b731 那条死格链同一条病根)。
#define VB6_HOST_ERR_LANDING_MAX 8
typedef struct vb6_HostErrLanding {
    jmp_buf  buf;        /* 泵那一帧的 setjmp 落点 */
    uint32_t tid;        /* 装它的线程 (跨线程不许跳) */
    int32_t  err_depth;  /* 装它那一刻的 VB 错误台账深度 (接住后回退到这儿) */
    int32_t  used;
} vb6_HostErrLanding;

static vb6_HostErrLanding vb6_host_err_stack[VB6_HOST_ERR_LANDING_MAX];
static int32_t vb6_host_err_top = 0;

// b732: 把 VB 错误台账回退到 depth (弹掉被 longjmp 跨过去的那几格 —— 它们的主人已经
//   不在了), 并把全局错误状态清成「没有处理器、没有未结异常」的基线。
//   为什么不能照 vb6_RestoreErrState 那样「从栈顶抄回来」: 那些格子的**主人已经死了**
//   (被 longjmp 跨过去了), 抄回来的落点可能又是一枚死帧 ⇒ 下一个错误又 longjmp 进死帧。
//   为什么台账要**配平**: 装落点那一刻就在台账里的那几格 (活着的) 的主人退出时还会各自
//   调一次 vb6_RestoreErrState ⇒ 台账深度必须回到它们原来的数目, 否则弹出时会弹错格。
static void vb6_err_unwind_to_depth(int32_t depth) {
    if (depth < 0) depth = 0;
    while (vb6_err_stack_top > depth) {
        vb6_err_ledger("hostdrop", &vb6_err_stack[vb6_err_stack_top - 1], vb6_err_stack_top - 1,
                       (void*)vb6_error_jmp_ptr, (void*)vb6_error_jmp_ptr, 0);
        vb6_err_stack_top--;
    }
    vb6_error_jmp_ptr = NULL;
    vb6_error_jmp_set = 0;
    vb6_err_jmp_active = 0;
    vb6_err_resume_next = 0;
    vb6_err_resume_point = 0;
    vb6_err_resume_next_point = 0;
    vb6_err_in_handler = 0;
    vb6_err_active = 0;
    vb6_error_jmp_depth = -1;
}

// b732: 装一格宿主落点。**调用方 (泵) 必须在自己的帧里 setjmp(*p)** —— setjmp 只能
//   在「将来被 longjmp 回来的那个函数」自己的帧里: 辅助函数里 setjmp 再返回是不成的
//   (那一帧早被后续调用踩掉了, longjmp 回去读到的是垃圾)。
//   返回 NULL = 台账满了 (8 格) ⇒ 调用方照旧派发 (不装落点, 口径不变)。
jmp_buf* vb6_host_err_begin(void) {
    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_ERR_TRACE] host_landing begin top=%d tid=%lu\n",
                (int)vb6_host_err_top, (unsigned long)GetCurrentThreadId());
    if (vb6_host_err_top >= VB6_HOST_ERR_LANDING_MAX) return NULL;
    {
        vb6_HostErrLanding* slot = &vb6_host_err_stack[vb6_host_err_top];
        slot->used = 1;
        slot->tid = (uint32_t)GetCurrentThreadId();
        slot->err_depth = vb6_err_stack_top;   /* 活着的 VB 帧有多少格 */
        vb6_host_err_top++;
        return &slot->buf;
    }
}

// b732: 弹掉顶上一格 (泵退出时调)。只弹**本线程**装的那一格 —— 别的线程压的不能弹。
void vb6_host_err_end(void) {
    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_ERR_TRACE] host_landing end top=%d tid=%lu\n",
                (int)vb6_host_err_top, (unsigned long)GetCurrentThreadId());
    if (vb6_host_err_top > 0) {
        if (vb6_host_err_stack[vb6_host_err_top - 1].tid != (uint32_t)GetCurrentThreadId()) return;
        vb6_host_err_top--;
        vb6_host_err_stack[vb6_host_err_top].used = 0;
    }
}

// b732: 本线程此刻有没有可用的落点?
int vb6_host_err_ready(void) {
    if (vb6_host_err_top <= 0) return 0;
    if (!vb6_host_err_stack[vb6_host_err_top - 1].used) return 0;
    return (vb6_host_err_stack[vb6_host_err_top - 1].tid == (uint32_t)GetCurrentThreadId()) ? 1 : 0;
}

// b732: 把这枚未处理错误**交回宿主**: longjmp 回最顶上那格落点。
//   返回 0 = 没有可用的落点 (台账空 / 别的线程装的) ⇒ 调用方照旧结束进程。
int vb6_host_err_jump(int32_t errNum) {
    vb6_HostErrLanding* slot;
    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) > 0)
        fprintf(stderr, "[C3_ERR_TRACE] host_landing jump top=%d tid=%lu cur=%lu\n",
                (int)vb6_host_err_top, (unsigned long)GetCurrentThreadId(),
                (unsigned long)GetCurrentThreadId());
    if (vb6_host_err_top <= 0) return 0;
    slot = &vb6_host_err_stack[vb6_host_err_top - 1];
    if (!slot->used) return 0;
    if (slot->tid != (uint32_t)GetCurrentThreadId()) return 0;   /* 跨线程不许跳 */
    // 跳之前把 VB 错误台账回退到装落点那一刻的深度 (被跨过去的那些格子已经死了)。
    vb6_err_unwind_to_depth(slot->err_depth);
    longjmp(slot->buf, (int)errNum);
    return 0;   /* longjmp 不返回; 这行只是让编译器满意 */
}

// b732: 宿主接住了一枚未处理错误 —— 报给用户 + 按口径决定「继续还是结束」。
//   返回 1 = 应用应当结束进程; 0 = 应用应当继续。
//   口径 (宿主模型): **默认让应用继续**。
//     这一条**偏离 VB6**: 真 VB6 的编译产物遇到未处理错误会结束进程 (弹完对话框)。
//     偏离的理由: C3 的宿主没有 IDE 那种「断下来看」的东西, 一枚运行时错误就把整个
//     应用带走 —— 对 PD 这种大工程等于「一处宿主缺口 = 应用不可用」。
//     想要 VB6 口径: 设 C3_HOST_ERR_VB6=1 ⇒ 报完就结束进程 (退出码 = 错误号)。
int vb6_host_err_take(int32_t errNum) {
    int canWrite = 0;
    HANDLE hErr = GetStdHandle(STD_ERROR_HANDLE);
    HANDLE hOut = GetStdHandle(STD_OUTPUT_HANDLE);
    if (hErr && hErr != INVALID_HANDLE_VALUE && GetFileType(hErr) != FILE_TYPE_UNKNOWN) canWrite = 1;
    else if (hOut && hOut != INVALID_HANDLE_VALUE && GetFileType(hOut) != FILE_TYPE_UNKNOWN) canWrite = 1;
    // 报: stderr 可写 ⇒ 两个 raise 尾巴已经把号/描述/回溯写到那儿了 (口径照旧);
    //       不可写 (双击起的 GUI 程序) ⇒ 那条 stderr 写不进去 ⇒ 这里弹 VB6 风格对话框。
    if (!canWrite) {
        wchar_t msg[512];
        BSTR d = vb6_err.description;
        swprintf(msg, 512, L"Run-time error '%d':\n%ls", (int)errNum,
                 d ? (const wchar_t*)d : L"(no description)");
        MessageBoxW(NULL, msg, L"VB6 Runtime Error", MB_ICONERROR | MB_OK);
    }
    // 这一枚异常在宿主这一层**了结了**: 清 Err、清「未结的异常」状态 —— 否则下一个
    //   事件会看见一枚陈旧的 Err (VB6 口径下应用已经结束, 没有「下一个事件」;
    //   宿主模型继续跑 ⇒ 得自己收干净)。
    vb6_ErrClear();
    vb6_err_active = 0;
    vb6_err_in_handler = 0;
    // 口径: C3_HOST_ERR_VB6=1 ⇒ 照 VB6 结束进程; 默认 ⇒ 继续。
    //   判据**不能**用仓里常见的 `GetEnvironmentVariableA(name, NULL, 0) > 0`: 那个写法问的是
    //   「缓冲区要多大」, 对**存在但为空**的变量返回 1 (含结尾 null 的长度) ⇒ 空串会被判成
    //   「已设」⇒ 本机第一跑就把口径切成了 VB6 (进程照旧死, 退出码 5) —— 踩过。
    //   这里改成**取到值再判**: 空串 = 没设; 显式 "0" = 关; 其余 = 开。
    {
        char buf[16];
        DWORD n = GetEnvironmentVariableA("C3_HOST_ERR_VB6", buf, (DWORD)sizeof(buf));
        if (n == 0) return 0;                 /* 没设 / 空值 ⇒ 默认口径 */
        if (buf[0] == '0') return 0;         /* 显式 0 ⇒ 关 */
        return 1;
    }
}


// C3_ERR_TRACE 探针 (只看, 不改行为)。两个 raise 出口共用这一处 —— 以前只有
// vb6_ErrRaise 那一路有探针, 而 PD 实测那次走的是 vb6_RaiseError, 于是探针
// 一行未出、取证入口等于没有 (账 §56.71 记的那个「看不出是谁在跳」)。
static void vb6_err_trace_raise(const char* site, int32_t errNum) {
    if (GetEnvironmentVariableA("C3_ERR_TRACE", NULL, 0) <= 0) return;
    {
        char here = 0;
        HMODULE hSelfTr = GetModuleHandleA(NULL);
        int32_t fi;
        fprintf(stderr, "[C3_ERR_TRACE] raise=%d jmp=%p here=%p delta=%ld set=%d act=%d top=%d ret_rva=0x%lx site=%s\n",
                (int)errNum, (void*)vb6_error_jmp_ptr, (void*)&here,
                (long)((char*)vb6_error_jmp_ptr - &here),
                (int)vb6_error_jmp_set, (int)vb6_err_jmp_active,
                (int)vb6_err_stack_top,
                (unsigned long)((char*)_ReturnAddress() - (char*)hSelfTr),
                site ? site : "?");
        for (fi = 0; fi < vb6_err_stack_top && fi < 8; fi++) {
            unsigned long long feip = 0, fsp = 0;
            vb6_err_jmp_info((void*)vb6_err_stack[fi].jmp_ptr, &feip, &fsp);
            // b726: 补 push_by —— 这一格**是谁压的** (发码出来的那条 call 之后的
            //   地址; 绝对地址 + 已减基址的 RVA) ⇒ 崩的那一刻就能指名「栈上这几格
            //   各归谁」, 也就能一眼看出「死帧是被谁装上的、谁一直没还原」。
            fprintf(stderr, "[C3_ERR_TRACE]   frame[%d] id=%u jmp=%p eip=0x%llx sp=0x%llx push_by=0x%llx push_by_rva=0x%llx act=%d next=%d\n",
                    (int)fi, (unsigned)vb6_err_stack[fi].id, (void*)vb6_err_stack[fi].jmp_ptr,
                    feip, fsp,
                    (unsigned long long)vb6_err_stack[fi].by,
                    vb6_err_rva((unsigned long long)vb6_err_stack[fi].by),
                    (int)vb6_err_stack[fi].jmp_active, (int)vb6_err_stack[fi].resume_next);
        }
        /* b725: 这一跳的落点**出自错误栈的哪一格**? 找那格 jmp_ptr == 落点的那一格,
         * 打出它的帧号 ⇒ 台账里能把「这一跳的落点」与「错误栈的某一格」对上号
         * (PD 那一跑就是 frame[3] = 落点 = 一枚已失效的 ShowPDDialog 帧)。 */
        {
            int32_t found = -1;
            for (fi = 0; fi < vb6_err_stack_top; fi++) {
                if (vb6_err_stack[fi].jmp_ptr == vb6_error_jmp_ptr) { found = fi; break; }
            }
            if (found >= 0) {
                fprintf(stderr, "[C3_ERR_TRACE]   landing_from_entry id=%u idx=%d\n",
                        (unsigned)vb6_err_stack[found].id, (int)found);
            } else {
                fprintf(stderr, "[C3_ERR_TRACE]   landing_from_entry id=-1 (not in the error stack)\n");
            }
        }
        /* b724 (取证): 解码**落点那枚帧**的 jmp_buf —— 打它的 saved RIP / RSP。
         *   · saved RIP 可直接对 .map 符号化 ⇒ 一眼看出那枚帧属于**哪个过程**;
         *   · saved RSP 与当前 SP 一比 ⇒ 判它是**活帧**还是**陈旧帧**。
         * 偏移是**实测**的 (tools/jmpbuf/jmpbuf_probe.c, 与 MSVC <setjmp.h> 的
         * _JUMP_BUFFER 完全一致):
         *   x64: saved Rip @0x50, saved Rsp @0x10 (sizeof(jmp_buf)=256)
         *   x86: saved Eip @0x14, saved Esp @0x10 (sizeof(jmp_buf)=64)
         * 只看不改行为; 死帧的缓冲可能已被踩 ⇒ 读它用 __try 兜住; 并且把原始
         * 字节一并打出来 —— 万一布局判错, 离线还能自己挑那几格。
         * rsp_delta 的基准是 _AddressOfReturnAddress() (≈ 报错点的 SP); 栈往上长,
         * 所以祖先帧的 saved RSP **大于**当前 SP (delta>0), 往下(更深)的帧更小。 */
        if (vb6_error_jmp_ptr) {
            unsigned char* jb = (unsigned char*)vb6_error_jmp_ptr;
            ULONG_PTR hereSp = (ULONG_PTR)_AddressOfReturnAddress();
            ULONG_PTR rip = 0, rsp = 0;
            int32_t ok = 0, wi;
            __try {
#if defined(_M_X64)
                rip = (ULONG_PTR)*(const unsigned __int64*)(jb + 0x50);
                rsp = (ULONG_PTR)*(const unsigned __int64*)(jb + 0x10);
#elif defined(_M_IX86)
                rip = (ULONG_PTR)*(const unsigned long*)(jb + 0x14);
                rsp = (ULONG_PTR)*(const unsigned long*)(jb + 0x10);
#endif
                ok = 1;
            } __except (EXCEPTION_EXECUTE_HANDLER) { ok = 0; }
            if (ok) {
                fprintf(stderr, "[C3_ERR_TRACE]   landing rip=0x%llx rip_rva=0x%llx rsp=0x%llx rsp_delta=%lld in_image=%d\n",
                        (unsigned long long)rip,
                        (unsigned long long)(rip - (ULONG_PTR)hSelfTr),
                        (unsigned long long)rsp,
                        (long long)((long long)rsp - (long long)hereSp),
                        (int)((rip > (ULONG_PTR)hSelfTr + 0x1000) &&
                              (rip < (ULONG_PTR)hSelfTr + (ULONG_PTR)0x8000000)));
                for (wi = 0; wi < 12; wi++) {
#if defined(_M_X64)
                    unsigned __int64 v = 0;
                    __try { v = *(const unsigned __int64*)(jb + wi * 8); }
                    __except (EXCEPTION_EXECUTE_HANDLER) { v = 0; }
                    fprintf(stderr, "[C3_ERR_TRACE]   jb[%d] off=0x%02x val=0x%016llx\n",
                            (int)wi, (int)(wi * 8), (unsigned long long)v);
#elif defined(_M_IX86)
                    unsigned long v = 0;
                    __try { v = *(const unsigned long*)(jb + wi * 4); }
                    __except (EXCEPTION_EXECUTE_HANDLER) { v = 0; }
                    fprintf(stderr, "[C3_ERR_TRACE]   jb[%d] off=0x%02x val=0x%08lx\n",
                            (int)wi, (int)(wi * 4), (unsigned long)v);
#endif
                }
            } else {
                fprintf(stderr, "[C3_ERR_TRACE]   landing jb unreadable\n");
            }
        }
        /* 账 §56.67f: 错误栈只记 handler 帧, 看不出是**谁**抛的 (例: raise=9 落在
         * vb6_SaElemFail, 但调用点是谁不知道)。这里沿当前栈扫一小段, 只认本 exe 镜像
         * 范围内的值当返回地址, 打 RVA —— 只为符号化, 不改控制流。 */
        {
            ULONG_PTR* sp = (ULONG_PTR*)_AddressOfReturnAddress();
            ULONG_PTR base = (ULONG_PTR)hSelfTr;
            ULONG_PTR limit = base + (ULONG_PTR)0x8000000;  /* 128MB 上限, 只做范围闸 */
            int32_t n, shown = 0;
            for (n = 0; n < 96 && shown < 16; n++) {
                ULONG_PTR v = sp[n];
                if (v > base + 0x1000 && v < limit) {
                    fprintf(stderr, "[C3_ERR_TRACE]   st[%d] rva=0x%lx\n",
                            (int)n, (unsigned long)(v - base));
                    shown++;
                }
            }
        }
        /* 账 b745: x86 的 fs:[0] SEH 注册链只读走查 —— b724/b738 记「x86 SEH 链读数仍欠」。
         * CaptureStackBackTrace 只给 VEH/派发链、应用帧靠线性扫描, 都看不到 OS 真要展开的
         * 异常登记链(SEH frame 单链表 NtTib.ExceptionList)。这里沿它走一遍, 每格打
         * prev/handler(handler 落本 exe 则打 RVA 供符号化)。**纯只读**;整段已在 C3_ERR_TRACE
         * 门内(env 不开⇒一行不出、对生产/PD 零影响);其内 __try 只护住读可疑内存, 与同文件
         * 既有 trace(__try 读 jb/landing)同口径,**不在 longjmp 那一跳的基础上新增 SEH 作用域**;
         * 不改控制流。x64 是表式 SEH、无运行期链, 故 #ifdef _M_IX86。 */
#if defined(_M_IX86)
        {
            ULONG_PTR sbase = (ULONG_PTR)hSelfTr;
            ULONG_PTR slit  = sbase + (ULONG_PTR)0x8000000;   /* 128MB 范围闸, 与上方同源 */
            ULONG_PTR rec = 0;
            __try { rec = (ULONG_PTR)__readfsdword(0); }      /* NtTib.ExceptionList = fs:[0] */
            __except (EXCEPTION_EXECUTE_HANDLER) { rec = 0; }
            int32_t si = 0;
            while (rec && si < 48) {
                ULONG_PTR prev = 0, handler = 0;
                __try {
                    prev    = *(const ULONG_PTR*)rec;
                    handler = *(const ULONG_PTR*)(rec + sizeof(ULONG_PTR));
                } __except (EXCEPTION_EXECUTE_HANDLER) { break; }
                if (handler > sbase + 0x1000 && handler < slit)
                    fprintf(stderr, "[C3_ERR_TRACE]   seh[%d] rec=0x%lx prev=0x%lx handler_rva=0x%lx\n",
                            si, (unsigned long)rec, (unsigned long)prev, (unsigned long)(handler - sbase));
                else
                    fprintf(stderr, "[C3_ERR_TRACE]   seh[%d] rec=0x%lx prev=0x%lx handler=0x%lx (outside exe)\n",
                            si, (unsigned long)rec, (unsigned long)prev, (unsigned long)handler);
                if (prev == 0 || prev == 0xFFFFFFFF || prev <= rec) break;   /* 到头 / 防走飞 */
                rec = prev; si++;
            }
            fprintf(stderr, "[C3_ERR_TRACE]   seh_chain_len=%d\n", si);
        }
#endif
        fflush(stderr);
    }
}

void vb6_ErrRaise(int32_t errNum, BSTR source, BSTR description) {
    ++vb6_err_serial;
    vb6_err.number = errNum;
    // §11.217 (第二百三十四刀): 真机 .temp/k225p/P329 的 E7/E9 —— `n = CLng(v)`（13）与
    // `d = 1 / 0`（11）之后 `Err.Source` 都是 **工程名**（"P329"），而不是 C3 内部那两枚
    // "VBA.Information"/"VBA.Conversion" 占位符（那是写给人看的位置标签，从来不是 VB6 的
    // Err.Source）。口径：NULL 与那两枚内部串都算「运行期错误」⇒ 用播种的工程名；
    // 用户 `Err.Raise n, src, desc` 给的 src 一律原样保留（E3 = [mySrc]）。
    // §11.218 (第二百三十五刀): 真机 .temp/k226p/P330 的 A2/A9 —— `Err.Raise 5`（省掉 source 与
    // description）**不会清掉**已经存在的那两格：A2 读到 [s1]/[d1]（前面刚赋过），A9 读到
    // [P330]/[x]（source 空 ⇒ 补工程名，description 非空 ⇒ 保留）。所以「缺参」不是「清空」，
    // 而是「没有值时才补」：source 空 ⇒ 工程名，description 空 ⇒ 号对应的默认文本。
    // 内部 raise（传了 VBA.* 位置标签的那一族）不算「缺参」：它是一次新的运行期错误，
    // source 照旧翻成工程名，description 走默认表。
    const int sourceMissing = (source == NULL);
    if (sourceMissing) {
        source = (vb6_err.source && *vb6_err.source) ? vb6_err.source : vb6_err_source_seed;
    } else if (vb6_ErrSourceIsInternal(source)) {
        source = vb6_err_source_seed;
    }
    vb6_err.source = source;
    // §11.217 第二半: 真机 E9 的 Description 是 "Division by zero"，而
    // vb6_ErrRaiseNumber(11) 以前交的是 NULL ⇒ Err.Description 空串。号与描述属于同一个
    // 权威，所以描述表也住这一处: 调用方给了就一字不改，没给才查表（表里没有就留空）。
    if (!description) {
        description = (sourceMissing && vb6_err.description && *vb6_err.description)
                          ? vb6_err.description
                          : vb6_ErrDefaultDescription(errNum);
    }
    vb6_err.description = description;
    // §11.249 (第二百六十七刀): 报错 = 有一枚「未结的异常」了 —— `Resume` 自此合法（真机 C1）。
    vb6_err_active = 1;
    // 第一百九十三刀 (§11.176): Resume Next 不再「就地返回」。
    //   真机的 A5 读数（.temp/k191p/p217.txt）是 `Call PEscape` 之后 `hits` **不动** ——
    //   raise 一发生，被调方的剩余语句与调用方这条语句**都不再执行**，控制流直接落到
    //   最近的 Resume Next 帧（安装者可能是调用方，不一定是 raise 发生的那一层）。
    //   所以这里先走 longjmp（帧由发码侧的 On Error Resume Next 装好），没帧才回到旧的
    //   就地返回（比如只是一堆 RTL 内部 raise、外层还没装过帧）。
    //
    // b731 (第三十刀): 跳之前先**自愈** —— 台账顶上压着死格时, 全局落点可能已经悬垂
    //   (那枚死格的主人早已返回 / 被 native 展开越过, 它的 Restore 永远不会再跑)
    //   ⇒ 这一跳会 longjmp 进一枚**死帧** ⇒ STATUS_LONGJUMP(0x80000026)
    //   ⇒ 内核包成 0xC000041D。自愈把死格弹掉、把全局状态还原回那个死过程之前的
    //   样子 ⇒ 落点重新是活的。自愈会改写全局状态 ⇒ 落点条件要**重新问一遍**。
    //   cur_sp = 本过程(报错点)调用点的栈指针 (返回地址槽 + sizeof(void*))。
    vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));
    if (vb6_err_jmp_active && vb6_error_jmp_set && vb6_error_jmp_ptr) {
        /* 账 §56.71 诊断 + b723 修复: 探针与「弹掉被跨过的那一格」都在上面那两处
         * 主人里 (两个 raise 出口共用) —— 以前探针只有 vb6_ErrRaise 这一路,
         * PD 实测那次走的是 vb6_RaiseError, 于是取证入口等于没有。 */
        vb6_err_trace_raise("vb6_ErrRaise", errNum);
        // b731: 弹栈改成 **pop-to-depth** (按落点记下的台账深度戳), 不再按值匹配连续段。
        vb6_err_drop_skipped_frame(vb6_error_jmp_ptr);
        // §11.249 (第二百六十七刀): 这里**不再**置 `vb6_err_in_handler` —— 这一跳的落点可能是
        //   GoTo 标签的 handler（发码没点会自己置 1），也可能是 `Resume Next` 的 dispatch
        //   （那不是 handler，出来时 Err 要留着：真机 P253 B3 的 `done err=7`）。
        vb6_err_active = 1;
        longjmp(*vb6_error_jmp_ptr, errNum);
    }
    if (vb6_err_resume_next) return;
    // 未处理错误: 显示消息并退出
    // 定位调用点用: C3_COM_TRACE 下打印返回地址 (RVA 可对 -g 产出的 .map 符号化)
    if (GetEnvironmentVariableA("C3_COM_TRACE", NULL, 0) > 0) {
        /* 定位调用点用: 打**绝对返回地址**与**本模块基址** —— 两者相减才是 RVA,
           可对 `-g` 产出的 .map 符号化。以前只打绝对地址, 而 exe 开着 ASLR
           (首选基址 0x400000 与实际加载基址无关), 拿不到 RVA 就无从符号化
           (实测踩过: 先按 "基址 = 0xB10000" 猜, 反推出的 RVA 落在 **资源段**)。 */
        HMODULE hSelfDbg = GetModuleHandleA(NULL);
        fprintf(stderr, "[C3_ERR] unhandled raise %d from %p base=%p rva=0x%lx\n",
                (int)errNum, _ReturnAddress(), (void*)hSelfDbg,
                (unsigned long)((char*)_ReturnAddress() - (char*)hSelfDbg));
        fflush(stderr);
    }
    fwprintf(stderr, L"Unhandled error %d", (int)errNum);
    if (description) fwprintf(stderr, L": %s", description);
    fwprintf(stderr, L"\n");
    // b732 (第三十一刀): 宿主 (消息泵那一层) 装了落点吗? ⇒ 把这枚未处理错误**交回宿主**,
    //   由宿主处置 (默认: 报完让应用继续; C3_HOST_ERR_VB6=1 ⇒ 照 VB6 结束进程)。
    //   宿主没装 ⇒ 照旧 ExitProcess (口径一个字不变)。
    if (vb6_host_err_jump(errNum)) return;
    ExitProcess(errNum);
}

void vb6_ErrRaiseNumber(int32_t errNum) {
    vb6_ErrRaise(errNum, NULL, NULL);
}

// §11.271 (第二百八十九刀): `Error n` **语句**的口径（真机 P313 E01..E10）：
//   · 号先按 VB6 的 CLng 取整 —— 5.6 ⇒ 6（报 Overflow）、5.4 ⇒ 5；
//   · 0 / 负数 / >65535 一律**改报 5**（注意与 `Error(n)` 函数面不同：函数面 `Error(65536)` 报 6、
//     负数给 "Application-defined or object-defined error"）；
//   · 其余照号报，描述走默认表（3000 这种未登记的给兜底句 "Application-defined or object-defined error"）；
//   · Err.Source 走 vb6_ErrRaise 的老口径（省略 ⇒ 工程名）。
void vb6_ErrorStmt(double nArg) {
    const int32_t errNum = vb6_CLng(nArg);
    if (errNum <= 0 || errNum > 65535) { vb6_ErrRaise(5, NULL, NULL); return; }
    vb6_ErrRaise(errNum, NULL, NULL);
}

// §11.219 (第二百三十六刀): VB6 的 `Err.Raise` 是**五**参（number, source, description,
// helpfile, helpcontext）。真机 .temp/k227p/P331 的 B4 `Err.Raise 5,"s1","d1","hf",7`
// 之后读回 [hf]/7，而 B2 省略后两参时保留已存的 h1/42。
// 三参那一枚一字不动（仓里 34 处 raise 站点都走它），五参这一层只补最后两格：
// ⚠ 两格必须在调用 vb6_ErrRaise **之前**写 —— 它会 longjmp（有帧时下面一行永远跑不到）。
// 口径：helpFile 非 NULL 才写，helpContext 非 0 才写（缺参 = 保留旧值）。
void vb6_ErrRaiseEx(int32_t errNum, BSTR source, BSTR description, BSTR helpFile,
                    int32_t helpContext) {
    // §11.222 (第二百四十刀): `Err.Raise` 的号先过一道门，而且必须在写任何一格**之前**。
    // 真机 .temp/k230p/P338 的 K1/K2/K3：非法号（0 或 > 65535）时 VB6 改报 5 ——
    // 号与描述都换成 5 那一套（连显式给的 d0 也丢），而先前存的 help 两格**原样留着**
    // （K2 给的 hf2/99 不生效，读回仍是旧的 hf1/88）。所以这里只接一次新 raise 5、直接返回，
    // 三个写入都不做。
    if (errNum == 0 || errNum > 65535) { vb6_ErrRaise(5, NULL, NULL); return; }
    if (helpFile) vb6_err.helpFile = vb6_BSTR_FromStr(helpFile);
    if (helpContext != 0) vb6_err.helpContext = helpContext;
    vb6_ErrRaise(errNum, source, description);
}

// §11.218 (第二百三十五刀): `Err.Source = v` / `Err.Description = v` 的写面。
// 真机 .temp/k226p/p330.txt 的 A1/A4/A5/A7/A10: 赋值只动那一格文本，`Err.Number` **不动**
// （A1/A4-A7/A10 的号仍是 0，A8 赋描述之后号仍是 13），`Err.Clear` 才把两格一起清掉。
// 所有权: 与 vb6_ErrRaise 同口径 —— 存一份**真 BSTR**（读侧按 BSTR 取长度，宽字面量会读成
// 空串，§11.217 实测）。旧的副本不释放: 与 raise 站点造 BSTR 一样属于既有口径，本刀不另造一格。
void vb6_ErrSetSource(BSTR value) {
    vb6_err.source = value ? vb6_BSTR_FromStr(value) : NULL;
}

void vb6_ErrSetDescription(BSTR value) {
    vb6_err.description = value ? vb6_BSTR_FromStr(value) : NULL;
}

// Task #44 / ai/032: '/'、Mod、\ 及无符号/64 位档的 helper 已改为
// vb6rtl_builtin.h 的 static inline（生成代码 /O2 可内联并常量折叠）；零除数语义仍是
// vb6_ErrRaiseNumber(11)，On Error Resume Next 下记录 Err.Number=11 并返回 0。
// ============================================================
// P24-Bug2: Variant比较函数
// 简化VB6语义: 两端都是字符串→字符串比较, 否则→Double数值比较
// ============================================================

static double vb6_VarToDouble_internal(vb6_VARIANT* v) {
    if (!v) return 0.0;
    switch ((vb6_vartype)v->vt) {
        case (vb6_vartype)VT_I2: return (double)v->iVal;
        case (vb6_vartype)VT_I4: return (double)v->lVal;
        /* 账 #230 §B137（第二十九刀）: VT_I8 以前没有档 —— default 交 0.0，于是**任何** 64 位
         * 整数档案的 Variant 在比较面都被抹成 0：`VarPtr(x) <> 0` 在 x64 实测答 False
         * （Fix 082 那条装箱本身就是 VT_I8），句柄进 Variant 槽之后与它自己比也答不等。
         * 取数一侧 (VariantToLong/ToBoolean/ToDouble/ToIntPtr) 早就有 VT_I8 档，只有这里漏了。 */
        case (vb6_vartype)VT_I8: return (double)v->llVal;
        /* ai/032 §6.6: 无符号两档同格 —— 缺档同样把整档抹成 0.0 (VT_I8/VT_DECIMAL 同款坑)。 */
        case (vb6_vartype)VT_I1:  return (double)v->sbVal;   /* ai/032 §6.9 */
        /* 第404格: Byte (VT_UI1=17) 以前两张表都没有档 —— 比较面把它抹成 0.0,
         * 于是 `b1 <> b2` 对任何两个 Byte 都答 False(实测 FindByteArray 恒答 0:
         * 'a' vs 'x' 判等)。装箱口 vb6_VariantByte 用的正是这一档。 */
        case (vb6_vartype)VT_UI1: return (double)v->bVal;
        case (vb6_vartype)VT_UI2: return (double)v->usVal;   /* ai/032 §6.9 */
        case (vb6_vartype)VT_UI4: return (double)v->ulVal;
        case (vb6_vartype)VT_UI8: return (double)v->ullVal;
        /* 账 #305 §B143: 这一处是「比较走哪个数值」的口(第二十九刀给它补的是 VT_I8)。
         * Decimal 没档 ⇒ default 交 0.0，`(CDec(5) = 5)` 实测 False。补这一格就同时
         * 通六条比较与它们的 Long 形 —— Eq/Ne/Lt/Gt/Le/Ge 全从这里取数，
         * 所以换算依旧只问 vb6_DecimalToR8，不留第二条十进制拼装。 */
        case (vb6_vartype)VT_DECIMAL: { double dv = 0.0; vb6_DecimalToR8(*v, &dv); return dv; }
        case (vb6_vartype)VT_R4: return (double)v->fltVal;
        case (vb6_vartype)VT_R8: return v->dblVal;
        /* 账 #257 第十一层: **VT_DATE 以前没有档** ⇒ 落 default 交 0.0 —— 与上面 VT_I8
         * (账 #230 §B137)、VT_DECIMAL (账 #305 §B143) 是**同一个坑的第三处**: 每缺一档,
         * 该档的 Variant 在比较面上就被整体抹成 0。VT_DATE 与 VT_R8 同存 dblVal
         * (vb6_VariantDate 就是这么装的), 所以这一格直接取 dblVal。
         *
         * 实测 (ComCtlsDemo DTPicker.ctl 的 `Property Let Value`):
         *     If DateValue >= Me.MinDate And DateValue <= Me.MaxDate Then ...
         * DateValue 经上面那句 `DateValue = CDate(DateValue)` 已是 **VT_DATE**,
         * 而 `Me.MinDate` 被包成 VT_R8 的 2.0 ⇒ 左边读成 0.0 ⇒ `0.0 >= 2.0` **恒假**
         * ⇒ 误 Err.Raise 35773 "A date was specified that does not fall within the
         * MinDate and MaxDate properties" ⇒ 未处理 ⇒ 启动即退。
         * 注意同一文件里 `Property Let MinDate` 的同类守卫 `If Value > Me.MaxDate` 走的是
         * **裸 double 比较** (两边都是 double, 不经 Variant), 所以它一直是好的 ——
         * 这也是为什么这个坑只在这一处暴露。 */
        case (vb6_vartype)vb6_vtDate: return v->dblVal;
        case (vb6_vartype)VT_BOOL: return v->boolVal ? -1.0 : 0.0;
        case (vb6_vartype)VT_BSTR: {
            if (!v->bstrVal) return 0.0;
            return wcstod(v->bstrVal, NULL);
        }
        default: return 0.0;
    }
}

static int32_t vb6_VarIsString(vb6_VARIANT* v) {
    return v && v->vt == (vb6_vartype)VT_BSTR;
}

/* 账 §38 (ucTreeView Form3/Form5 文字截断的上游): VB6 的 Variant 比较对
   **字符串 vs 数值**有专有次序 —— 数值侧恒小于字符串侧, 与字符串内容能否转数无关。
   真 VB6 (/make 编译实测): "0" = 0 → False / "0" > 0 → True / "1" < 2 → False /
   0 < "x" → True。旧实现把字符串按 wcstod 折成数值再比, 于是
   ucTreeViewPlus.ctl:1487 的 `If N.Image > 0` (Image 是 Variant 字符串键
   "John_Perez") 恒假 ⇒ 行框 Rect.Right 不加图片宽度 ⇒ 文字与图片重叠/被截断。
   注意这**不**适用于类型化 String (`Dim s As String` vs 数值仍按数值转换, 实测
   `0 = s` 为 True) —— 那条路 cgen 根本不进 VarCmp*, 由这里改动影响不到。
   VT_EMPTY 是"随对方"档: 与数值比当 0, 与字符串比当 "". */
static int32_t vb6_VarIsNumber(vb6_VARIANT* v) {
    if (!v) return 0;
    switch ((vb6_vartype)v->vt) {
        case (vb6_vartype)VT_I1: case (vb6_vartype)VT_I2:
        case (vb6_vartype)VT_I4: case (vb6_vartype)VT_I8:
        case (vb6_vartype)VT_UI2: case (vb6_vartype)VT_UI4:
        case (vb6_vartype)VT_UI1:
        case (vb6_vartype)VT_UI8:
        case (vb6_vartype)VT_R4: case (vb6_vartype)VT_R8:
        case (vb6_vartype)VT_BOOL: case (vb6_vartype)VT_DECIMAL:
        case (vb6_vartype)vb6_vtDate:
            return 1;
        default:
            return 0;
    }
}

/* 返回 a 相对 b 的次序: -1 / 0 / 1。六个比较出口共用这一份, 不留第二条口径。 */
/* 第403格附2: 字符串能否**完整**转成数 (VB6 二元比较的隐式转换口径).
   真机 (VB6Mini /make, .temp/vcmp6) 实测:
     "42" = 42  → True     "42.0" = 42 → True     " 42 " = 42 → True
     "abc" = 42 → False    "42abc" = 42 → False    "" = 0 → False
     "abc" > 42 → True     "abc" < 42 → False
   即: 能完整转数就按数值比, 否则才退回「数值 < 字符串」。允许首尾空白与
   正负号/小数/指数; 首字符必须是数字/符号/小数点, 且必须整串吃完。 */
static int vb6_TryNumValQuiet(const wchar_t* s, double* out) {
    if (!s) return 0;
    const wchar_t* p = s;
    while (*p == L' ' || *p == L'\t' || *p == L'\r' || *p == L'\n') ++p;
    const wchar_t* e = p + wcslen(p);
    while (e > p && (e[-1] == L' ' || e[-1] == L'\t' || e[-1] == L'\r' || e[-1] == L'\n')) --e;
    size_t n = (size_t)(e - p);
    if (n == 0 || n >= 64) return 0;
    wchar_t buf[64];
    memcpy(buf, p, n * sizeof(wchar_t));
    buf[n] = 0;
    if (!(buf[0] == L'+' || buf[0] == L'-' || buf[0] == L'.' ||
          (buf[0] >= L'0' && buf[0] <= L'9'))) return 0;
    wchar_t* endp = NULL;
    double v = wcstod(buf, &endp);
    if (!endp || *endp != 0) return 0;
    if (out) *out = v;
    return 1;
}

static int vb6_VarCmpOrder(vb6_VARIANT* a, vb6_VARIANT* b) {
    /* §11.191 (第二百零八刀): 两处补档, 都来自真机 `.temp/k208p/p249.txt`:
       · **Null 参与比较** —— VB6 的结果是 Null, 六个出口全假 (Z5: `d > Null` 答 0、Err=0)。
         旧实现把 Null 按 0 解包 ⇒ `d > Null` 答真。用 2 表示“无序”, 下面六个出口各自
         把它当假 (Ne 也算假 —— 否则 `<>` 会反着开口)。
       · **VT_DATE 与文本** —— 文本按**日期**解析再比序列 (Z1/Z2/Z8 真机为真), 不是
         “数值恒小于串”; 解析不了时 VB6 答假且**不报错** (Z4), 所以走静默解析。 */
    if ((a && a->vt == (vb6_vartype)VT_NULL) || (b && b->vt == (vb6_vartype)VT_NULL))
        return 2;
    int as = vb6_VarIsString(a), bs = vb6_VarIsString(b);
    int ad = (a && a->vt == (vb6_vartype)vb6_vtDate);
    int bd = (b && b->vt == (vb6_vartype)vb6_vtDate);
    if (ad && bs) {
        double dv = 0.0;
        if (!vb6_TryDateValQuiet(b->bstrVal, &dv)) return 2;
        double da = vb6_VarToDouble_internal(a);
        return da < dv ? -1 : (da > dv ? 1 : 0);
    }
    if (bd && as) {
        double dv = 0.0;
        if (!vb6_TryDateValQuiet(a->bstrVal, &dv)) return 2;
        double db = vb6_VarToDouble_internal(b);
        return dv < db ? -1 : (dv > db ? 1 : 0);
    }
    int ae = a && a->vt == (vb6_vartype)VT_EMPTY;
    int be = b && b->vt == (vb6_vartype)VT_EMPTY;
    if (as && (bs || be)) {
        const wchar_t* sa = a->bstrVal ? a->bstrVal : L"";
        const wchar_t* sb = (bs && b->bstrVal) ? b->bstrVal : L"";
        int c = wcscmp(sa, sb);
        return c < 0 ? -1 : (c > 0 ? 1 : 0);
    }
    if (bs && ae) {
        const wchar_t* sb = b->bstrVal ? b->bstrVal : L"";
        int c = wcscmp(L"", sb);
        return c < 0 ? -1 : (c > 0 ? 1 : 0);
    }
    /* Variant × Variant 档: 数值恒小于字符串 (真机: v="0": n=0: v=n → False)。
       注意与下面 vb6_VarCmpLong* 的 Variant × 标量档不同, 后者按数值比。 */
    if (as && vb6_VarIsNumber(b)) return 1;
    if (bs && vb6_VarIsNumber(a)) return -1;
    double da = vb6_VarToDouble_internal(a);
    double db = vb6_VarToDouble_internal(b);
    return da < db ? -1 : (da > db ? 1 : 0);
}

int32_t vb6_VarCmpEq(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return o == 0 ? -1 : 0; }
int32_t vb6_VarCmpNe(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return (o == 0 || o == 2) ? 0 : -1; }
int32_t vb6_VarCmpLt(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return o == -1 ? -1 : 0; }
int32_t vb6_VarCmpGt(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return o == 1 ? -1 : 0; }
int32_t vb6_VarCmpLe(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return (o == -1 || o == 0) ? -1 : 0; }
int32_t vb6_VarCmpGe(vb6_VARIANT* a, vb6_VARIANT* b) { int o = vb6_VarCmpOrder(a, b); return (o == 0 || o == 1) ? -1 : 0; }

/* Select Case 专用次序: 标签是**静态类型**的字面量时, 真 VB6 把主语先换成标签那一档再比
   —— 与二进制比较那套"数值恒小于字符串"是两条口径 (实测 VB6 /make, 2026-11-07):
     主语 7  + Case "07"  → 不命中 (CStr(7)="7" 与 "07" 串比)
     主语 "07" + Case 7   → 命中   (主语换成数 7)
     主语 7  + Case "abc" → 不命中, 不报错 (CStr(7) vs "abc")
     主语 "s" + Case 7    → 不命中, 不报错 ("s"→0 数比)
   所以标签箱是 BSTR 就串比, 否则数比。只给 cgen_select 的类型化标签那一支用;
   标签本身是 Variant 槽时仍走 vb6_VarCmp* (那是 Variant-Variant 那一档)。 */
static int vb6_VarSelOrderTyped(vb6_VARIANT* a, vb6_VARIANT* b) {
    if (b && b->vt == (vb6_vartype)VT_BSTR) {
        BSTR sa = vb6_CStr(*a);
        const wchar_t* lb = b->bstrVal ? b->bstrVal : L"";
        int c = wcscmp(sa ? sa : L"", lb);
        if (sa) SysFreeString(sa);
        return c < 0 ? -1 : (c > 0 ? 1 : 0);
    }
    double da = vb6_VarToDouble_internal(a);
    double db = vb6_VarToDouble_internal(b);
    return da < db ? -1 : (da > db ? 1 : 0);
}

int32_t vb6_VarSelCmpEq(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) == 0 ? -1 : 0; }
int32_t vb6_VarSelCmpNe(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) != 0 ? -1 : 0; }
int32_t vb6_VarSelCmpLt(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) <  0 ? -1 : 0; }
int32_t vb6_VarSelCmpGt(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) >  0 ? -1 : 0; }
int32_t vb6_VarSelCmpLe(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) <= 0 ? -1 : 0; }
int32_t vb6_VarSelCmpGe(vb6_VARIANT* a, vb6_VARIANT* b) { return vb6_VarSelOrderTyped(a, b) >= 0 ? -1 : 0; }

// Variant vs Long (常见场景: If v > 0 Then)
/* 第403格附2: Variant × **标量** 与 Variant × Variant 是两条口径 —— 真机 (VB6Mini
   /make, .temp/vcmp6/out3.txt) 实测:
     Dim v, n:  v = "0": n = 0
     v = n  → False   (两边都是 Variant: 数值 < 字符串)
     v = 0  → True    (右侧标量: 字符串能完整转数就按数值比)
     v = "42": v = 42 → True;  v = " 42 " → True;  v = "42.0" → True
     "abc"/""/"42abc" 转不了数 → 退回「数值 < 字符串」("abc" > 42 为真)
   Null 仍是无序 (六个出口全假)。 */
static int vb6_VarCmpScalarOrder(vb6_VARIANT* a, double b) {
    if (a && a->vt == (vb6_vartype)VT_NULL) return 2;
    if (vb6_VarIsString(a)) {
        double av = 0.0;
        if (!vb6_TryNumValQuiet(a->bstrVal, &av)) return 1;  /* 数值 < 字符串 */
        return av < b ? -1 : (av > b ? 1 : 0);
    }
    double da = vb6_VarToDouble_internal(a);
    return da < b ? -1 : (da > b ? 1 : 0);
}
int32_t vb6_VarCmpLongEq(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return o == 0 ? -1 : 0; }
int32_t vb6_VarCmpLongNe(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return (o == 0 || o == 2) ? 0 : -1; }
int32_t vb6_VarCmpLongLt(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return o == -1 ? -1 : 0; }
int32_t vb6_VarCmpLongGt(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return o == 1 ? -1 : 0; }
int32_t vb6_VarCmpLongLe(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return (o == -1 || o == 0) ? -1 : 0; }
int32_t vb6_VarCmpLongGe(vb6_VARIANT* a, int32_t b) { int o = vb6_VarCmpScalarOrder(a, (double)b); return (o == 0 || o == 1) ? -1 : 0; }

/* b990: Variant × 指针/句柄宽标量 (LongPtr). 整型 Variant 走精确 int64 比较 (不经
 * double, 也不经 int32 截断); 其余档 (字符串/浮点/日期) 沿用 vb6_VarCmpScalarOrder 口径。 */
static int vb6_VarCmpScalarOrderPtr(vb6_VARIANT* a, intptr_t b) {
    if (a) {
        switch ((vb6_vartype)a->vt) {
            case (vb6_vartype)VT_I1:  { int64_t av = a->sbVal;  return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_I2:  { int64_t av = a->iVal;   return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_I4:  { int64_t av = a->lVal;   return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_I8:  { int64_t av = a->llVal;  return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_UI1: { int64_t av = a->bVal;   return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_UI2: { int64_t av = a->usVal;  return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_UI4: { int64_t av = a->ulVal;  return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_UI8: { int64_t av = (int64_t)a->ullVal; return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_BOOL: { int64_t av = a->boolVal ? -1 : 0; return av < (int64_t)b ? -1 : (av > (int64_t)b ? 1 : 0); }
            case (vb6_vartype)VT_DECIMAL: break; /* delegates to vb6_VarCmpScalarOrder (double path) */
            default: break;
        }
    }
    return vb6_VarCmpScalarOrder(a, (double)b);
}
int32_t vb6_VarCmpLongPtrEq(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return o == 0 ? -1 : 0; }
int32_t vb6_VarCmpLongPtrNe(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return (o == 0 || o == 2) ? 0 : -1; }
int32_t vb6_VarCmpLongPtrLt(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return o == -1 ? -1 : 0; }
int32_t vb6_VarCmpLongPtrGt(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return o == 1 ? -1 : 0; }
int32_t vb6_VarCmpLongPtrLe(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return (o == -1 || o == 0) ? -1 : 0; }
int32_t vb6_VarCmpLongPtrGe(vb6_VARIANT* a, intptr_t b) { int o = vb6_VarCmpScalarOrderPtr(a, b); return (o == 0 || o == 1) ? -1 : 0; }


void vb6_RaiseError(int32_t errNum, BSTR description) {
    // C30-11 第九十三刀: 与 vb6_ErrRaise 同一句 —— **报错就要动序号**。
    // 以前这两枚对序号的态度不一样（ErrRaise ++、RaiseError 不动），于是凡走这一枚报出来的
    // 错误（全仓 34 处 / 15 份文件：COM 429/438、FSO、`vb6_NumVal` 的文本 13 …）在赋值站的
    // 语句级守卫那里**一律不可见** ⇒ 语句照样把 0 写进目标。真机口径一成不变：报错即中止语句。
    ++vb6_err_serial;
    vb6_err.number = errNum;
    // §11.217 (第二百三十四刀): 与 vb6_ErrRaise 同一口径 —— 运行期报错的 Err.Source 是
    // **工程名**（真机 .temp/k225p/P329 的 E7 `n = CLng("x")` = 13/[P329]、
    // E9 `d = 1 / 0` = 11/[P329]）。这一枚以前根本不碰 source ⇒ 读回空串。
    vb6_err.source = vb6_err_source_seed;
    vb6_err.description = description;
    // §11.249: 同上 —— 两枚报错出口都要点亮「有异常」这枚状态。
    vb6_err_active = 1;
    // 第一百九十五刀 (§11.178): 与 vb6_ErrRaise 同口径 —— **有帧就先 longjmp**。
    //   以前这里先问 resume_next、答 yes 就就地 return，于是溢出这种走本函数报的错误
    //   （vb6_OvfChk ⇒ RaiseError(6)）在 Resume Next 下只改 Err、语句照样完成：
    //   真机 `r(0) = 300`（r 是 Byte() 数组）是 err 6 且**元素不动**，C3 把 44 写了进去
    //   （.temp/k195p/P227.bas 的 X1/X3）。语句级中止的判据是帧，不是 resume 标志。
    // b731 (第三十刀): 与 vb6_ErrRaise 同口径 —— 跳之前先**自愈** (死格留在台账里
    //   ⇒ 全局落点可能悬垂 ⇒ 这一跳 longjmp 进死帧 ⇒ STATUS_LONGJUMP ⇒ 0xC000041D),
    //   弹栈改成 pop-to-depth。自愈会改写全局状态 ⇒ 落点条件要**重新问一遍**。
    //   cur_sp = 本过程(报错点)调用点的栈指针 (返回地址槽 + sizeof(void*))。
    vb6_err_heal_dead_cells((ULONG_PTR)_AddressOfReturnAddress() + (ULONG_PTR)sizeof(void*));
    if (vb6_err_jmp_active && vb6_error_jmp_set && vb6_error_jmp_ptr) {
        /* b723: 这一路以前**没有探针** ⇒ PD 实测那次 (ShowDialog 返回路径上
         * 0x80000026 → 0xC000041D) 走的就是这里, C3_ERR_TRACE 一行未出。
         * 现在两个 raise 出口共用同一处探针与同一处修复。 */
        vb6_err_trace_raise("vb6_RaiseError", errNum);
        vb6_err_drop_skipped_frame(vb6_error_jmp_ptr);
        // §11.249: 同 vb6_ErrRaise —— in_handler 的置位归落点，不归抛出点。
        vb6_err_active = 1;
        longjmp(*vb6_error_jmp_ptr, errNum);
    }
    if (vb6_err_resume_next) {
        // On Error Resume Next: 忽略错误, 继续执行 (无帧可跳卜时才会走到这里)
        return;
    }
    // 未设置错误处理: 只要有**可写的 std 句柄** (控制台 / 管道 / 文件) 就写 stderr, 只有句柄都不可用
    // (从资源管理器双击起的 GUI 程序) 才弹 VB6 风格对话框。
    // 判据不能用 GetConsoleWindow(): GUI 子系统 exe 从 cmd 里起时 std 句柄**就是**那份控制台,
    // 而它返回 NULL —— 会把本该打到 stderr 的错误变成模态框; 更不能只看"是不是控制台": 批处理/套件
    // 把 stdout/stderr 重定向成管道时, 弹框没人点确定 ⇒ 进程永远卡住 (CI 上表现为 5s 超时被杀)。
    {
        HANDLE hErr = GetStdHandle(STD_ERROR_HANDLE);
        HANDLE hOut = GetStdHandle(STD_OUTPUT_HANDLE);
        int canWrite = 0;
        if (hErr && hErr != INVALID_HANDLE_VALUE && GetFileType(hErr) != FILE_TYPE_UNKNOWN) canWrite = 1;
        else if (hOut && hOut != INVALID_HANDLE_VALUE && GetFileType(hOut) != FILE_TYPE_UNKNOWN) canWrite = 1;
        if (canWrite) {
            wchar_t line[600];
            int n = swprintf(line, 600, L"Unhandled VB6 Error #%d: %ls\n", errNum,
                             description ? description : L"(no description)");
            if (n > 0) vb6_ConWriteErrW(line, n);
#ifdef _WIN32
            /* 3DMenu P-BMP-3D 排查: 把抛错时 C 栈帧按 RVA 打到 stderr,
             * 便于对回生成 .c 定位 (无 PDB 就用模块名+偏移猜函数)。 */
            {
                void* fr[24];
                USHORT fn = CaptureStackBackTrace(0, 24, fr, NULL);
                HMODULE hSelf = GetModuleHandleA(NULL);
                for (USHORT i = 0; i < fn; i++) {
                    wchar_t bl[160];
                    if ((char*)fr[i] >= (char*)hSelf &&
                        (char*)fr[i] < (char*)hSelf + 0x1000000) {
                        swprintf(bl, 160, L"  #%u rva=0x%lX\n", (unsigned)i,
                                 (unsigned long)((char*)fr[i] - (char*)hSelf));
                    } else {
                        swprintf(bl, 160, L"  #%u 0x%p (outside exe)\n",
                                 (unsigned)i, fr[i]);
                    }
                    { int bn = (int)wcslen(bl); if (bn > 0) vb6_ConWriteErrW(bl, bn); }
                }
            }
#endif
            // b732 (第三十一刀): 宿主 (消息泵那一层) 装了落点吗? ⇒ 这枚未处理错误
            //   **交回宿主**: 宿主负责「报给用户」(stderr 不可写时弹 VB6 风格对话框)
            //   与「继续还是结束」(默认继续; C3_HOST_ERR_VB6=1 ⇒ 照 VB6 结束进程)。
            //   位置在**回溯之后** —— 回溯必须在抛出点取, 回到泵上再取就只剩泵的帧了。
            if (vb6_host_err_jump(errNum)) return;
        }
        if (!canWrite) {
            // 无处可写 (双击启动的 GUI 程序): 弹 VB6 风格错误对话框
            //   (宿主装了落点时这一支不走 —— 对话框由宿主那一层弹; 两处都弹会弹两次)。
            wchar_t msg[512];
            swprintf(msg, 512, L"Run-time error '%d':\n%ls",
                     errNum, description ? description : L"(no description)");
            MessageBoxW(NULL, msg, L"VB6 Runtime Error", MB_ICONERROR | MB_OK);
        }
    }
    exit(errNum);
}

// 账 #181: 见 vb6rtl_crash.h 里那条注释 —— 三个出口各记一次。
// 账 #305 §B218 第三百十五刀: 「一次」改成「每个不同的故障地址一次」(定长小表, 按地址去重,
// 口径照 §B188 的 vb6_TermErrClaim)。挡住的是同一个地址的重放 (处理器套处理器 / 同一份递归栈
// 写 4 遍), 不再连带把另一发不同的 AV 一起吃掉。表满 = 不再记, 轨迹文件不许无界长。
#define VB6_CRASH_CLAIM_MAX 12
static const void* volatile vb6_crashClaim[4][VB6_CRASH_CLAIM_MAX];

int vb6_CrashTraceClaim(int slot, const void* faultAddress) {
    int i;
    if (slot < 0 || slot >= 4) return 1;           /* 未知槽位不拦 (宁可多记一份) */
    if (!faultAddress) faultAddress = (const void*)&vb6_crashClaim[slot];  /* 无地址 = 旧口径: 每槽一次 */
    for (i = 0; i < VB6_CRASH_CLAIM_MAX; i++) {
        const void* cur = vb6_crashClaim[slot][i];
        if (cur == faultAddress) return 0;          /* 这一处已经记过了 */
        if (cur == NULL &&
            InterlockedCompareExchangePointer((void* volatile*)&vb6_crashClaim[slot][i],
                                              (void*)faultAddress, NULL) == NULL)
            return 1;
    }
    return 0;
}
