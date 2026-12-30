#pragma once
// 编译器驱动 - 命令行解析 + 编译流程编排

#include "preprocessor/preprocessor.hpp"
#include "ast/ast.hpp"              // 泛型 (G2): Decl/Module AST 类型
#include "semantics/symbol_table.hpp"
#include "semantics/type_system.hpp"
#include "com/typelib_parser.hpp"
#include "common/raw_vtable_abi.hpp"
#include "project/frm_parser.hpp"
#include "driver/static_lib.hpp"    // ai/024: 静态库寻址 (LibSearchPaths)
#include "backend/asm_proc.hpp"     // ai/vb-asm-extension-spec: Asm 过程降级元数据
#include "semantics/generics_registry.hpp"
#include "semantics/interfaces_registry.hpp"  // Interface 契约 (tB, B02)
#include "semantics/coclass_identity.hpp"     // CoClass 身份求解 (tB, B11/C02)
#include "semantics/class_chain_registry.hpp"  // 类继承链 (tB, B07)
#include <array>
#include <cctype>
#include <filesystem>
#include <string>
#include <vector>
#include <memory>
#include <map>
#include <set>
#include <unordered_map>
#include <unordered_set>
#include "common/encoding.hpp"
#include "common/member_array_decl.hpp"   // 账 #476 §B190: 「类 → 动态数组成员 → 声明语法」表
#include "common/class_withevents_field.hpp"  // 「类 → WithEvents 字段 → 源类/处理器」表

namespace vb6c3 {

class Diagnostics;
class SourceBuffer;
class Module;
class SemanticAnalyzer;
class SessionManager;

// 编译选项
struct CompileOptions {
    std::vector<std::string> sourceFiles;   // 源文件列表
    std::string outputFile;                  // 输出文件路径
    std::string outputDir;                   // 输出目录 (默认: output)

    // 目标平台
    std::string target = "win-x64";         // win-x86, win-x64, linux-x64, etc.
    std::string arch = "x64";              // x64 (default) or x86 — output binary architecture
    bool archExplicit = false;             // Task #44: 用户给过 --arch 时 --target 不再翻 arch

    // GUI模式
    std::string guiMode = "native";          // native, webview, none

    // 输出控制
    bool dumpTokens = false;
    bool dumpAST = false;
    bool dumpIR = false;
    bool dumpPreprocess = false;              // 输出预处理后的token列表
    bool dumpSymbols = false;                 // 输出符号表
    bool emitC = false;                       // 输出C代码 (.h/.c)
    bool emitLLVM = false;                   // 输出.ll文件
    bool syntaxOnly = false;                 // 只做语法检查
    bool verbose = false;

    // 条件编译
    std::vector<std::string> defines;        // -d:NAME=VALUE 或 --define NAME=VALUE

    // 优化
    int optimizationLevel = 2;               // 默认 /O2 发布优化；-O 0 可退回 /Od

    // 调试
    bool debugInfo = false;

    // 兼容性
    bool compatCheck = false;                // 跨平台兼容性检查

    // COM TypeLib引用 (P6.3, 前期绑定)
    std::vector<std::string> typelibRefs;    // TypeLib路径或ProgID列表
    // 账 #305 第50刀 (blade-450 重设计点1): 仅命令行 `--typelib` 显式给的引用 (typelibRefs 的
    //   子集)。typelibSinks_ 只收这些源里的纯接口 —— 不吃 vbp Reference=/注册 typelib (否则
    //   IObjectSafety 这类注册纯接口被误收 → 给存量工程新发薄 vtable → 回归, 见 revert 78975eb8)。
    std::vector<std::string> explicitTypelibRefs;
    // 通用纯 vtable 客户端调用：命令行 `--abi-typelib` 指定真实 ABI 类型库。
    // 与 `--typelib` 声明的 VB 友好投影接口按 IID 配对，代码生成只从该库取 ABI 签名。
    std::vector<std::string> abiTypelibRefs;
    bool autoTypelib = true;                 // 自动从源码中提取COM类型并加载TypeLib

    // C30-11 第十一刀（只读诊断）: 把已加载类型库的 coclass/默认接口成员逐条打印出来后退出。
    // 用途只有一个 —— 用**本机真库**生成内建签名表（内置兜底那段），不靠手抄。
    // 不影响正常编译: 不设这个开关时一行不打印、一行不改。
    bool dumpComSigs = false;
    std::string dumpComSigsFilter;            // 可选: 只打包含该子串的类型库/coclass

    // 免注册 COM 运行期模式 (2026-11-04): 空 = 未指定（不注入任何行，行为与改动前一致）
    std::string comMode;                     // direct | manifest | auto
    std::string comManifest;                 // 客户端 manifest 路径（manifest/auto 用）

    // ActiveX DLL (P6.6)
    bool isDll = false;                      // 编译为ActiveX DLL (而非EXE)
    // 标准 EXE 的 DPI 兼容模式: true = 内置清单不写 dpiAware (DPI-unaware,
    // 与 VB6 原版一致, 96dpi 逻辑由系统位图缩放; 字体/布局/VB6 完全一致)。
    bool dpiUnaware = false;
    // 第414格: Type=OleExe (ActiveX EXE) —— 产物仍是 .exe, 但入口是 COM 本地服务器
    // (注册 LocalServer32 + CoRegisterClassObject + 消息泵), 不能按普通 EXE 发 main/控制台。
    bool isActiveXExe = false;
    std::string dllProgId;                   // DLL的ProgID前缀 (如 "MyLib")
    std::string libidStr;                    // P6.13: TypeLib的LibID (UUID格式, 空则自动生成)

    // 窗体调试 (P7)
    bool dumpFrm = false;                    // 输出.frm窗体描述解析结果
    bool extractFrx = false;                 // Fix 195: 把 .frx 设计期取值导出成 VB 代码
    bool keepTemps = false;                   // 保留中间文件 (调试用)

    // 警告抑制 (性能优化): 需要静默的诊断ID列表, 如 --no-warn 3001,3003
    std::vector<int> suppressedWarningIds;

    // 增量编译 (性能优化): 基于内容哈希的obj级缓存, 跳过未变化的.c编译
    bool incremental = false;

    // 静态库搜索根 (ai/024 E2, 批次 T01): `--libdir <dir>` 可重复。
    // 与 vbp 的 `LibDir=` 汇入同一张搜索根表; CLI 的项按 cwd 解析 (用户在命令行
    // 亲手敲的路径), 工程内的相对路径一律以 vbp 目录为基准 —— 两条基准各自诚实。
    std::vector<std::string> libDirs;

    // 附加静态库 (ai/024 M4): `--extra-lib <x>` 可重复 —— 没有对应 Declare 的链接
    // 依赖 (典型: 静态库之间互引)。寻址与静态 Declare 的 Lib 串完全同一条路。
    std::vector<std::string> extraLibs;

    // ai/023 S01: 包搜索根 (--package-root, 可重复)。
    // 与 vbp 的 Package= 同族: 相对路径以【工程目录】为基准 (E2: 不引入 cwd)。
    // 缺省根 <vbp目录>/packages 由 checkPackages 自动追加, 排在显式根之后。
    std::vector<std::string> packageRoots;

    // ai/023 S05: --check-packages 只读模式 —— 解析 Package= 引用、逐文件
    // 校验 sha1/size, 打印结果后退出 (不编译)。用于 CI 里预检包完整性。
    bool checkPackagesOnly = false;
    // §56.52: 跨模块 include 瘦身是**编译器固有行为**, 不提供开关 (用户 2026-11-12 定:
    // 「副作用选项没啥好处」)。理由: 每个模块的头原本把全工程每个模块的头都包进来,
    // 每个 TU 重解析全工程的头 (PD 539 模块, 623 个 TU 合计 6.5 GB 头文本 + 29 万次
    // 头文件打开; 本机单 TU 实测带 include 0.94 s vs 去掉 0.06 s, 94% 是重复劳动)。
    // 普通项目同样受益。
};

// 编译结果
struct CompileResult {
    bool success = false;
    std::string outputFile;
    int errorCount = 0;
    int warningCount = 0;
};

// ai/vb-asm-extension-spec: 一个已发码的 Asm 过程 (过程体 = 单个 Asm 块)
//   moduleBase = 所属模块产物基名 (与 .c 同名) —— 用于命名 <base>_asm.asm
struct EmittedAsmProc {
    std::string moduleBase;
    AsmProcInfo info;
};

// 编译器驱动
class Driver {
public:
    Driver();
    ~Driver();

    // 从命令行参数编译
    CompileResult compile(int argc, char* argv[]);

    // 从选项编译
    CompileResult compile(const CompileOptions& options);

    // 解析命令行参数
    static std::pair<CompileOptions, int> parseArgs(int argc, char* argv[]);

    // 打印帮助/版本
    static void printHelp();
    static void printVersion();

private:
    std::unique_ptr<Diagnostics> diag_;
    std::vector<std::unique_ptr<Module>> modules_;  // 解析产出的AST

    // 类型库符号共享层 (只造一份, 非拥有下发给各模块的 SymbolTable 作回退)。
    // 共享化之前每个模块各自重造一份 (539 模块 × 3042 符号 ≈ 12 GB); 这里只保留基座。
    // 声明在 analyzers_ 之前: 析构顺序 = 逆声明序 ⇒ analyzers_ 先销毁, 不会留下
    // 指向已销毁共享层的裸指针。
    std::unique_ptr<SymbolTable> typelibTable_;
    // 内建对象/函数/常量共享层 (只造一份; 共享链: 模块 → builtinTable_ → typelibTable_)
    std::unique_ptr<SymbolTable> builtinTable_;

    // 语义分析产出 (供代码生成使用)
    std::vector<std::unique_ptr<SemanticAnalyzer>> analyzers_;

    // 窗体描述 (P7, .frm文件解析结果, 按模块名索引)
    std::map<std::string, FrmFile> frmFiles_;

    // ============================================================
    // 泛型 (tB 扩展, G2) — 单态化前端
    // ============================================================
    // 使用点登记表 (parse 期由 Parser 记录, runParser 合并到这里):
    //   key = 扁名小写 (Foo$gen1$Long), value = {模板基名, 实参扁名表}
    struct GenericUseRec { std::string base; std::vector<std::string> args; };
    std::unordered_map<std::string, GenericUseRec> genericUses_;
    // 模板登记表: lower(模板名) → 模板声明 + 宿主模块 + 类型参数名表
    struct GenericTemplateInfo {
        Module* module = nullptr;
        Decl* decl = nullptr;          // TypeDecl / SubDecl / FunctionDecl / PropertyDecl
        std::vector<std::string> typeParams;
    };
    std::unordered_map<std::string, GenericTemplateInfo> genericTemplates_;
    // 泛型类模板 (G4): lower(类名) → 模板 .cls 模块 (本体不发码, 特化=整模块克隆)
    std::unordered_map<std::string, Module*> genericClassTemplates_;
    // 模板只读视图 (analyzer 推断用; 与 genericTemplates_ 同步构建)
    GenRegistry genView_;
    // Interface 契约 (tB, B02): stage 2.7 建好的只读登记表 (小写接口名 → 展平槽表).
    // 挂 Driver 而非某个符号表: 每模块一张符号表, 而接口名是工程级唯一的.
    IfaceRegistry ifaces_;
    std::vector<std::string> ifaceOrder_;  // 登记序, 保证诊断输出确定性
    // 委托式实现 (tB, B10): stage 2.7 Pass D 建好的只读裁决表 (小写类模块名 → Via 子句).
    // 消费方 = 语义层 (据此免掉逐槽 VB3012) 与发码层 (据此转调持有对象的接口槽).
    ViaRegistry vias_;
    // 类继承 (tB, B07a): stage 2.8 建好的只读链登记表 (小写类名 → 父先己后的链).
    // 同上, 挂 Driver 而非符号表; B07b 的成员合并是唯一消费者.
    ClassChainRegistry classes_;
    std::vector<std::string> classOrder_;  // 登记序, 保证诊断输出确定性
    // ai/084a M1: 类成员访问级别预计算表 (小写类名 → 小写成员名 → 级别+定义类)。
    // runSemanticAnalysis 入口处从 AST 声明建表, 之后只读, 经 setMemberAccessTable 下发。
    // 不 visit 期查符号表的理由见 symbol_table.hpp MemberAccessTable 注释。
    MemberAccessTable memberAccessTable_;
    // 账 #278 §B110: 工程内**窗体模块名**（小写）的唯一建造点。VB6 里窗体名在裸名位就是它的
    // 默认实例（`Unload frmMain` / `Set f = frmMain`），发码侧那份名单（knownFormModuleNames_，
    // 经 setFormModuleNames 下发给每台 cgen）与语义层的"这名字工程里有"必须是同一个答案 ——
    // 两边各扫一遍 modules_ 就是两份权威，将来谁改判据谁漏改另一边。
    std::unordered_set<std::string> collectFormModuleNames() const;
    // 账 #b848: 已加载 typelib 的限定名集合 (小写), 经 setTypelibLibNames 下发每台 cgen。
    std::unordered_set<std::string> collectTypelibLibNames() const;
    // 账 §56.48: 工程内**用户控件 (.ctl) 模块名**（小写）的唯一建造点（同 collectFormModuleNames 的形）。
    // 消费方 = 发码侧「这个 WithEvents 的源类是不是 UC」那一问。
    std::unordered_set<std::string> collectControlModuleNames() const;
    // b820: 工程内所有**非-wide Declare 的 VB 名**（小写）的唯一建造点 —— 跨模块 ANSI 编组
    // (ByVal String→LPSTR) 判据的共享名单, 下发给每个 CCodeGen (补 knownDeclareAnsi_ 的跨模块缺口)。
    std::unordered_set<std::string> collectDeclareAnsiNames() const;
    void buildMemberAccessTable();
    // ai/084c: 类名(小写) → Class_Initialize 形参个数 (buildMemberAccessTable 顺带扫描,
    // 经 setCtorParamCounts 下发; 表内缺席 = 非本工程类, New 带实参在语义层报错)。
    std::map<std::string, int> ctorParamCounts_;
    // 已物化扁名 (fixpoint 去重; 值为 true 即"已注入为普通声明")
    std::unordered_map<std::string, bool> genericMaterialized_;
    // cap 护栏 (计划冻结版): 总量 ≤1024, 单名嵌套深度 ≤16
    static constexpr size_t kGenericMaxInstances = 1024;
    static constexpr size_t kGenericMaxDepth = 16;

    // P6.8: VBP指定的类CLSID映射 (模块名小写 -> CLSID字符串)
    std::unordered_map<std::string, std::string> classClsidMap_;

    // CoClass 身份 (tB 扩展, ai/022 D46, 批次 B11/C02): stage 2.7 Pass E 求解一次、之后只读。
    // key = CoClass 块名小写。消费者 = 将来的 C05（`New`/`CreateObject` 编译期改写）与
    // B13/B15/B16（对外那半）；C02 只发一条 note 让它可测。
    std::unordered_map<std::string, CoClassIdentity> coclassIds_;
    // 接口 IID 表 (tB, ai/022 B13c): 同一个 Pass E 里由 `buildIfaceIdMap` 建，key = 接口名小写。
    // 三处消费者（新式接口 vtable 的 QI、dll_entry 的 IID 表、类型库）从此只读这一张表 ——
    // "一个接口在一次编译里只许一枚 GUID" 的落地形式。
    std::unordered_map<std::string, std::string> ifaceIds_;
    // 账 #305 第50刀 (blade-450, typelib-sink 桥 B): typelib 纯 vtable 接口服务端只读表,
    //   从 typelibParser_->cachedResults() 建, 只注入发码层专用薄 vtable 发射器 (不进 ifaces_
    //   /语义校验)。key=接口名小写。见 interfaces_registry.hpp TypelibSinkMap 注释。
    TypelibSinkMap typelibSinks_;
    // 通用纯 vtable 客户端调用 ABI 表：IID(归一化) -> 真实 vtable/参数 ABI，
    // 以及 TKIND_RECORD 布局表。由 runTypeLibImport 从所有显式/ABI TypeLib 构建。
    RawVtableAbiMap rawVtableAbis_;
    RawRecordMap rawVtableRecords_;
    // 方案2 路1: 实现了≥1 typelib 纯 sink 接口的类名集合 (小写), 供 ByRef 转换那一闸。
    std::unordered_set<std::string> typelibSinkClasses_;
    // vbp 的 Name= 字段（ProgID 默认值与确定性 mint 的 <Proj>，与 projectBaseName_ 分叉，见 D46）
    std::string vbpProjectName_;

    // VBP工程基名 (用于多模块工程的输出文件命名)
    std::string projectBaseName_;
    std::string projectPath32_;    // P11.1: VBP Path32 field (output dir)

    // 静态库寻址 (ai/024, 批次 T01) —— 阶段0 收集搜索根, 阶段2.x 校验 Declare 引用。
    // 基准目录 = vbp 所在目录 (单文件模式 = 源文件所在目录); 绝不引入 cwd 基准。
    LibSearchPaths staticLibPaths_;
    // 链接期收口: Declare 链接库的导入库可寻址性 (driver_staticlib.cpp importLibFindable)。
    // 搜索目录首问时固化一次 (目标架构 LIB + 工程库根 + cwd), 结果按库名缓存。
    mutable bool importLibDirsInited_ = false;
    mutable std::vector<std::filesystem::path> importLibDirs_;
    mutable std::unordered_map<std::string, bool> importLibFindableCache_;
    // 已解析成功的静态库: 原始 Lib 串 → 绝对路径 (T02 发码时按此组装链接输入)
    std::map<std::string, std::string> staticLibResolved_;
    // 附加静态库的原始串 (vbp 的 ExtraLib= ++ CLI 的 --extra-lib), 按书写顺序。
    // 与 Declare 的 Lib 串同一条寻址路径, 因此也共用同一批诊断。
    std::vector<std::string> extraLibRaw_;
    // ai/024 T02: ExtraLib 的链接输入, 与 extraLibRaw_ **同序**。元素可能是
    //   绝对路径 (工程内找到) 或 裸名 (没找到但后缀是 .lib/.a → 放行给链接器,
    //   靠 LIB 环境变量 / /LIBPATH 找)。driver_link.cpp 原样追加到链接命令行。
    std::vector<std::string> extraLibResolved_;

    // ai/024 E4 (批次 T04b): `Alias "_foo@12"` 逃生舱的 /alternatename 指令表。
    // 发码侧对 '@' 只能清洗成 '_' (非合法 C 标识符), 修饰后的内部名与真实符号
    // 对不上 → 链接命令行追加 /alternatename:<修饰内部名>=<真实符号> 桥接。
    // 元素形如 "internal=real"; 由 driver_staticlib.cpp 的 alternatenameDirective()
    // 生成 (发码侧 sanitizer 的镜像, 见该函数注释), driver_link.cpp 去重后交给
    // MsvcDriverOptions::alternatenames。
    std::vector<std::string> staticLibAlternatenames_;

    // Fix 142: VBP 的 Startup= 启动对象 ("Sub Main" 或窗体模块名).
    // 决定多模块工程中哪个模块生成进程入口点 (WinMain/main).
    std::string startupObject_;

    // ai/vb-asm-extension-spec: Asm 块过程的降级元数据 (发码期收集, 链接近前消费)。
    //   moduleBase = 该过程所属模块的产物基名 (与 .c 同名, 用于命名 <base>_asm.asm);
    //   runCodeGeneration 逐模块从 CCodeGen::asmProcs() 回收, runLinker 生成 .asm
    //   并调 ml64 → .obj → MsvcDriverOptions::extraObjects。
    std::vector<EmittedAsmProc> asmProcs_;

    // 账 §56.53: 用**窗体档前奏**的模块产物基名 (由发码器报, 见
    // driver_codegen_module_loop.inc 里 cgen.usesFormPrelude()) —— PCH 分组的唯一判据。
    // driver 不自己重判「这个模块算不算窗体/设计期」: isDesignerModule_ (.ctl/.pag)
    // 是发码器内部状态, 重判就会出现两处权威。
    std::vector<std::string> pchFormModules_;

    // Fix 143: vbp Object= 的 OCX 文件表 (CLSID 小写去花括号 → ocx 绝对路径).
    // 第三方 OCX 控件免注册加载用.
    std::map<std::string, std::string> ocxFiles_;

    // Fix 143b: vbp Object= 原始引用列表 (CLSID 小写去花括号, ocx 绝对路径).
    // 控件实例化 CLSID 以此为准 (typelib coclass GUID ≠ 实例 CLSID).
    std::vector<std::pair<std::string, std::string>> ocxRefs_;

    // Fix <vbeclipse> 2026-10-06: vbp Object= 免注册 OCX 表 (canonical 小写绝对路径 → 相对 exe 路径).
    // driver_compile 填, runTypeLibImport 按 TypeLibResult 路径反查:
    // 命中者其全部 coclass 进免注册表, 未命中者 (普通 Reference= / auto-typelib) 不进,
    // 运行期对未声明 OCX 零变化. 路径语义与 ComLib= 一致.
    std::unordered_map<std::string, std::string> ocxCanonMap_;

    // Fix <vbeclipse> 2026-10-06: Object= OCX 组件表 {ProgID, CLSID, coclass名, 相对exe路径},
    // runTypeLibImport 收集, cgen 烘焙进产物入口点 (vb6_OcxRefRegister). 运行期
    // Me.Controls.Add 按 ProgID 命中后走 vb6_ocxCreateAny 免注册.
    std::vector<std::array<std::string, 4>> ocxLibRefs_;

    // Fix 160: vbp ComLib= 声明的组件 DLL (canonical 小写绝对路径 → 相对 exe 路径).
    // driver_compile 填, runTypeLibImport 按 TypeLibResult 路径反查:
    // 命中者其全部 coclass 进免注册表, 未命中者 (普通 Reference= / auto-typelib) 不进,
    // 运行期对未声明组件零变化.
    std::unordered_map<std::string, std::string> comLibCanonMap_;

    // Fix 160: ComLib= 组件表 {ProgID, CLSID, coclass名, 相对exe路径},
    // runTypeLibImport 收集, cgen 烘焙进产物入口点 (vb6_ComLibRegister).
    std::vector<std::array<std::string, 4>> comLibRefs_;

    // 账 #305 第448刀: 已加载 typelib 的接口名集合 (小写全名 + 末段)。runTypeLibImport 收集,
    // 语义层 Implements 命中则不再报 VB3044 (已知外部接口; 不改 codegen, legacy 路照旧)。
    std::set<std::string> typelibIfaceNames_;

    // === ai/023 S03: 包导出边界 ===
    // S02 加载时 (driver_compile) 填充, S03 跨模块注入处 (driver_crossmod) 消费。
    struct PackageExportInfo {
        bool friendVisible = false;                  // 清单 [Export] Friend=True
        std::map<std::string, bool> exportedModules; // 小写 Module/Class 名 (VB_Name)
    };
    std::map<std::string, PackageExportInfo> packageExportInfos_; // key: 小写包名
    // 源文件 → 所属包 (key: normSourceKey(绝对路径); value: 小写包名)。
    // frontend 建 Module 时回填 module->packageName。
    std::map<std::string, std::string> packageOfFile_;
    // ai/023 S03: 预计算的包内被屏蔽成员表 (小写包名 → 小写成员名 → 所在模块名)。
    // driver_compile 在 S02 读包源码时用 extractProcDecls 扫描得到:
    //   非导出模块的全部过程 / 导出模块的 Friend 过程 (清单 Friend=True 时豁免)。
    // Private 过程本就不导出 (getPublicSymbols 过滤), 一并列进只为诊断完整。
    // runSemanticAnalysis 按消费者的包归属下发给各分析器, visit 期查无此名时
    // 命中即报 VB7006 —— 无实参裸调用不走 deferred 通路, 必须在 visit 期拦。
    std::map<std::string, std::map<std::string, std::string>> packageBlockedNames_;

    // ai/023 S04: 预计算的包内被屏蔽**类名**表 (小写包名 → 小写类名 → 类名)。
    // 类不走 S03 的符号注入通路 —— 消费方 codegen 靠 lookupTypeSymbol 解析,
    // 解析不到就**静默退化成后期绑定 COM** (`vb6_NewObject(L"HiddenCls")`)，
    // 比 S03 的 LNK2019 更坏 (编译通过、运行期才炸)。故非导出类必须在语义层
    // 硬拦: visit(NewExpr) 与类型引用 (Dim ... As Cls) 两处报 VB7006。
    std::map<std::string, std::map<std::string, std::string>> packageBlockedClasses_;

    // 源文件路径归一键: 弱规范化 + 小写 (Windows 同款)。S02 登记与 frontend
    // 查询两侧共用, 保证同一文件必然命中同键。
    static std::string normSourceKey(const std::string& utf8Path) {
        std::error_code ec;
        std::filesystem::path p = std::filesystem::weakly_canonical(utf8ToPath(utf8Path), ec);
        if (ec || p.empty()) p = utf8ToPath(utf8Path).lexically_normal();
        std::string s = pathToUtf8(p);
        for (auto& c : s) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
        return s;
    }

    // P23-05: VBP version info (for VS_VERSION_INFO resource)
    int verMajor_ = 1;
    int verMinor_ = 0;
    int verRevision_ = 0;
    std::string verCompanyName_;
    std::string verFileDescription_;
    std::string verLegalCopyright_;
    std::string verProductName_;
    std::string verComments_;
    std::string verLegalTrademarks_;
    std::string verOriginalFileName_;
    std::string verTitle_;
    std::string verHelpFile_;          // .vbp HelpFile= (App.HelpFile 种子)
    std::string userResFile_;         // P23-03: VBP ResFile= .res path (absolute)
    // 账 #305 第328刀: 应用图标的来处。VB6 按 IconForm= 找那枚窗体、没写才看 Startup=，
    // 窗体 .frm 里的 `Icon = "<名>.frx":NNNN` 才是字节的家 (读法见 driver/project_form_icon.cpp)。
    // 这两位只在这里存原样 —— 链接期一次解析，别在第二处再问一次 .vbp。
    std::string iconFormName_;        // VBP IconForm="Form1"（窗体名；Startup 那一位 = startupObject_，Fix 142）

    // 账 #305 第330刀 (账 #605): 「App.Title 的种子 = 什么」这一问的唯一算法。
    // 第320刀把这句就地抄在 Exe 的逐模块 cgen 上；本刀 ActiveX DLL 的 dllCgen 也要同一个值 ——
    // 两处各抄一遍，「Title 与 Name 谁优先」就会在 Exe 与 DLL 之间分家 (VB6 实测答甲 = 本工程
    // 自己的 Title，见 ai/probes/app_title_dll/client_out.txt 的 P1)。单文件编译两位都空 ⇒
    // 种子为空，两个入口都不发播种行，读取侧仍退 App.EXEName (旧口径)。
    // 第三百五十九刀: 无 Title= 时用 **exe 名** (ExeName32 的 stem = projectBaseName_)。
    // 参考二进制 (Codejock GUISample.exe) 的 SaveSetting(App.Title, ...) 键就是 exe 名;
    // 工程 Name 是 Project1, 永远对不上。DLL 没有 exe 名时退回工程 Name (330 刀口径)。
    std::string appTitleSeed() const {
        return !verTitle_.empty() ? verTitle_
               : (!projectBaseName_.empty() ? projectBaseName_ : vbpProjectName_);
    }

    // TypeLib解析器 (P6.3, COM类型导入)
    std::unique_ptr<TypeLibParser> typelibParser_;

    // 编译流水线各阶段
    bool runLexer(const CompileOptions& options);
    bool runPreprocess(const CompileOptions& options);
    bool runParser(const CompileOptions& options);
    bool runTypeLibImport(const CompileOptions& options);  // P6.3: 加载TypeLib+注册COM类型
    void buildRawVtableAbiMaps();  // 从已加载 TypeLib 建通用纯 vtable ABI 表

    // C30-11 第十一刀: --dump-com-sigs 的唯一实现 —— 把已加载类型库的 coclass/默认接口/
    // 成员逐条打到 os（tab 分隔，生成内建签名表用）。filter 非空时只打名字含它的类型库/coclass。
    void dumpComSigs(std::ostream& os, const std::string& filter);
    // P6.3 共享化: 把类型库符号 (coclass/接口/枚举/模块函数/GlobalNs) 只造一份进
    // typelibTable_, 各模块 SymbolTable 以非拥有回退方式共享 (见 SymbolTable::setSharedScope)。
    void buildSharedTypelibSymbols();
    bool runSemanticAnalysis(const CompileOptions& options);
    // 收集模块源码中出现的所有标识符 (小写; 含方括号名内文)。跨模块预注册/注入按此
    // 过滤未引用符号, 避免 N 个模块 × 全工程 Public 符号的 O(N²) 拷贝。读不到源文件
    // 返回 false (调用方按"全部可见"保守处理)。
    bool collectModuleReferenceNames(const Module& module,
                                     std::unordered_set<std::string>& out) const;
    bool runGenericsPrepass();  // 泛型 (tB): 模板登记 + 使用点物化 (G2)
    // Interface (tB, B02): stage 2.7 建接口契约登记表 (名字/Extends 链/展平槽表)
    // options 只被 Pass F 用一项: EXE 工程不能注册为 COM 服务器 (ai/022 D48, B11/C03a).
    bool runInterfacePrepass(const CompileOptions& options);
    // 类继承 (tB, B07a): stage 2.8 建类继承链登记表 (基名解析/环/深度/v1 边界)
    bool runClassChainPrepass();
    // 虚方法 (tB, B08b): 2.8 内两步 —— 位置合法性 (只读 modules_) / 覆盖契约与 dynamicKeys (要链)
    void checkVirtualPlacement();
    void runVirtualContractChecks();
    // 类继承 (tB, B07b): stage 3.4 把祖先自有成员并进派生类 Class 符号 (必须早于 3.5 的逐字段跨模块拷贝)
    bool mergeInheritedMembers();
    // 类虚表 (tB, B08d): stage 3.4b 排每类的有序槽表 (要读 3.4 的 inhProcs 判"本类有无入口")
    bool buildVirtualSlotTables();
    // CoClass 契约聚合 (tB, ai/022 D50, 批次 B11/C03b): stage 3.4c 判"块里列出的每个接口,
    // [Implementation] 那个类**含祖先**是否满足". 必须在 3.4 之后: 祖先自有的成员只有链表
    // (stage 2.8) 能给全, 而链表的消费序与成员合并同源. 工程无 CoClass 块时立即返回 true.
    bool runCoClassContractCheck();
    // fixpoint 单轮物化: 消费 genericUses_ 中未物化项; freshOut 收特化副本
    bool materializeGenerics(std::vector<std::pair<Module*, Decl*>>* freshOut);
    // 泛型推断 fixpoint (G3): 收请求→物化→增量分析→再跨模块, 至收敛
    bool runGenericsFixpoint();
    bool runCrossModuleResolution();  // 跨模块符号链接
    // AddressOf 取址的过程标成回调 (账 #184): stage 3.5a, 必须在跨模块链接之后
    // (要读 3.5 灌好的 isExternal/sourceModule 才认得归属模块)。
    void markAddressOfCallbacks();
    // 静态库引用校验 (ai/024 批次 T01): 遍历全部 Declare, 对静态形态的 Lib 串做
    // 寻址 + 后端格式匹配, 失败即报错。**本批次不发码** (T02 才接 codegen)。
    bool validateStaticLibRefs(const CompileOptions& options);
    // 链接期收口: `<lib>.lib` 在链接搜索路径上找得到吗 (发码侧 Declare pragma 的探针)。
    bool importLibFindable(const std::string& lib) const;
    bool runCodeGeneration(const CompileOptions& options, const std::string& outputDir);
    void writeErrorLog(const std::string& logPath, const std::string& stage);
    bool runLinker(const CompileOptions& options, const std::string& outputDir, const std::string& intermediatesDir, SessionManager& session);
    // 账 §56.55: 发码之后放掉 AST 与语义产物, **让 cl 拿到内存**。
    // 实现在 driver_compile.cpp (与它的调用点同文件)。只放 AST 与 analyzers_,
    // **模块元数据保留** —— driver_link.cpp 的收集段还要读 modules_[i] 的
    // moduleName / filename / isFormModule / classTypeParams。
    void releaseAstAfterCodegen();
};

} // namespace vb6c3
