// driver_frontend.cpp - C3 编译器驱动: 前端流水线（词法/预处理/解析/TypeLib 导入）
// 2026-09-17 从 src/driver/driver.cpp 纯搬移（逐行未改）：
//   原第 547~865 行

#include "driver/driver.hpp"
#include "common/diagnostics.hpp"
#include "common/encoding.hpp"
#include "common/source_manager.hpp"
#include "lexer/lexer.hpp"
#include "lexer/token.hpp"
#include "parser/parser.hpp"
#include "ast/ast_printer.hpp"
#include <iostream>
#include <filesystem>
#include <algorithm>
#include <cctype>
#include <cstdlib>
#include <unordered_set>

namespace vb6c3 {

// === 词法分析阶段 ===

bool Driver::runLexer(const CompileOptions& options) {
    if (options.dumpTokens) {
        for (const auto& filePath : options.sourceFiles) {
            auto buffer = SourceBuffer::fromFile(filePath);
            if (!buffer) {
                SourceLocation loc{filePath, 0, 0};
                diag_->error(DiagnosticID::LexFileEncodingError, loc,
                    "无法打开文件: " + filePath);
                return false;
            }

            Lexer lexer(std::move(buffer), *diag_);
            Token tok;
            do {
                tok = lexer.nextToken();
                std::cout << tok.toString() << std::endl;
            } while (tok.kind != TokenKind::EndOfFile);
        }

        // dump-tokens模式下, 输出完token就结束
        return true;
    }

    // 正常模式: 词法分析结果传给语法分析
    // TODO: 将token流缓存供后续阶段使用
    return true;
}

// === 预处理阶段 (条件编译) ===

bool Driver::runPreprocess(const CompileOptions& options) {
    if (!options.dumpPreprocess && options.defines.empty()) {
        // 无需单独预处理, 由Parser内部的Preprocessor处理
        return true;
    }

    if (options.dumpPreprocess) {
        // 解析命令行定义
        PreprocessOptions ppOpts;
        ppOpts.is64Bit = (options.arch == "x64");  // Fix 081h
        for (const auto& def : options.defines) {
            // NAME=VALUE 格式
            auto eq = def.find('=');
            if (eq != std::string::npos) {
                std::string name = def.substr(0, eq);
                std::string valStr = def.substr(eq + 1);
                std::string nameLower = name;
                std::transform(nameLower.begin(), nameLower.end(), nameLower.begin(), ::tolower);
                // 尝试解析为布尔或整数
                if (valStr == "True" || valStr == "true" || valStr == "-1") {
                    ppOpts.defines[nameLower] = CondCompileValue::fromBool(true);
                } else if (valStr == "False" || valStr == "false" || valStr == "0") {
                    ppOpts.defines[nameLower] = CondCompileValue::fromBool(false);
                } else {
                    try {
                        ppOpts.defines[nameLower] = CondCompileValue::fromLong(std::stoll(valStr));
                    } catch (...) {
                        ppOpts.defines[nameLower] = CondCompileValue::fromBool(false);
                    }
                }
            }
        }

        for (const auto& filePath : options.sourceFiles) {
            auto buffer = SourceBuffer::fromFile(filePath);
            if (!buffer) {
                SourceLocation loc{filePath, 0, 0};
                diag_->error(DiagnosticID::LexFileEncodingError, loc,
                    "无法打开文件: " + filePath);
                return false;
            }

            Preprocessor preproc(std::move(buffer), *diag_, ppOpts);
            Token tok;
            do {
                tok = preproc.nextToken();
                std::cout << tok.toString() << std::endl;
            } while (tok.kind != TokenKind::EndOfFile);

            // 输出条件编译常量表
            if (options.verbose) {
                std::cout << "\n--- 条件编译常量 ---" << std::endl;
                for (const auto& [name, val] : preproc.constants()) {
                    std::cout << "  " << name << " = ";
                    if (val.kind == CondCompileValue::Boolean) {
                        std::cout << (val.boolValue ? "True" : "False");
                    } else if (val.kind == CondCompileValue::Long) {
                        std::cout << val.longValue;
                    } else {
                        std::cout << "<undefined>";
                    }
                    std::cout << std::endl;
                }
            }
        }
    }

    return true;
}

// === 解析阶段 ===

bool Driver::runParser(const CompileOptions& options) {
    // 解析命令行定义
    PreprocessOptions ppOpts;
    ppOpts.is64Bit = (options.arch == "x64");  // Fix 081h
    for (const auto& def : options.defines) {
        auto eq = def.find('=');
        if (eq != std::string::npos) {
            std::string name = def.substr(0, eq);
            std::string valStr = def.substr(eq + 1);
            std::string nameLower = name;
            std::transform(nameLower.begin(), nameLower.end(), nameLower.begin(), ::tolower);
            if (valStr == "True" || valStr == "true" || valStr == "-1") {
                ppOpts.defines[nameLower] = CondCompileValue::fromBool(true);
            } else if (valStr == "False" || valStr == "false" || valStr == "0") {
                ppOpts.defines[nameLower] = CondCompileValue::fromBool(false);
            } else {
                try {
                    ppOpts.defines[nameLower] = CondCompileValue::fromLong(std::stoll(valStr));
                } catch (...) {
                    ppOpts.defines[nameLower] = CondCompileValue::fromBool(false);
                }
            }
        }
    }

    for (const auto& filePath : options.sourceFiles) {
        // 根据文件扩展名判断模块类型
        bool isClassModule = false;
        bool isFormModule = false;
        bool isControlModule = false;
        bool isPropertyPageModule = false;
        FrmFile frmDesc;  // Designer metadata for .frm/.ctl/.pag
        if (filePath.size() >= 4) {
            std::string ext = filePath.substr(filePath.size() - 4);
            for (auto& c : ext) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
            isControlModule = (ext == ".ctl");
            isPropertyPageModule = (ext == ".pag");
            isClassModule = (ext == ".cls" || isControlModule || isPropertyPageModule);
            isFormModule = (ext == ".frm");  // P7: 窗体模块
        }

        // M22: 统一编码处理 — .frm经由FrmParser读取(已含编码转换+代码段提取),
        // .bas/.cls经由SourceBuffer::fromFile读取(含编码转换)
        std::unique_ptr<SourceBuffer> buffer;
        if (isFormModule || isControlModule || isPropertyPageModule) {
            // Designer headers are not VB statements; extract the code section.
            // M22: FrmParser.parse已使用readAndConvertToUtf8, 返回的codeSection是UTF-8
            frmDesc = FrmParser::parse(filePath);
            // Fix 196: 读不进来必须报错。原先静默返回空 FrmFile, 于是整张窗体
            // (设计器 + 代码段) 变成空模块, 编出的 exe 什么都不做却报"编译成功" ——
            // 非 ASCII 路径 + 由 .vbp 解析出的路径曾经就是这条静默通路。
            if (frmDesc.readFailed) {
                diag_->error(DiagnosticID::LexFileEncodingError,
                    SourceLocation{filePath, 0, 0},
                    "无法打开文件: " + filePath);
                return false;
            }
            // P24: 设置 .frx 文件路径 (与 .frm 同目录同名)
            // Fix 195: 定位规则收进 resolveFrmResourceFile; 找不到时告警而非静默 ——
            //          原先静默丢弃会让编出的 exe 与 VB6 不一致却毫无提示。
            {
                std::vector<FrmResourceRef> frxRefs;
                collectFrmResourceRefs(frmDesc.form.formControl, frxRefs);

                std::string fallbackExt = isControlModule ? ".ctx" : (isPropertyPageModule ? ".pgx" : ".frx");
                auto frxPath = resolveFrmResourceFile(frmDesc, fallbackExt);

                if (!frxPath.empty()) {
                    frmDesc.form.frxFilePath = frxPath;
                } else if (!frxRefs.empty()) {
                    // 只列前 6 个属性, 多则省略 (诊断行不该被刷屏)
                    std::string props;
                    size_t shown = 0;
                    for (const auto& ref : frxRefs) {
                        if (shown == 6) { props += ", ..."; break; }
                        if (shown) props += ", ";
                        props += ref.where;
                        shown++;
                    }
                    // Fix 196: 两处取文件名都必须走 utf8ToPath/pathToUtf8。
                    //   `std::filesystem::path(std::string)` 的窄串重载按**系统 ACP(936)** 解释
                    //   char*, 而 filePath 是 UTF-8 —— 字节序列一旦不是合法 GBK (路径含奇数个
                    //   非 ASCII 字符时极常见, 如 "中文叉"), MultiByteToWideChar 失败 ->
                    //   _Convert_narrow_to_wide 抛 filesystem_error -> 无人接 -> terminate -> abort()。
                    //   实测: 中文目录 + 缺 .frx 必崩 (退出码 3 + 模态对话框)。
                    std::string refFileName = frxRefs.front().fileName;
                    if (refFileName.empty()) {
                        std::filesystem::path p = std::filesystem::path(frmDesc.frmFilePath);
                        p.replace_extension(fallbackExt);
                        refFileName = pathToUtf8(p.filename());
                    }
                    diag_->warn(DiagnosticID::CodeGenFormResourceMissing,
                        SourceLocation{filePath, 1, 0},
                        "找不到二进制资源文件 " + refFileName + " (被引用的属性: " + props + ")。"
                        "这些属性的设计期取值将被忽略, 编出的程序会与 VB6 不一致。"
                        "该文件由 VB6 保存窗体时自动生成, 请把它与 "
                        + pathToUtf8(utf8ToPath(filePath).filename()) + " 放在同一目录;"
                        "或用 C3 --extract-frx 把它的取值导出成 VB 代码, 从此不再需要它。");
                }
            }
            // Empty designer code is valid; do not feed the header to the VB parser.
            buffer = SourceBuffer::fromString(filePath, frmDesc.codeSection);
        } else {
            buffer = SourceBuffer::fromFile(filePath);
        }

        if (!buffer) {
            SourceLocation loc{filePath, 0, 0};
            diag_->error(DiagnosticID::LexFileEncodingError, loc,
                "无法打开文件: " + filePath);
            return false;
        }

        Parser parser(std::move(buffer), *diag_, ppOpts);
        auto module = parser.parseModule(isClassModule);

        // 泛型 (tB, G2): 合并本模块 parse 期收集的使用点扁名表
        for (const auto& [fk, fv] : parser.flatGenerics()) {
            GenericUseRec rec;
            rec.base = fv.base;
            rec.args = fv.args;
            genericUses_[fk] = std::move(rec);  // 同源内容一致, 覆盖幂等
        }

        // P7: 设置窗体模块标志。文档类别 (.frm/.ctl/.pag) 的唯一写入点就在这里 ——
        // 语义层要按它放行文档隐式对象 (账 #217 第二刀)，发码层也改读它，
        // 所以别再往下的任何地方补第二处判定。
        if (module) {
            if (isFormModule) module->isFormModule = true;
            module->docKind = isControlModule ? DocumentKind::UserControl
                          : isPropertyPageModule ? DocumentKind::PropertyPage
                          : isFormModule ? DocumentKind::Form
                                         : DocumentKind::Standard;
        }

        if (options.dumpAST && module) {
            ASTPrinter printer(std::cout);
            printer.print(*module);
        }

        if (module) {
            // 泛型类 (G4): parse 期头行已写 moduleName; VB_Name 若存在须同名
            const std::string headerName = module->moduleName;
            // 从 Attribute VB_Name 提取模块名
            // VB6 模块名来自 Attribute VB_Name = "ModuleName"
            for (const auto& attr : module->attributes) {
                if (attr->attrName == "VB_Name" && attr->value) {
                    // 值应为字符串字面量
                    if (attr->value->kind == ASTNodeKind::LiteralExpr) {
                        auto& lit = static_cast<LiteralExpr&>(*attr->value);
                        if (lit.literalKind == LiteralKind::String && !lit.rawText.empty()) {
                            // rawText包含引号, 去掉首尾引号
                            std::string name = lit.rawText;
                            if (name.size() >= 2 && name.front() == '"' && name.back() == '"') {
                                name = name.substr(1, name.size() - 2);
                            }
                            module->moduleName = name;
                        }
                    }
                }
            }
            // 泛型类 (G4): 头行名与 VB_Name 属性不一致 → 模板登记名/成员引用
            // 会分裂, 直接拒绝 (特化名以最终 moduleName 为准).
            if (!module->classTypeParams.empty() && !headerName.empty() &&
                !module->moduleName.empty() &&
                Symbol::toLower(headerName) != Symbol::toLower(module->moduleName)) {
                diag_->error(DiagnosticID::ParseExpectedToken, module->loc,
                    "泛型类 Class 头行名 '" + headerName + "' 与 Attribute VB_Name '" +
                    module->moduleName + "' 不一致");
                return false;
            }
            // 如果没有 VB_Name 属性，使用文件名（去掉扩展名）作为模块名
            if (module->moduleName.empty()) {
                std::filesystem::path p(utf8ToPath(filePath));
                module->moduleName = pathToUtf8(p.stem());
            }
            // ai/023 S03: 包归属回填 (S02 在 driver_compile 登记的 文件→包 映射;
            // 查不到 = 宿主源, packageName 留空)
            {
                auto pit = packageOfFile_.find(normSourceKey(filePath));
                if (pit != packageOfFile_.end()) module->packageName = pit->second;
            }
            // P7: 保存窗体描述 (此时moduleName已从Attribute VB_Name或文件名确定)
            // Fix 110: .ctl/.pag 与 .frm 同样需要设计期子控件元数据.
            // 背景: VB6 的 UserControl/PropertyPage 可放置设计期子控件
            // (Begin VB.Timer Timer1 / Begin VB.PictureBox Picture1 ...), 代码里
            // `Timer1.Interval = 100` 必须走"控件属性"路径
            // (vb6_SetTimerInterval(vb6_hwnd_Timer1, 100)). 若缺元数据,
            // knownFormControls_ 为空 → 落入 cgen_assign/cgen_expr_member 的
            // "Module.member" 回退 → vb6_Timer1_Interval 未声明标识符 (C2065).
            if (isFormModule || isControlModule || isPropertyPageModule) {
                frmFiles_[module->moduleName] = std::move(frmDesc);
            }

            modules_.push_back(std::move(module));
        }

        if (diag_->hasErrors()) {
            return false;
        }
    }

    // 类模块必须先于标准模块做语义分析。
    // 原因: 标准模块中引用项目类 (如 Dim WithEvents btn As Button) 时, 需要 Button
    // 的类符号已经在符号表中; 若类模块尚未分析, 类型解析会把 btn 退化为 void*,
    // 方法调用随之退化为 COM 后期绑定 (vb6_ComCall(btn, L"DoClick", ...)),
    // 而项目类实例实际是纯 C 结构体 (vb6_cls_Button*) → 运行期解引用 vtable 崩溃
    // (0xC0000005)。vbp 中 Module 完全可能排在 Class 之前 (如 test_events.vbp),
    // 故在此把类模块稳定前移 (同类之间、Form 与标准模块之间的相对顺序保持不变)。
    std::stable_sort(modules_.begin(), modules_.end(),
                     [](const auto& a, const auto& b) {
                         int rankA = a->isClassModule ? 0 : 1;
                         int rankB = b->isClassModule ? 0 : 1;
                         return rankA < rankB;
                     });

    return !diag_->hasErrors();
}

bool Driver::runTypeLibImport(const CompileOptions& options) {
    // P6.3: 编译期TypeLib导入, 提取COM类型信息用于前期绑定
    // 此阶段在语义分析之前运行, 将TypeLib中的coclass/接口注册为全局符号

    typelibParser_ = std::make_unique<TypeLibParser>(*diag_);

    // 1. 加载显式引用的TypeLib
    //    两趟加载: 先按【文件路径 / ProgID】载入(把各自 LIBID 填进缓存), 再按【GUID】。
    //    这样当 vbp 的 Reference=*\G{guid}#..#path# 携带有效路径, 或用户命令行给了
    //    --typelib <file> 时, 后续那条 {guid} 会在 loadByClsid 里命中缓存 → 免注册加载,
    //    不再因 HKCR 无此键而报 VB4001。
    auto refKind = [](const std::string& ref) -> int {
        if (ref.find('{') != std::string::npos) return 2;   // GUID / CLSID
        if (ref.find('.') != std::string::npos &&
            ref.find('\\') == std::string::npos &&
            ref.find('/') == std::string::npos) return 1;   // ProgID
        return 0;                                            // 文件路径
    };
    // 账 #305 第50刀 (重设计点1): 先单独装载命令行 `--typelib` 显式源并给新缓存项打
    //   fromExplicitTypelib=true。typelibSinks_ 只吃这些 —— 注册 typelib / vbp Reference 里
    //   的纯接口 (如 OLE IObjectSafety) 不进表, 避免给本就靠 legacy 跑通的存量工程误发薄 vtable。
    {
        size_t _expBefore = typelibParser_->cachedResults().size();
        for (int pass = 0; pass < 3; ++pass) {
            for (const auto& ref : options.explicitTypelibRefs) {
                if (refKind(ref) != pass) continue;
                if (options.verbose) std::cerr << "C3: Loading explicit --typelib ref: " << ref << std::endl;
                if (pass == 1)      typelibParser_->loadByProgId(ref);
                else if (pass == 2) typelibParser_->loadByClsid(ref);
                else                typelibParser_->loadByPath(ref);
            }
        }
        auto& _cache = typelibParser_->cachedResults();
        for (size_t i = _expBefore; i < _cache.size(); ++i)
            if (_cache[i]) _cache[i]->fromExplicitTypelib = true;
    }
    // 通用纯 vtable ABI 类型库: 只供客户端原生 vtable 调用取真实签名，不参与
    // typelibSinks_（服务端薄 vtable）与 VB 声明投影判定。
    {
        size_t _abiBefore = typelibParser_->cachedResults().size();
        for (int pass = 0; pass < 3; ++pass) {
            for (const auto& ref : options.abiTypelibRefs) {
                if (refKind(ref) != pass) continue;
                if (options.verbose) std::cerr << "C3: Loading --abi-typelib ref: " << ref << std::endl;
                if (pass == 1)      typelibParser_->loadByProgId(ref);
                else if (pass == 2) typelibParser_->loadByClsid(ref);
                else                typelibParser_->loadByPath(ref);
            }
        }
        auto& _cache = typelibParser_->cachedResults();
        for (size_t i = _abiBefore; i < _cache.size(); ++i)
            if (_cache[i]) _cache[i]->fromAbiTypelib = true;
    }
    {
        size_t _refBefore = typelibParser_->cachedResults().size();
        for (int pass = 0; pass < 3; ++pass) {
            for (const auto& ref : options.typelibRefs) {
                if (refKind(ref) != pass) continue;
                if (options.verbose) std::cerr << "C3: Loading TypeLib ref: " << ref << std::endl;
                if (pass == 1)      typelibParser_->loadByProgId(ref);
                else if (pass == 2) typelibParser_->loadByClsid(ref);
                else                typelibParser_->loadByPath(ref);
            }
        }
        auto& _cache = typelibParser_->cachedResults();
        // stdole2.tlb (OLE Automation) 的 IFont/IPicture/IPictureDisp 等在 C3 里是 VB
        // 宿主/晚绑定投影：StdFont 是普通结构体，由 vb6_ComGetProp/ComCall 的字体分支
        // 处理。把它们塞进 raw vtable 客户端映射会绕过宿主模型（K271 编译形态与运行时
        // 都被打穿）。只对 VBP Reference 中的非 stdole2 原生接口开放 raw ABI。
        auto isOleAutomationLib = [](const TypeLibResult* tl) {
            if (!tl) return false;
            std::string libid = tl->libidStr;
            std::transform(libid.begin(), libid.end(), libid.begin(),
                           [](unsigned char ch) { return (char)std::tolower(ch); });
            return libid == "{00020430-0000-0000-c000-000000000046}" ||
                   tl->name == "OLE Automation";
        };
        for (size_t i = _refBefore; i < _cache.size(); ++i) {
            if (!_cache[i] || _cache[i]->fromExplicitTypelib || _cache[i]->fromAbiTypelib) continue;
            if (isOleAutomationLib(_cache[i].get())) continue;
            // VBP Reference/Object/ComLib 载入的类型库：客户端纯 vtable 调用可取 ABI 签名。
            _cache[i]->fromVbpReference = true;
        }
    }

    // 2. 自动加载常用TypeLib (可被--no-auto-typelib关闭)
    if (options.autoTypelib) {
        // 常用COM组件ProgID列表
        static const std::vector<std::string> commonProgIds = {
            "Scripting.FileSystemObject",   // Scripting Runtime
            "Scripting.Dictionary",         // Scripting Runtime (同一TypeLib)
            "ADODB.Connection",             // ADO
            "Excel.Application",            // Excel
            "Word.Application",             // Word
            "Shell.Application",            // Shell
            "WScript.Shell",                // WScript
            "MSXML2.DOMDocument",           // MSXML
        };

        // C3_TEST_NO_SCRRUN_TLB=1: 自测开关 —— 假装这台机器上没有 scrrun 类型库,
        // 用来验证下面的「内建类名兜底」真的兜得住。正常构建/回归不设它, 一字不变。
        static const bool skipScrrunTlb = (std::getenv("C3_TEST_NO_SCRRUN_TLB") != nullptr);
        for (const auto& progId : commonProgIds) {
            if (skipScrrunTlb && progId.compare(0, 10, "Scripting.") == 0) continue;
            // 仅在缓存中不存在时加载; silent=true: 缺失是预期(用户未显式引用),
            // 不报VB4001避免污染c3-error.log
            if (!typelibParser_->findCachedCoClass(progId)) {
                typelibParser_->loadByProgId(progId, true);
            }
        }
        // 开关打开时还得把“绕路进来”的那份扣掉: wshom.ocx 的类型库 import 了 scrrun，
        // 只拦 ProgID 预取的话 FileSystemObject 依旧带着真 CLSID 在表里，内建兜底永不触发。
        if (skipScrrunTlb) typelibParser_->dropCachedClassesByProgId("scripting.");
        // C30-11 第七刀: 真类型库不在时用内建类名表兜底 —— `Dim x As FileSystemObject`
        // 与 `New FileSystemObject` 从此不依赖 scrrun 类型库 (成员走运行期 by-name)。
        // 真类型库在 (含工程里 Reference= 显式引了 scrrun) 就不会走到这里。
        if (!typelibParser_->findCachedCoClass("Scripting.FileSystemObject")) {
            typelibParser_->registerBuiltinScriptingTypelib();
        }
    }

    // 2.4 P242: MSCOMCTL.OCX (MSComctlLib 2.2) 内建兜底。
    // 很多构建机/CI runner 上没有 regsvr32 注册 MSCOMCTL.OCX (甚至没有该文件);
    // 工程 VBP 里的 Object={831FDD16-...}#2.x; Mscomctl.ocx 会走 loadByClsid 失败,
    // 随后所有 MSComctlLib.* 类型/成员/枚举全部缺失 (b985 的 lvwReport 即此因)。
    // 这里在真库没有载入时, 只在工程确实声明了 MSCOMCTL 引用的情况下注入本机生成的
    // 合成类型库; 无该引用的工程零影响。C3_TEST_NO_MSCOMCTL_TLB=1 为自测开关:
    // 强制剔掉真库并走内建表, 用来验证有库/无库发码一致。
    {
        static const bool skipMscomctlTlb = (std::getenv("C3_TEST_NO_MSCOMCTL_TLB") != nullptr);
        if (skipMscomctlTlb) typelibParser_->dropCachedMscomctlTypelib();
        auto mentionsMscomctl = [](const std::string& s) {
            std::string lo = s;
            for (char& c : lo) {
                if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
            }
            return lo.find("mscomctl.ocx") != std::string::npos ||
                   lo.find("mscomctllib") != std::string::npos ||
                   lo.find("831fdd16-0c5c-11d2-a9fc-0000f8754da1") != std::string::npos;
        };
        bool wantMscomctl = skipMscomctlTlb;
        if (!wantMscomctl) {
            for (const auto& ref : options.explicitTypelibRefs)
                if (mentionsMscomctl(ref)) { wantMscomctl = true; break; }
        }
        if (!wantMscomctl) {
            for (const auto& ref : options.typelibRefs)
                if (mentionsMscomctl(ref)) { wantMscomctl = true; break; }
        }
        if (!wantMscomctl) {
            for (const auto& kv : ocxCanonMap_)
                if (mentionsMscomctl(kv.first)) { wantMscomctl = true; break; }
        }
        if (wantMscomctl && !typelibParser_->findCachedCoClass("ListView")) {
            typelibParser_->registerBuiltinMscomctlTypelib();
        }
    }

    // 2.4b b1001: COMDLG32.OCX (MSComDlg 1.2) 内建兜底。
    // 控件本体 (CommonDialog) 已走 RTL 原生实现, 不依赖 OCX 窗口; 但 VBP 的
    // Object={F9043C85-...}#1.2#0; COMDLG32.OCX 引用的类型库若未注册/缺失,
    // MSComDlg.CommonDialog / ICommonDialog 与 7 个 cdl* 枚举仍会缺符号。
    // 与 MSCOMCTL 同口径: 真库载入时不注入, 只在工程有声明且缓存无 CommonDialog 时
    // 合成内建表; C3_TEST_NO_COMDLG_TLB=1 强制剔除真库用于有库/无库发码一致性对比。
    {
        static const bool skipMsdglTlb = (std::getenv("C3_TEST_NO_COMDLG_TLB") != nullptr);
        if (skipMsdglTlb) typelibParser_->dropCachedMsdglTypelib();
        auto mentionsMsdgl = [](const std::string& s) {
            std::string lo = s;
            for (char& c : lo) {
                if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
            }
            return lo.find("comdlg32.ocx") != std::string::npos ||
                   lo.find("mscomdlg") != std::string::npos ||
                   lo.find("f9043c85-f6f2-101a-a3c9-08002b2f49fb") != std::string::npos;
        };
        bool wantMsdgl = skipMsdglTlb;
        if (!wantMsdgl) {
            for (const auto& ref : options.explicitTypelibRefs)
                if (mentionsMsdgl(ref)) { wantMsdgl = true; break; }
        }
        if (!wantMsdgl) {
            for (const auto& ref : options.typelibRefs)
                if (mentionsMsdgl(ref)) { wantMsdgl = true; break; }
        }
        if (!wantMsdgl) {
            for (const auto& kv : ocxCanonMap_)
                if (mentionsMsdgl(kv.first)) { wantMsdgl = true; break; }
        }
        if (wantMsdgl && !typelibParser_->findCachedCoClass("CommonDialog")) {
            typelibParser_->registerBuiltinMsdglTypelib();
        }
    }

    // 2.4c b1002: TABCTL32.OCX (TabDlg 1.1) 内建兜底。
    // SSTab 控件本体已由 RTL 原生实现 (vb6forms_sstab.c); 但 VBP 的
    // Object={BDC217C8-...}#1.1#0; TABCTL32.OCX 引用的类型库缺失/未注册时,
    // TabDlg.SSTab / ISSTabCtl (含 OLE_HANDLE hWnd -> LongPtr) / DSSTabCtlEvents
    // 与 8 个枚举仍会缺符号。有真库载入时不注入; 自测开关强制剔除真库做两腿对比。
    {
        static const bool skipTabdlgTlb = (std::getenv("C3_TEST_NO_TABCTL_TLB") != nullptr);
        if (skipTabdlgTlb) typelibParser_->dropCachedTabdlgTypelib();
        auto mentionsTabdlg = [](const std::string& s) {
            std::string lo = s;
            for (char& c : lo) {
                if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
            }
            return lo.find("tabctl32.ocx") != std::string::npos ||
                   lo.find("tabdlg") != std::string::npos ||
                   lo.find("bdc217c8-ed16-11cd-956c-0000c04e4c0a") != std::string::npos;
        };
        bool wantTabdlg = skipTabdlgTlb;
        if (!wantTabdlg) {
            for (const auto& ref : options.explicitTypelibRefs)
                if (mentionsTabdlg(ref)) { wantTabdlg = true; break; }
        }
        if (!wantTabdlg) {
            for (const auto& ref : options.typelibRefs)
                if (mentionsTabdlg(ref)) { wantTabdlg = true; break; }
        }
        if (!wantTabdlg) {
            for (const auto& kv : ocxCanonMap_)
                if (mentionsTabdlg(kv.first)) { wantTabdlg = true; break; }
        }
        if (wantTabdlg && !typelibParser_->findCachedCoClass("SSTab")) {
            typelibParser_->registerBuiltinTabdlgTypelib();
        }
    }

    // 2.4d b1003: MSCOMCT2.OCX (MSComCtl2 2.0) 内建兜底。
    // 对应 Animation / UpDown / MonthView / DTPicker / FlatScrollBar 五个控件;
    // VBP 的 Object={86CF1D34-...}#2.0#0; MSCOMCT2.OCX 引用的类型库缺失时,
    // 各控件的类型/接口 hWnd(OLE_HANDLE->LongPtr)/事件源与 17 个枚举仍会缺符号。
    {
        static const bool skipMscomct2Tlb = (std::getenv("C3_TEST_NO_MSCOMCT2_TLB") != nullptr);
        if (skipMscomct2Tlb) typelibParser_->dropCachedMscomct2Typelib();
        auto mentionsMscomct2 = [](const std::string& s) {
            std::string lo = s;
            for (char& c : lo) {
                if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
            }
            return lo.find("mscomct2.ocx") != std::string::npos ||
                   lo.find("mscomctl2") != std::string::npos ||
                   lo.find("86cf1d34-0c5f-11d2-a9fc-0000f8754da1") != std::string::npos;
        };
        bool wantMscomct2 = skipMscomct2Tlb;
        if (!wantMscomct2) {
            for (const auto& ref : options.explicitTypelibRefs)
                if (mentionsMscomct2(ref)) { wantMscomct2 = true; break; }
        }
        if (!wantMscomct2) {
            for (const auto& ref : options.typelibRefs)
                if (mentionsMscomct2(ref)) { wantMscomct2 = true; break; }
        }
        if (!wantMscomct2) {
            for (const auto& kv : ocxCanonMap_)
                if (mentionsMscomct2(kv.first)) { wantMscomct2 = true; break; }
        }
        if (wantMscomct2 && !typelibParser_->findCachedCoClass("DTPicker")) {
            typelibParser_->registerBuiltinMscomct2Typelib();
        }
    }

    // 2.5 Fix 160: ComLib= 免注册表收集
    // 只有 vbp 里 ComLib= 显式声明过的 DLL 进表 — 普通 Reference= / auto-typelib 加载的
    // typelib 一律不进。这是「未声明 ProgID 运行期零变化」的编译期半边: 表为空时
    // 产物不调 vb6_ComLibRegister, vb6_CreateObject 走原注册表路径, 一字不改。
    if (!comLibCanonMap_.empty()) {
        // canonical 键归一, 与 driver_compile 的 comLibCanonMap_ 键一致
        auto canonKey = [](const std::string& p) {
            std::string c = p;
            for (char& x : c) {
                if (x >= 'A' && x <= 'Z') x = (char)(x - 'A' + 'a');
                else if (x == '\\') x = '/';
            }
            return c;
        };

        // 跨 DLL 重复 ProgID 检测 (小写 ProgID → 首个声明它的 DLL)
        std::unordered_map<std::string, std::string> seenProgId;
        bool capWarned = false;
        for (auto& tl : typelibParser_->cachedResults()) {
            auto it = comLibCanonMap_.find(canonKey(tl->tlbPath));
            if (it == comLibCanonMap_.end())
                it = comLibCanonMap_.find(tl->canonPath);  // loadByPath 的 GetLongPathNameW 展开结果
            if (it == comLibCanonMap_.end()) continue;
            const std::string& relPath = it->second;

            for (auto& cc : tl->coclasses) {
                if (cc->progId.empty() || cc->clsidStr.empty()) continue;
                if (comLibRefs_.size() >= 256) {
                    if (!capWarned) {
                        diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                    "ComLib table full (256 entries); further components "
                                    "must be registry-registered");
                        capWarned = true;
                    }
                    continue;
                }
                std::string key = canonKey(cc->progId);
                auto ins = seenProgId.insert({key, relPath});
                if (!ins.second) {
                    // 两个 DLL 导出同一 ProgID: 病态但真实存在 (同名/同版本组件).
                    // 运行期按表序第一条命中即止, 会静默赢 — 必须在编译期告知.
                    diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                "Duplicate ProgID in ComLib components: " + cc->progId +
                                " in both " + ins.first->second + " and " + relPath +
                                "; first wins");
                }
                comLibRefs_.push_back({cc->progId, cc->clsidStr, cc->name, relPath});
            }
        }
    }

    if (options.verbose && !comLibRefs_.empty()) {
        std::cerr << "C3: ComLib= reg-free components: " << comLibRefs_.size() << "\n";
        for (const auto& e : comLibRefs_) {
            std::cerr << "  " << e[0] << "  " << e[1] << "  <- " << e[3] << "\n";
        }
    }

    // 2.6 Fix <vbeclipse> 2026-10-06: VB6 原生 Object= 行（组件声明）的 OCX → 免注册表收集
    // 「免注册」是运行期优先策略，不是给 Object= 另安的语义（它本来就带着文件路径）。
    // 只有 vbp 里 Object= 显式声明过的 OCX 进表 — 普通 Reference= / auto-typelib 加载的
    // typelib 一律不进。与 ComLib= 同构: 表为空时产物不调 vb6_OcxRefRegister,
    // 运行期 vb6_Form_ControlsAdd 走原注册表路径, 一字不改.
    if (!ocxCanonMap_.empty()) {
        auto canonKey = [](const std::string& p) {
            std::string c = p;
            for (char& x : c) {
                if (x >= 'A' && x <= 'Z') x = (char)(x - 'A' + 'a');
                else if (x == '\\') x = '/';
            }
            return c;
        };
        std::unordered_map<std::string, std::string> seenProgId;
        bool capWarned = false;
        for (auto& tl : typelibParser_->cachedResults()) {
            auto it = ocxCanonMap_.find(canonKey(tl->tlbPath));
            if (it == ocxCanonMap_.end())
                it = ocxCanonMap_.find(tl->canonPath);  // loadByPath 的 GetLongPathNameW 展开结果
            if (it == ocxCanonMap_.end()) continue;
            const std::string& relPath = it->second;
            for (auto& cc : tl->coclasses) {
                if (cc->progId.empty() || cc->clsidStr.empty()) continue;
                if (ocxLibRefs_.size() >= 256) {
                    if (!capWarned) {
                        diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                    "OCX reg-free table full (256 entries); further controls "
                                    "must be registry-registered");
                        capWarned = true;
                    }
                    continue;
                }
                std::string key = canonKey(cc->progId);
                auto ins = seenProgId.insert({key, relPath});
                if (!ins.second) {
                    diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                "Duplicate ProgID in OCX components: " + cc->progId +
                                " in both " + ins.first->second + " and " + relPath +
                                "; first wins");
                }
                ocxLibRefs_.push_back({cc->progId, cc->clsidStr, cc->name, relPath});
            }
        }
    }

    if (options.verbose && !ocxLibRefs_.empty()) {
        std::cerr << "C3: Object= reg-free OCX controls: " << ocxLibRefs_.size() << "\n";
        for (const auto& e : ocxLibRefs_) {
            std::cerr << "  " << e[0] << "  " << e[1] << "  <- " << e[3] << "\n";
        }
    }

    // 3. 输出加载结果 (verbose模式)
    if (options.verbose) {
        std::cerr << "C3: TypeLib import: ";
        int totalCoClasses = 0, totalIfaces = 0, totalModules = 0;
        for (auto& tl : typelibParser_->cachedResults()) {
            totalCoClasses += (int)tl->coclasses.size();
            totalIfaces += (int)tl->interfaces.size();
            totalModules += (int)tl->modules.size();
            // P24-04: verbose module details
            if (!tl->modules.empty()) {
                for (auto& m : tl->modules) {
                    std::cerr << "\n  MODULE: " << m->name << " dllPath=" << m->dllPath
                              << " funcs=" << m->functions.size() << " consts=" << m->constants.size();
                    for (auto& f : m->functions) {
                        std::cerr << "\n    func: " << f.realName << " memid=" << f.memid;
                    }
                }
            }
        }
        std::cerr << totalCoClasses << " coclasses, " << totalIfaces
                  << " interfaces, " << totalModules << " modules from "
                  << typelibParser_->cachedResults().size()
                  << " type libraries" << std::endl;
    }

    // P24-04: verbose - show each cached TypeLib info
    if (options.verbose) {
        for (auto& tl : typelibParser_->cachedResults()) {
            std::cerr << "  TL: " << tl->tlbPath << " cclasses=" << tl->coclasses.size() << " ifaces=" << tl->interfaces.size() << " mods=" << tl->modules.size() << std::endl;
        }
    }
    // 账 #305 第448刀: 收集 typelib 接口名 (小写全名 + 末段)。供语义层 Implements 判"已知外部
    // 接口" → 命中即不再报 VB3044 (纯噪音消减; legacy 收割走 clsSym->implementsNames, 与此无关)。
    typelibIfaceNames_.clear();
    for (auto& tl : typelibParser_->cachedResults()) {
        for (auto& ifc : tl->interfaces) {
            if (!ifc) continue;
            std::string lo = ifc->name;
            for (char& ch : lo) ch = (char)std::tolower((unsigned char)ch);
            typelibIfaceNames_.insert(lo);
            size_t dot = lo.rfind('.');
            if (dot != std::string::npos) typelibIfaceNames_.insert(lo.substr(dot + 1));
        }
    }
    // 账 #305 第50刀 (blade-450, typelib-sink 桥 B): 收集 typelib **纯 vtable 接口**
    //   (TKIND_INTERFACE: !isDispatch && !isDual → comVtblBase=3) 的服务端发射表, 供发码层
    //   专用薄 vtable 发射器 QI 回真 IID + 交 IUnknown 前置的标准槽表。绝不进 ifaces_/语义校验。
    //   真语料 VBWebView2: IVBWebView2*Handler / IVBWebView2EnvironmentOptions* 皆此族。
    typelibSinks_.clear();
    // gate: 只收"工程里真被某模块 Implements 的接口名" (小写全名 + 末段)。否则连 stdole 的
    //   IFont/IPicture/IEnumVARIANT、SAX 等一堆已加载但无人实现的纯接口都会发薄面对 → 全线膨胀。
    std::unordered_set<std::string> implIfaceSet;
    for (auto& mod : modules_) {
        if (!mod) continue;
        for (auto& impl : mod->implements) {
            if (!impl) continue;
            std::string lo = Symbol::toLower(impl->interfaceName);
            if (lo.empty()) continue;
            implIfaceSet.insert(lo);
            size_t dot = lo.rfind('.');
            if (dot != std::string::npos) implIfaceSet.insert(lo.substr(dot + 1));
        }
    }
    for (auto& tl : typelibParser_->cachedResults()) {
        if (!tl->fromExplicitTypelib) continue;   // 点1: 只吃 --typelib 显式源 (不吃注册 typelib)
        for (auto& ifc : tl->interfaces) {
            if (!ifc) continue;
            if (ifc->isDispatch || ifc->isDual) continue;   // 只发纯接口; disp/dual 交 IDispatch 路
            if (ifc->iidStr.empty()) continue;              // 无真 IID 不接 (否则等于 mint)
            std::string lo = ifc->name;
            for (char& ch : lo) ch = (char)std::tolower((unsigned char)ch);
            if (typelibSinks_.count(lo)) continue;          // 首个定义者为准 (跨库重名不覆盖)
            // 未被任何类 Implements → 不发 (末段匹配点号限定名)
            std::string lastSeg = (lo.rfind('.') != std::string::npos) ? lo.substr(lo.rfind('.') + 1) : lo;
            if (!implIfaceSet.count(lo) && !implIfaceSet.count(lastSeg)) continue;
            TypelibSinkIface sk;
            sk.name = ifc->name;
            sk.iid = ifc->iidStr;
            sk.isDispatch = false;
            for (auto& m : ifc->members) {
                TypelibSinkMember sm;
                const std::string mk = Symbol::toLower(m.name);
                switch (m.kind) {
                    case ComMemberKind::PropertyGet:    sm.key = "get_" + mk;     sm.isPropGet = true;    break;
                    case ComMemberKind::PropertyPut:    sm.key = "put_" + mk;     sm.isPropPut = true;    break;
                    case ComMemberKind::PropertyPutRef: sm.key = "putref_" + mk;  sm.isPropPutRef = true; break;
                    default:                            sm.key = mk;                                     break;
                }
                sm.realName = m.realName;
                sm.retType = m.returnType;
                sm.returnTypeName = m.returnTypeName;
                sm.memid = m.memid;
                sm.vtableIndex = m.vtableIndex;
                for (auto& p : m.params) {
                    TypelibSinkParam sp;
                    sp.name = p.name;
                    sp.type = p.type;
                    sp.typeName = p.typeName;
                    sp.isByVal = !(p.direction == ComParamDir::Out
                                  || p.direction == ComParamDir::InOut
                                  || p.direction == ComParamDir::RetVal);
                    sp.isOptional = p.isOptional;
                    sp.isRetval = (p.direction == ComParamDir::RetVal);  // B3c: [out,retval] → void* 出参
                    sp.isParamArray = p.isParamArray;
                    sp.isVariantRef = p.isVariantRef;  // 账 #305 第62刀 (blade-462)
                    sm.params.push_back(std::move(sp));
                }
                sk.members.push_back(std::move(sm));
            }
            // 成员按 vtable 真实顺序排 (vtableIndex 升序; -1 落尾, 保持相对声明序)
            std::stable_sort(sk.members.begin(), sk.members.end(),
                [](const TypelibSinkMember& a, const TypelibSinkMember& b) {
                    int ia = a.vtableIndex < 0 ? INT_MAX : a.vtableIndex;
                    int ib = b.vtableIndex < 0 ? INT_MAX : b.vtableIndex;
                    return ia < ib;
                });
            typelibSinks_.emplace(lo, std::move(sk));
        }
    }
    // 纯 vtable sink 的 IID 一律来自 TypeLib 本身（同名/同 IID 由声明库直接给出），
    // 不再维护按产品名硬编码的 QI alias 表。
    // 方案2 路1 (blade-450 B2b): 记下"实现了≥1 typelib 纯 sink 接口"的类名 (小写), 供发码层
    //   ByRef 类实例→sink 形参那一闸判 `vb6_tv_thin_<cls>` 是否存在。
    typelibSinkClasses_.clear();
    {
        std::unordered_map<std::string, std::vector<std::string>> implByIface;  // (留空, 仅判有无)
        (void)implByIface;
        for (auto& mod : modules_) {
            if (!mod) continue;
            bool hasSink = false;
            for (auto& impl : mod->implements) {
                if (!impl) continue;
                std::string lo = Symbol::toLower(impl->interfaceName);
                std::string seg = (lo.rfind('.') != std::string::npos) ? lo.substr(lo.rfind('.') + 1) : lo;
                if (typelibSinks_.count(lo) || typelibSinks_.count(seg)) { hasSink = true; break; }
            }
            if (hasSink) typelibSinkClasses_.insert(Symbol::toLower(mod->moduleName));
        }
    }
    buildRawVtableAbiMaps();
    return true;  // TypeLib加载失败不阻断编译
}

// ============================================================
// 通用纯 vtable 客户端调用: 从已加载 TypeLib 建 IID -> ABI 表
// ============================================================
void Driver::buildRawVtableAbiMaps() {
    rawVtableAbis_.clear();
    rawVtableRecords_.clear();
    if (!typelibParser_) return;

    auto& cached = typelibParser_->cachedResults();

    // 工程内 `Type`/`Public Type`/`Private Type` 名 (小写)。VB6 语义: 工程内声明优先于
    // 引用库 → 同名 TypeLib record 一律不导入，避免生成第二份同名的 vb6_type_<Name>。
    std::unordered_set<std::string> projectUdtLower;
    for (auto& mod : modules_) {
        if (!mod) continue;
        for (auto& decl : mod->declarations) {
            if (decl && decl->kind == ASTNodeKind::TypeDecl) {
                auto& td = static_cast<TypeDecl&>(*decl);
                if (!td.name.empty()) projectUdtLower.insert(Symbol::toLower(td.name));
            }
        }
    }
    auto fillRawFields = [](RawRecord& dst, const ComRecordInfo& src) {
        for (auto& f : src.fields) {
            RawRecordField rf;
            rf.name = f.name;
            rf.abiType = f.abiType;
            rf.offset = f.offset;
            rf.size = f.size;
            rf.arrayDims = f.arrayDims;
            dst.fields.push_back(std::move(rf));
        }
    };

    // 1) 记录布局: 显式/ABI TypeLib 优先；Reference/自动加载 TypeLib 的 record 只补
    //    未被占用的名字 (工程同名/显式记录一律跳过，第一份为准)。
    struct RecSource { RawRecord rec; bool fromAbi = false; };
    std::vector<RecSource> recSources;
    for (auto& tl : cached) {
        if (!tl || (!tl->fromExplicitTypelib && !tl->fromAbiTypelib)) continue;
        for (auto& rec : tl->records) {
            if (!rec || rec->name.empty()) continue;
            RecSource src;
            src.fromAbi = tl->fromAbiTypelib;
            src.rec.name = rec->name;
            src.rec.size = rec->size;
            fillRawFields(src.rec, *rec);
            rawVtableRecords_[rec->name] = src.rec;
            recSources.push_back(std::move(src));
        }
    }
    std::unordered_set<std::string> rawRecordNamesLower;
    for (auto& kv : rawVtableRecords_) rawRecordNamesLower.insert(Symbol::toLower(kv.first));
    for (auto& tl : cached) {
        if (!tl || tl->fromExplicitTypelib || tl->fromAbiTypelib) continue;
        for (auto& rec : tl->records) {
            if (!rec || rec->name.empty()) continue;
            std::string lower = Symbol::toLower(rec->name);
            if (projectUdtLower.count(lower)) continue;
            if (rawRecordNamesLower.count(lower)) continue;
            RawRecord rr;
            rr.name = rec->name;
            rr.size = rec->size;
            rr.fromReference = true;
            fillRawFields(rr, *rec);
            rawRecordNamesLower.insert(lower);
            rawVtableRecords_.emplace(rec->name, std::move(rr));
        }
    }
    // 同布局配对: 原始 ABI record (如 tagRECT/tagPOINT) 匹配 VB 声明库里的
    // 对应 record (如 APIRECT/APIPOINT)，发码时用 VB 侧的 C 结构体类型。
    // 仅限显式/ABI 记录；Reference 记录不参与配对，免得被同名布局串名。
    for (auto& kv : rawVtableRecords_) {
        RawRecord& rr = kv.second;
        if (rr.fromReference) continue;
        for (const auto& src : recSources) {
            if (src.rec.name == rr.name) continue;
            if (src.fromAbi) continue;
            if (src.rec.fields.size() != rr.fields.size() || rr.fields.empty()) continue;
            bool same = true;
            for (size_t i = 0; i < rr.fields.size(); ++i) {
                if (src.rec.fields[i].abiType != rr.fields[i].abiType) { same = false; break; }
            }
            if (same) { rr.vbTypeName = src.rec.name; break; }
        }
    }

    // 2) 纯 vtable 接口 ABI: 跳过 dual/dispatch；普通声明库先入，--abi-typelib 最终覆盖。
    auto addIface = [&](const ComInterfaceInfo& ifc) {
        if (ifc.isDispatch || ifc.isDual || ifc.iidStr.empty()) return;
        RawVtableIface ri;
        ri.name = ifc.name;
        ri.iid = ifc.iidStr;
        ri.baseIid = ifc.baseIidStr;
        for (auto& m : ifc.members) {
            if (m.vtableIndex < 0) continue;
            // 同一 slot 只保留一条 FUNCDESC 定义（get/put 槽位本身不同，不会撞）。
            bool dup = false;
            for (auto& ex : ri.methods) if (ex.slot == m.vtableIndex) { dup = true; break; }
            if (dup) continue;
            RawVtableMethod rm;
            rm.slot = m.vtableIndex;
            rm.name = m.realName.empty() ? m.name : m.realName;
            rm.returnsHresult = m.returnsHresult;
            rm.returnAbiType = m.returnAbiType;
            for (auto& p : m.params) {
                RawVtableParam rp;
                int32_t d = 1;
                switch (p.direction) {
                    case ComParamDir::Out:    d = 2; break;
                    case ComParamDir::InOut:  d = 3; break;
                    case ComParamDir::RetVal: d = 6; break; // out|retval
                    default:                  d = 1; break;
                }
                if (p.isOptional) d |= 8;
                rp.dir = d;
                rp.abiType = p.abiType;
                rm.params.push_back(std::move(rp));
            }
            ri.methods.push_back(std::move(rm));
        }
        if (ri.methods.empty()) return;
        rawVtableAbis_[normalizeRawIid(ri.iid)] = std::move(ri);
    };
    // 三趟: 显式声明库 + VBP Reference 库建立，`--abi-typelib` 再覆盖真实 ABI。
    for (auto& tl : cached) {
        if (!tl || tl->fromAbiTypelib) continue;
        if (!tl->fromExplicitTypelib) continue;
        for (auto& ifc : tl->interfaces) if (ifc) addIface(*ifc);
    }
    for (auto& tl : cached) {
        if (!tl || !tl->fromVbpReference || tl->fromAbiTypelib) continue;
        for (auto& ifc : tl->interfaces) if (ifc) addIface(*ifc);
    }
    for (auto& tl : cached) {
        if (!tl || !tl->fromAbiTypelib) continue;
        for (auto& ifc : tl->interfaces) if (ifc) addIface(*ifc);
    }

    // 继承链合并: 把基接口的 vtable 槽补进派生接口，解决投影接口把上游版本的
    // 方法拍平进同一 IID、而原始 ABI TypeLib 按版本分层声明的问题。
    for (int iter = 0; iter < 64; ++iter) {
        bool changed = false;
        for (auto& kv : rawVtableAbis_) {
            if (kv.second.baseIid.empty()) continue;
            auto bit = rawVtableAbis_.find(normalizeRawIid(kv.second.baseIid));
            if (bit == rawVtableAbis_.end()) continue;
            for (const auto& bm : bit->second.methods) {
                if (kv.second.findSlot(bm.slot)) continue;
                kv.second.methods.push_back(bm);
                changed = true;
            }
        }
        if (!changed) break;
    }

    // 3) 每个 IID 选出源码可见的声明接口名（优先非 ABI 投影库的同 IID 接口，
    //    这样 raw 调用返回接口指针时能落回 VB 源码使用的接口符号）。
    for (auto& kv : rawVtableAbis_) {
        std::string norm = kv.first;
        for (auto& tl : cached) {
            if (!tl || tl->fromAbiTypelib) continue;
            for (auto& ifc : tl->interfaces) {
                if (!ifc) continue;
                if (normalizeRawIid(ifc->iidStr) == norm) {
                    kv.second.symbolName = ifc->name;
                    break;
                }
            }
            if (!kv.second.symbolName.empty()) break;
        }
        if (kv.second.symbolName.empty()) kv.second.symbolName = kv.second.name;
    }
}

// ============================================================
// C30-11 第十一刀: --dump-com-sigs（只读诊断）
// ============================================================
// 为什么要有它: 内建兜底表（registerBuiltinScriptingTypelib）现在只登类名，
// 接口是空的 —— 没 scrrun 的机器上成员就只能运期 by-name。要真签名，就得跟**本机真库**
// 逐成员对齐；手抄 76+ 个成员迟早走偏。这里只负责把已加载的库原样吐出来，
// 表由它生成、由 C30-11 第十二刀的「两种编译发码逐字节相同」把关。
namespace {

const char* dumpTypeName(Vb6Type t) {
    switch (t) {
        case Vb6Type::Empty: return "Empty";
        case Vb6Type::Null: return "Null";
        case Vb6Type::Integer: return "Integer";
        case Vb6Type::Long: return "Long";
        case Vb6Type::Single: return "Single";
        case Vb6Type::Double: return "Double";
        case Vb6Type::Currency: return "Currency";
        case Vb6Type::Date: return "Date";
        case Vb6Type::String: return "String";
        case Vb6Type::Object: return "Object";
        case Vb6Type::Error: return "Error";
        case Vb6Type::Boolean: return "Boolean";
        case Vb6Type::Variant: return "Variant";
        case Vb6Type::DataObject: return "DataObject";
        case Vb6Type::Decimal: return "Decimal";
        case Vb6Type::Byte: return "Byte";
        case Vb6Type::ULong: return "ULong";
        case Vb6Type::LongPtr: return "LongPtr";
        case Vb6Type::LongLong: return "LongLong";
        case Vb6Type::SByte: return "SByte";
        case Vb6Type::UInteger: return "UInteger";
        case Vb6Type::ULongLong: return "ULongLong";
        case Vb6Type::UserDefinedType: return "UserDefinedType";
        case Vb6Type::Void: return "Void";
        default: return "Unknown";
    }
}

const char* dumpKindName(ComMemberKind k) {
    switch (k) {
        case ComMemberKind::Method: return "Method";
        case ComMemberKind::PropertyGet: return "PropertyGet";
        case ComMemberKind::PropertyPut: return "PropertyPut";
        case ComMemberKind::PropertyPutRef: return "PropertyPutRef";
    }
    return "Method";
}

const char* dumpDirName(ComParamDir d) {
    switch (d) {
        case ComParamDir::In: return "In";
        case ComParamDir::Out: return "Out";
        case ComParamDir::InOut: return "InOut";
        case ComParamDir::RetVal: return "RetVal";
    }
    return "In";
}

} // namespace

void Driver::dumpComSigs(std::ostream& os, const std::string& filter) {
    if (!typelibParser_) return;
    for (auto& tl : typelibParser_->cachedResults()) {
        if (!filter.empty() && tl->name.find(filter) == std::string::npos &&
            tl->tlbPath.find(filter) == std::string::npos) {
            bool any = false;
            for (auto& cc : tl->coclasses)
                if (cc->name.find(filter) != std::string::npos || cc->progId.find(filter) != std::string::npos) any = true;
            // 具名类型地基: 纯接口库 (无 coclass, 如 VBWebView2Impl) 也要能按接口名命中 filter
            for (auto& ifc : tl->interfaces)
                if (ifc->name.find(filter) != std::string::npos) { any = true; break; }
            if (!any) continue;
        }
        os << "TL\t" << tl->name << "\t" << tl->version << "\t" << tl->tlbPath << "\n";
        for (auto& cc : tl->coclasses) {
            if (!filter.empty() && cc->name.find(filter) == std::string::npos &&
                cc->progId.find(filter) == std::string::npos &&
                tl->name.find(filter) == std::string::npos) continue;
            os << "CC\t" << cc->name << "\t" << cc->progId << "\t" << cc->clsidStr << "\t"
               << cc->defaultIfaceName << "\t" << (cc->defaultIface ? 1 : 0);
            // P242: 事件源接口 (WithEvents 需要) 也一并吐出来, 供内建签名表机械生成。
            if (!cc->defaultSourceIfaceName.empty())
                os << "\tsource=" << cc->defaultSourceIfaceName;
            os << "\n";
            if (!cc->defaultIface) continue;
            const ComInterfaceInfo& ifc = *cc->defaultIface;
            os << "IF\t" << cc->name << "\t" << ifc.name << "\t" << ifc.iidStr << "\t"
               << "dual=" << (ifc.isDual ? 1 : 0) << "\tdispatch=" << (ifc.isDispatch ? 1 : 0)
               << "\tdefault=" << ifc.defaultMemberName << "\n";
            for (auto& m : ifc.members) {
                os << "MB\t" << cc->name << "\t" << m.realName << "\t" << dumpKindName(m.kind)
                   << "\t" << dumpTypeName(m.returnType) << "\t" << m.memid << "\t" << m.vtableIndex
                   << "\t" << m.params.size();
                // 具名类型地基 (账 #305 第446刀): 返回为具名用户类型时追加尾列 (生成器按下标读, 忽略尾列;
                // scrrun 等无名库不会走到这里 → 既有 builtin_scripting_sigs.inc 逐字节不变)
                if (!m.returnTypeName.empty()) os << "\tname=" << m.returnTypeName;
                os << "\n";
                for (size_t pi = 0; pi < m.params.size(); pi++) {
                    const ComParamInfo& pa = m.params[pi];
                    os << "PA\t" << cc->name << "\t" << m.realName << "\t" << pa.name << "\t"
                       << dumpTypeName(pa.type) << "\t" << dumpDirName(pa.direction) << "\t"
                       << "opt=" << (pa.isOptional ? 1 : 0);
                    if (!pa.typeName.empty()) os << "\tname=" << pa.typeName;  // 具名类型地基
                    os << "\n";
                }
            }
        }
        // 具名类型地基 (账 #305 第446刀): 独立接口段 (TKIND_INTERFACE/DISPATCH 直接挂在库下,
        // 非某 coclass 的默认接口)。新前缀 IS/MS/PS, gen_builtin_com_sigs.ps1 只认 CC/IF/MB/PA/TL
        // 且按下标读 → 这些行被忽略, 既有 builtin_scripting_sigs.inc 逐字节不变。
        for (auto& ifc : tl->interfaces) {
            if (!filter.empty() && tl->name.find(filter) == std::string::npos &&
                tl->tlbPath.find(filter) == std::string::npos &&
                ifc->name.find(filter) == std::string::npos) continue;
            os << "IS\t" << ifc->name << "\t" << ifc->iidStr << "\t"
               << "dual=" << (ifc->isDual ? 1 : 0) << "\tdispatch=" << (ifc->isDispatch ? 1 : 0)
               << "\n";
            for (auto& m : ifc->members) {
                os << "MS\t" << ifc->name << "\t" << m.realName << "\t" << dumpKindName(m.kind)
                   << "\t" << dumpTypeName(m.returnType) << "\t" << m.memid << "\t" << m.vtableIndex
                   << "\t" << m.params.size();
                if (!m.returnTypeName.empty()) os << "\tname=" << m.returnTypeName;
                os << "\n";
                for (size_t pi = 0; pi < m.params.size(); pi++) {
                    const ComParamInfo& pa = m.params[pi];
                    os << "PS\t" << ifc->name << "\t" << m.realName << "\t" << pa.name << "\t"
                       << dumpTypeName(pa.type) << "\t" << dumpDirName(pa.direction) << "\t"
                       << "opt=" << (pa.isOptional ? 1 : 0);
                    if (!pa.typeName.empty()) os << "\tname=" << pa.typeName;
                    os << "\n";
                }
            }
        }
        // 枚举段: C3 原有 --dump-com-sigs 不输出枚举, 内建签名表生成器只能另读 raw TLB dump。
        // 这里把类型名与成员值一并吐出, 让生成脚本只依赖 C3 自己的输出。
        for (auto& en : tl->enums) {
            if (!filter.empty() && tl->name.find(filter) == std::string::npos &&
                tl->tlbPath.find(filter) == std::string::npos &&
                en->name.find(filter) == std::string::npos) continue;
            os << "EN\t" << en->name << "\t" << en->members.size() << "\n";
            for (auto& em : en->members) {
                os << "EM\t" << en->name << "\t" << em.name << "\t" << em.value << "\n";
            }
        }
    }
}

} // namespace vb6c3
