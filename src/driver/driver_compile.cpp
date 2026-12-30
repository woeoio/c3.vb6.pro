// driver_compile.cpp - C3 编译器驱动: 编译入口与主流程编排
// 2026-09-17 从 src/driver/driver.cpp 纯搬移（逐行未改）：
//   原第 182~544 行

#include "driver/driver.hpp"
#include "driver/detail/phase_timing.hpp"   // ai/030 续: C3_TIMING=1 的相位计时
#include "common/diagnostics.hpp"
#include "common/encoding.hpp"
#include "common/sha1.hpp"
#include "common/source_manager.hpp"
#include "ast/ast.hpp"
#include "semantics/semantic_analyzer.hpp"
#include "semantics/type_system.hpp"      // 账 #230 §B139: 目标架构注入语义层
#include "driver/rtl_embedded.hpp"
#include "project/vbp_parser.hpp"
#include "project/package_manifest.hpp"   // ai/023 S01: 包引用三条硬校验
#include "project/frx_extract.hpp"        // Fix 195: --extract-frx
#include <iostream>
#include <fstream>
#include <filesystem>
#include <algorithm>
#include <chrono>
#include <cstdio>

#ifdef _WIN32
#include <windows.h>
#include <psapi.h>
#pragma comment(lib, "psapi.lib")   // GetProcessMemoryInfo / EmptyWorkingSet
#endif

namespace vb6c3 {

namespace {
#ifdef _WIN32
// 当前进程的内存读数 (MB)。WorkingSet = 物理驻留; PrivateUsage = 私有提交量。
// 两个都要看: **释放对象**降的是 PrivateUsage, 而**工作集**要靠 EmptyWorkingSet
// 才降 —— 只 clear() 的话, CI 的 mem.csv 一个字节都看不出来。
struct ProcMem {
    unsigned long long ws = 0;
    unsigned long long priv = 0;
};
inline ProcMem readProcMem() {
    ProcMem m;
    // 用 EX 版: PrivateUsage 只在 PROCESS_MEMORY_COUNTERS_EX 里 (基础版没有那个字段)。
    // 布局前段与基础版一致, 传 cb = sizeof(EX) 即可。
    PROCESS_MEMORY_COUNTERS_EX pmc;
    pmc.cb = sizeof(pmc);
    if (GetProcessMemoryInfo(GetCurrentProcess(), reinterpret_cast<PROCESS_MEMORY_COUNTERS*>(&pmc),
                              sizeof(pmc))) {
        m.ws = pmc.WorkingSetSize / (1024ull * 1024ull);
        m.priv = pmc.PrivateUsage / (1024ull * 1024ull);
    }
    return m;
}
#endif
} // namespace

// === 编译入口 ===

CompileResult Driver::compile(int argc, char* argv[]) {
    auto [opts, code] = parseArgs(argc, argv);
    if (code != 0) {
        return {false, "", 1, 0};          // 参数错误 (未知选项 / 未指定源文件)
    }
    if (opts.sourceFiles.empty()) {
        // -h / --help / --version: 已显示帮助或版本, 属"正常退出"而非失败.
        // success=true 是这里的必要标记: 真正的编译失败也会给出
        // success=false 且 errorCount=0 (如 GUI 工程链接未产出 exe), main.cpp 正是
        // 依据 success 区分两者 — 若此处留 false 则帮助/版本会被判为失败 (退出码 1).
        return {true, "", 0, 0};
    }
    return compile(opts);
}

CompileResult Driver::compile(const CompileOptions& options) {
    CompileResult result;
    diag_->clear();

    // 账 #230 §B139: 把目标架构贯通到语义层 —— 必须在任何语义分析之前。
    //   语义层此前拿不到 --arch, 凡"宽度随架构"处只能拿**宿主** sizeof(void*) 顶替
    //   (typeSize(LongPtr) 就是), 而 C3 是 x64 进程: 目标 --arch x86 时会答 8 而非 4。
    //   §B138 起 VarPtr/StrPtr/ObjPtr 已答 LongPtr, 这个数会被真正用上, 故先把它正过来。
    //   两个 compile 重载都汇到这一处, 注入一次即可覆盖全部入口。
    TypeSystem::setTargetPtrBits((options.arch == "x86") ? 32 : 64);

    // 应用警告抑制 (性能优化: 减少大型项目的日志I/O)
    for (int id : options.suppressedWarningIds) {
        diag_->suppress(static_cast<DiagnosticID>(id));
    }

    // === 阶段0: VBP工程文件解析 ===
    // 如果输入是.vbp文件, 展开源文件列表
    CompileOptions effectiveOpts = options;
    if (options.sourceFiles.size() == 1) {
        const auto& srcFile = options.sourceFiles[0];
        bool isVbg = false;
        std::string projectInput = srcFile;
        std::vector<std::string> groupProjects;  // every `Project=` member of a .vbg
        if (srcFile.size() >= 4 &&
            (srcFile.compare(srcFile.size()-4, 4, ".vbg") == 0 ||
             srcFile.compare(srcFile.size()-4, 4, ".VBG") == 0)) {
            isVbg = true;
        }
        if (isVbg) {
            // b954: VB6 project group (.vbg) entry. A group is a tiny text descriptor;
            // compile its StartupProject (fallback: first Project=) resolved next to
            // the .vbg file. This keeps C3 usable with grpTestDGC.vbg directly.
            std::string startup;
            std::string firstProject;
            std::ifstream vbgIn(std::filesystem::u8path(srcFile), std::ios::binary);
            std::string line;
            bool firstLine = true;
            while (std::getline(vbgIn, line)) {
                if (firstLine && line.size() >= 3 &&
                    (unsigned char)line[0] == 0xEF && (unsigned char)line[1] == 0xBB &&
                    (unsigned char)line[2] == 0xBF) {
                    line.erase(0, 3);
                }
                firstLine = false;
                if (!line.empty() && line.back() == '\r') line.pop_back();
                auto eq = line.find('=');
                if (eq == std::string::npos) continue;
                std::string key = line.substr(0, eq);
                std::string val = line.substr(eq + 1);
                auto trim = [](std::string& s) {
                    const char* ws = " \t\r\n\"";
                    auto b = s.find_first_not_of(ws);
                    auto e = s.find_last_not_of(ws);
                    s = (b == std::string::npos) ? std::string() : s.substr(b, e - b + 1);
                };
                trim(key);
                trim(val);
                std::transform(key.begin(), key.end(), key.begin(), ::tolower);
                if (key == "startupproject" && !val.empty()) startup = val;
                else if (key == "project" && !val.empty()) {
                    groupProjects.push_back(val);
                    if (firstProject.empty()) firstProject = val;
                }
            }
            if (startup.empty()) startup = firstProject;
            if (startup.empty()) {
                std::cerr << "C3: 错误: .vbg文件中没有StartupProject/Project: " << srcFile << std::endl;
                result.errorCount = 1;
                return result;
            }
            std::filesystem::path vbpPath = std::filesystem::u8path(srcFile).parent_path()
                / std::filesystem::u8path(startup);
            if (!std::filesystem::exists(vbpPath)) {
                std::cerr << "C3: 错误: .vbg引用的工程不存在: " << pathToUtf8(vbpPath) << std::endl;
                result.errorCount = 1;
                return result;
            }
            projectInput = pathToUtf8(vbpPath);
            if (options.verbose) {
                std::cout << "C3: 加载工程组: " << srcFile << " -> " << startup << std::endl;
            }
        }
        bool isVbp = srcFile.size() >= 4 &&
            (srcFile.compare(srcFile.size()-4, 4, ".vbp") == 0 ||
             srcFile.compare(srcFile.size()-4, 4, ".VBP") == 0);
        if (isVbp || isVbg) {

            VbpProject project = VbpParser::parse(projectInput);
            if (project.sources.empty()) {
                std::cerr << "C3: 错误: .vbp文件中没有源文件: " << srcFile << std::endl;
                result.errorCount = 1;
                return result;
            }

            if (options.verbose) {
                std::cout << "C3: 加载工程: " << project.projectName
                          << " (" << project.sources.size() << " 个源文件)" << std::endl;
            }

            // 展开源文件列表 (将相对路径转为绝对路径)
            effectiveOpts.sourceFiles.clear();
            // Fix <vbeclipse>: Object=*\A<工程>.vbp 私有控件工程引用 ——
            // 被引工程的全部源码 (.bas/.cls/.frm/.ctl) 并入本次编译, 其公开
            // 枚举/类/模块符号随之可见 (VB6 私有控件工程引用的语义)。
            // 相对路径以【被引 vbp 所在目录】为基准, 与 VB6 一致。
            for (const auto& refPath : project.projectRefs) {
                auto refAbs = project.resolvePath(refPath);
                if (!std::filesystem::exists(refAbs)) {
                    diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                "Project reference not found: " + pathToUtf8(refAbs));
                    continue;
                }
                VbpProject refProject = VbpParser::parse(pathToUtf8(refAbs));
                for (const auto& entry : refProject.sources) {
                    effectiveOpts.sourceFiles.push_back(
                        pathToUtf8(refProject.resolvePath(entry.filePath)));
                }
                for (const auto& entry : refProject.sources) {
                    if (!entry.clsidStr.empty()) {
                        std::string lowerName = entry.moduleName;
                        std::transform(lowerName.begin(), lowerName.end(), lowerName.begin(), ::tolower);
                        classClsidMap_[lowerName] = entry.clsidStr;
                    }
                }
                if (options.verbose) {
                    std::cout << "C3: project reference " << refPath
                              << " (" << refProject.sources.size() << " 个源文件)" << std::endl;
                }
            }
            // EBuilder (.vbg): project-group source references.
            // A startup project whose `Reference=*\G{...}#...#EBComOBJ\EBComOBJ.dll#`
            // names a group member's ActiveX output binds to that member's *source* in
            // the VB6 IDE project group. Fold the member's sources into this compile
            // (same as projectRefs above) and drop the binary typelib reference, so the
            // result is one exe that directly calls the vbp source without shipping or
            // registering an ActiveX DLL.
            if (isVbg && !groupProjects.empty()) {
                auto baseLower = [](const std::string& p) {
                    std::string s = p;
                    auto pos = s.find_last_of("\\/");
                    if (pos != std::string::npos) s = s.substr(pos + 1);
                    std::transform(s.begin(), s.end(), s.begin(), ::tolower);
                    return s;
                };
                auto normPathLower = [](std::filesystem::path p) {
                    std::string s = pathToUtf8(p.lexically_normal());
                    std::transform(s.begin(), s.end(), s.begin(), ::tolower);
                    return s;
                };
                const std::string startupNorm = normPathLower(std::filesystem::u8path(projectInput));
                std::vector<std::string> foldedOutputs;  // member output basenames consumed by Reference=
                for (const auto& grpRel : groupProjects) {
                    auto grpAbs = std::filesystem::u8path(srcFile).parent_path()
                        / std::filesystem::u8path(grpRel);
                    if (!std::filesystem::exists(grpAbs)) continue;
                    if (normPathLower(grpAbs) == startupNorm) continue;
                    VbpProject member = VbpParser::parse(pathToUtf8(grpAbs));
                    std::vector<std::string> memberOuts;
                    if (!member.exeName.empty()) memberOuts.push_back(baseLower(member.exeName));
                    if (!member.projectName.empty()) {
                        std::string pn = member.projectName;
                        std::transform(pn.begin(), pn.end(), pn.begin(), ::tolower);
                        memberOuts.push_back(pn + ".dll");
                        memberOuts.push_back(pn + ".exe");
                    }
                    // Is this member referenced by the startup project's binary Reference= lines?
                    bool referenced = false;
                    for (const auto& ref : project.references) {
                        if (ref.path.empty()) continue;
                        const std::string rb = baseLower(ref.path);
                        for (const auto& mo : memberOuts) {
                            if (!mo.empty() && rb == mo) { referenced = true; break; }
                        }
                        if (referenced) break;
                    }
                    if (!referenced) continue;
                    for (const auto& mo : memberOuts) foldedOutputs.push_back(mo);
                    for (const auto& entry : member.sources) {
                        effectiveOpts.sourceFiles.push_back(
                            pathToUtf8(member.resolvePath(entry.filePath)));
                    }
                    for (const auto& entry : member.sources) {
                        if (!entry.clsidStr.empty()) {
                            std::string lowerName = entry.moduleName;
                            std::transform(lowerName.begin(), lowerName.end(), lowerName.begin(), ::tolower);
                            classClsidMap_[lowerName] = entry.clsidStr;
                        }
                    }
                    if (options.verbose) {
                        std::cout << "C3: project group source reference " << grpRel
                                  << " (" << member.sources.size() << " 个源文件)" << std::endl;
                    }
                }
                if (!foldedOutputs.empty()) {
                    // Drop the matching binary Reference= entries so the typelib import
                    // pipeline does not also try to load the ActiveX DLL.
                    project.references.erase(
                        std::remove_if(project.references.begin(), project.references.end(),
                            [&](const VbpProject::Reference& ref) {
                                if (ref.path.empty()) return false;
                                const std::string rb = baseLower(ref.path);
                                for (const auto& mo : foldedOutputs) {
                                    if (!mo.empty() && rb == mo) return true;
                                }
                                return false;
                            }),
                        project.references.end());
                }
            }
            for (const auto& entry : project.sources) {
                auto absPath = project.resolvePath(entry.filePath);
                effectiveOpts.sourceFiles.push_back(pathToUtf8(absPath));
            }

            // P6.8: 收集VBP中的CLSID映射
            for (const auto& entry : project.sources) {
                if (!entry.clsidStr.empty()) {
                    std::string lowerName = entry.moduleName;
                    std::transform(lowerName.begin(), lowerName.end(), lowerName.begin(), ::tolower);
                    classClsidMap_[lowerName] = entry.clsidStr;
                }
            }

            // 如果没有指定输出文件, 使用工程名
            // 保存VBP工程基名 (用于输出文件命名)
            // 优先使用ExeName32的stem, 否则用VBP文件名
            if (!project.exeName.empty()) {
                // project.exeName is already UTF-8 from VBP parser (GBK→UTF-8)
                // Must construct path from wstring to avoid ACP reinterpretation
                std::filesystem::path exePath(utf8ToPath(project.exeName));
                projectBaseName_ = pathToUtf8(exePath.stem());
            } else {
                // srcFile 是 UTF-8, 必须用 utf8ToPath 构造; 直接用 path(const char*)
                // 会让 Windows 按 ACP 解释, 中文被破坏成 '?' -> 输出文件名非法 -> LNK1104
                std::filesystem::path vbpPath(utf8ToPath(projectInput));
                projectBaseName_ = pathToUtf8(vbpPath.stem());
            }
            // 注意: 不再设置effectiveOpts.outputFile, 让runLinker通过projectBaseName_统一处理
            // 这样确保输出路径始终包含outputDir前缀
            // CoClass 身份的 <Proj> 用 vbp 的 Name= 字段 (VB6 的 ProgID 语义就是
            // <工程名>.<类名>); 求解处再退到 projectBaseName_ (ai/026 三节 / ai/022 D46)。
            vbpProjectName_ = project.projectName;
            // P11.1: Save VBP Path32 for output directory resolution
            if (!project.outputPath.empty()) {
                projectPath32_ = pathToUtf8(project.resolvePath(project.outputPath));
            }

            // Fix 142: 保存 Startup= 启动对象, 供代码生成阶段决定哪个模块生成入口点
            startupObject_ = project.startupObject;

            // === 静态库搜索根 (ai/024 E2, 批次 T01) ===
            // 基准 = vbp 所在目录 (绝不引入 cwd 基准)。搜索顺序:
            //   vbp 的 LibDir= 各项 (按书写顺序, vbp 相对) → CLI --libdir 各项 → <vbp>/Lib
            // 默认根排在最后, 保证"显式总赢过隐式"。
            {
                std::error_code ec;
                std::filesystem::path vbpAbs = std::filesystem::absolute(utf8ToPath(projectInput), ec);
                if (ec) vbpAbs = utf8ToPath(projectInput);
                staticLibPaths_.setBaseDir(pathToUtf8(vbpAbs.parent_path()));
                for (const auto& d : project.libDirs) {
                    staticLibPaths_.addRoot(pathToUtf8(project.resolvePath(d)));
                }
                for (const auto& d : options.libDirs) {
                    // CLI 给的目录: 与 LibDir= 同一基准 (工程目录)。全流程只有"工程目录"
                    // 这一个基准, 命令行也不例外 —— 构建结果不该随 cwd 而变 (E2)。
                    staticLibPaths_.addRoot(d);
                }
                staticLibPaths_.addDefaultRoot();
                // 附加静态库 (M4): vbp 的 ExtraLib= 在前, CLI 的 --extra-lib 在后
                for (const auto& x : project.extraLibs) extraLibRaw_.push_back(x);
                for (const auto& x : options.extraLibs) extraLibRaw_.push_back(x);
                if (options.verbose && !staticLibPaths_.roots().empty()) {
                    std::cout << "C3: 静态库搜索根 (" << staticLibPaths_.roots().size() << "):";
                    for (const auto& r : staticLibPaths_.roots()) std::cout << " " << r;
                    std::cout << std::endl;
                }
            }


            // === 包引用检查 (ai/023 S01: 三条硬校验; S02: 源码级加载) ===
            //   逃逸/冲突 → error (退出码非零); 缺文件 → warning (D7 不拒收)。
            std::vector<ResolvedPackage> resolvedPkgs;
            checkPackages(project, options.packageRoots, *diag_, &resolvedPkgs);
            if (diag_->hasErrors()) {
                // 硬错误不进管线 (与 "vbp 无源文件" 同款早退); 诊断先落 stderr
                std::cerr << diag_->toString();
                result.errorCount = diag_->errorCount();
                result.warningCount = diag_->warningCount();
                return result;
            }

            // === S05: --check-packages 只读模式 ===
            // 解析 + 逐文件 sha1/size 校验已完成 (警告也在上面 diag_ 里), 这里把
            // 解析结果打印成人类可读清单后直接退出, 不进编译管线。供 CI 预检。
            if (options.checkPackagesOnly) {
                auto lowerOfCopy = [](std::string s) {
                    for (char& c : s) c = static_cast<char>(::tolower(static_cast<unsigned char>(c)));
                    return s;
                };
                if (resolvedPkgs.empty()) {
                    std::cout << "C3: no package references in this project" << std::endl;
                }
                for (const auto& rp : resolvedPkgs) {
                    std::cout << "C3: package " << rp.name << "-" << rp.version << " -> "
                              << pathToUtf8(rp.dir) << std::endl;
                    for (const auto& fe : rp.manifest.files) {
                        std::cout << "    file " << fe.path;
                        std::error_code fec;
                        auto fp = rp.dir / utf8ToPath(fe.path);
                        if (!std::filesystem::exists(fp, fec)) {
                            std::cout << "  MISSING" << std::endl;
                            continue;
                        }
                        std::string actual = sha1HexOfFile(pathToUtf8(fp));
                        if (fe.sha1.empty()) {
                            std::cout << "  (no hash in manifest)" << std::endl;
                        } else if (lowerOfCopy(fe.sha1) == actual) {
                            std::cout << "  sha1=OK" << std::endl;
                        } else {
                            std::cout << "  sha1=MISMATCH (actual " << actual << ")"
                                      << std::endl;
                        }
                    }
                }
                result.success = true;   // 只读模式恒成功; 诊断 (警告) 照常打印
                result.errorCount = diag_->errorCount();
                result.warningCount = diag_->warningCount();
                if (result.warningCount > 0) std::cerr << diag_->toString();
                return result;
            }

            // === S02: 源码级加载 ===
            // 把包内 .bas/.cls 追加进编译集 (v1 只允许标准模块与类模块, 023 八-5)。
            // 模块名 = 源码头 `Attribute VB_Name`; 与宿主模块名冲突 → 硬错
            // (023 六节第三条硬校验的 "已加载模块名" 部分)。
            // S03: 同时登记 导出信息表 + 文件→包映射, 供 frontend 回填
            // module->packageName 与跨模块注入处做导出过滤。
            if (!resolvedPkgs.empty()) {
                // 宿主已加载的模块名 (大小写不敏感, Windows 同款)
                auto lowerOf = [](std::string s) {
                    for (char& c : s) c = static_cast<char>(::tolower(static_cast<unsigned char>(c)));
                    return s;
                };
                std::vector<std::string> hostModNames;
                for (const auto& entry : project.sources) {
                    if (!entry.moduleName.empty()) hostModNames.push_back(lowerOf(entry.moduleName));
                }

                for (const auto& rp : resolvedPkgs) {
                    // 导出信息表 (key: 小写包名)
                    auto& info = packageExportInfos_[lowerOf(rp.name)];
                    info.friendVisible = rp.manifest.friendVisible;
                    for (const auto& ex : rp.manifest.exports) {
                        info.exportedModules[lowerOf(ex.name)] = true;
                    }

                    for (const auto& fe : rp.manifest.files) {
                        // v1 边界: 只加载 .bas/.cls (023 八-5; .frm/.ctl 禁入包)
                        bool isBas = fe.path.size() >= 4 && fe.path.compare(fe.path.size()-4, 4, ".bas") == 0;
                        bool isCls = fe.path.size() >= 4 && fe.path.compare(fe.path.size()-4, 4, ".cls") == 0;
                        if (!isBas && !isCls) continue;

                        auto srcPath = rp.dir / utf8ToPath(fe.path);
                        std::error_code sec;
                        if (!std::filesystem::exists(srcPath, sec)) continue; // 已警告过 (D7)

                        auto src = SourceBuffer::readAndConvertToUtf8(pathToUtf8(srcPath));
                        std::string modName = extractVbModuleName(src.content);
                        if (!modName.empty()) {
                            std::string lowerName = lowerOf(modName);
                            for (const auto& h : hostModNames) {
                                if (h == lowerName) {
                                    diag_->error(DiagnosticID::VbpPackageConflict, SourceLocation{},
                                                 "package module name conflicts with host module: " +
                                                 rp.name + "/" + modName);
                                }
                            }
                            hostModNames.push_back(lowerName); // 包间也不得撞名
                        }
                        std::string srcUtf8 = pathToUtf8(srcPath);
                        packageOfFile_[normSourceKey(srcUtf8)] = lowerOf(rp.name);
                        // S03: 预计算本模块被包边界屏蔽的成员 (供 visit 期报 VB7006)
                        {
                            bool modExported =
                                packageExportInfos_[lowerOf(rp.name)]
                                    .exportedModules.count(lowerOf(modName)) > 0;
                            bool friendOk = packageExportInfos_[lowerOf(rp.name)].friendVisible;
                            auto& blocked = packageBlockedNames_[lowerOf(rp.name)];
                            for (const auto& [acc, proc] : extractProcDecls(src.content)) {
                                bool allowedProc =
                                    modExported &&
                                    (acc == "public" || (acc == "friend" && friendOk));
                                if (!allowedProc) {
                                    blocked[lowerOf(proc)] = modName;
                                }
                            }
                            // S04: 类模块的**类名**同样受导出边界约束。
                            // 类不走符号注入 (消费方 codegen 用 lookupTypeSymbol),
                            // 拦不住就会静默退化成后期绑定 COM 调用 —— 编译通过、
                            // 运行期才失败。非导出类在此进屏蔽表, 由语义层报 VB7006。
                            if (isCls && !modName.empty() && !modExported) {
                                packageBlockedClasses_[lowerOf(rp.name)][lowerOf(modName)] = modName;
                            }
                        }
                        effectiveOpts.sourceFiles.push_back(srcUtf8);
                        if (options.verbose) {
                            std::cout << "C3: package " << rp.name << "-" << rp.version
                                      << " source: " << fe.path
                                      << (modName.empty() ? "" : " (module " + modName + ")")
                                      << std::endl;
                        }
                    }
                }
                if (diag_->hasErrors()) {
                    std::cerr << diag_->toString();
                    result.errorCount = diag_->errorCount();
                    result.warningCount = diag_->warningCount();
                    return result;
                }
            }

            // P6.6: 从VBP工程类型推断是否为ActiveX DLL
            // Fix <vbeclipse>: `Type=Control` (ActiveX 控件, .ocx) **也是** DLL —— VB6 里
            // 控件工程产出的是 COM 服务器 DLL, 只是扩展名与 Type=DLL 不同. 此前只认
            // ActiveXDLL, 控件工程因此走 isGui 分支 → 链接命令发 `/SUBSYSTEM:WINDOWS`
            // 且不带 /DLL → CRT 去找 WinMain, 而生成端发的是 ActiveX DLL 入口
            // (com_entry.c: DllGetClassObject/DllRegisterServer/...) → LNK2019 WinMain
            // 无法解析. ActiveXControl 与 ActiveXDLL 同样置 isDll, 扩展名由 outputExt 决定.
            if (project.dpiAware == 0) {
                effectiveOpts.dpiUnaware = true;  // DpiAware=0 in .vbp
            }
            if (!effectiveOpts.isDll &&
                (project.projectType == VbpProjectType::ActiveXDLL ||
                 project.projectType == VbpProjectType::ActiveXControl)) {
                effectiveOpts.isDll = true;
                if (effectiveOpts.verbose) {
                    std::cout << "C3: 检测到ActiveX DLL工程 (Type="
                              << (project.projectType == VbpProjectType::ActiveXControl
                                      ? "Control" : "DLL")
                              << ")" << std::endl;
                }
            }
            // 第414格: Type=OleExe —— 产物是 EXE, 但对外是 COM 本地服务器。
            // 需要与 DLL 同样的两样东西: 类型库 (跨进程 marshal 靠它) 与 ProgID 前缀
            // (类型库/CoClass 的确定性命名种子)。isDll 保持 false, 产物仍是 .exe。
            if (project.projectType == VbpProjectType::ActiveXExe) {
                effectiveOpts.isActiveXExe = true;
                if (effectiveOpts.dllProgId.empty()) {
                    effectiveOpts.dllProgId = project.projectName.empty() ? "VB6EXE" : project.projectName;
                }
                if (effectiveOpts.libidStr.empty() && !project.libidStr.empty()) {
                    effectiveOpts.libidStr = project.libidStr;
                }
                if (effectiveOpts.verbose) {
                    std::cout << "C3: 检测到ActiveX EXE工程 (Type=OleExe)" << std::endl;
                }
            }
            // ProgID前缀: 优先CLI指定, 否则用工程名
            if (effectiveOpts.isDll && effectiveOpts.dllProgId.empty()) {
                effectiveOpts.dllProgId = project.projectName.empty() ? "VB6DLL" : project.projectName;
            }
            // LibID: 优先CLI --libid, 其次VBP的LibID=字段, 都空则编译期自动生成
            // (typelib_builder.cpp:125 的 fallback)
            if (effectiveOpts.isDll && effectiveOpts.libidStr.empty() && !project.libidStr.empty()) {
                effectiveOpts.libidStr = project.libidStr;
                if (effectiveOpts.verbose) {
                    std::cout << "C3: 使用VBP指定的LibID: " << project.libidStr << std::endl;
                }
            }
            // P23-01: Feed VBP Reference= and Object= entries into TypeLib import pipeline
            // Reference= GUID -> loadByClsid, path -> loadByPath (fallback when GUID not in registry)
            for (const auto& ref : project.references) {
                if (!ref.guid.empty()) {
                    effectiveOpts.typelibRefs.push_back(ref.guid);
                }
                // P24-04: 同时推送resolved path作为fallback
                // 当GUID未注册(regsvr32未运行)时, loadByClsid会失败, 此时可loadByPath
                if (!ref.path.empty()) {
                    auto resolvedPath = project.resolvePath(ref.path);
                    if (std::filesystem::exists(resolvedPath)) {
                        effectiveOpts.typelibRefs.push_back(resolvedPath.u8string());
                    } else {
                        // P24-04 续: VBP 里写死的类型库路径在本机不存在时原为静默丢弃,
                        // 只留 GUID 去查注册表; 两者都失败就完全没有该类型库信息,
                        // 早绑定 / GlobalNameSpace 语法随即退化成未定义符号 (LNK2019).
                        // 明确提示路径无效, 便于判断是否需先注册该类型库.
                        diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                    "TypeLib reference path not found: " + resolvedPath.u8string());
                    }
                }
            }
            // Object= GUID (ActiveX controls) -> loadByClsid
            //
            // 口径（2026-11-18 澄清，只改注释）: **Object= 是 VB6 原生的组件声明行**，不是 C3 的扩展。
            // VB6 自己这两种写法我们都原样解析（vbp_parser.cpp）：
            //   Object={GUID}#maj#min#0; 文件.ocx   —— 组件（OCX）引用（仓库 400 个 vbp / 25 条实测全是这种）
            //   Object=*\A相对路径.vbp             —— 私有控件工程引用
            // 「免注册」**不是给它安的第二个语义**，只是拿这一行本来就带的文件路径去做运行期优先策略：
            // 命中则 LoadLibrary+DllGetClassObject，未命中/表空则回到原注册表路径（ax_host.c 注释同口径）。
            // C3 独有的免注册扩展只有一个名字: ComLib=（下方 Fix 160）。
            for (const auto& obj : project.objects) {
                if (!obj.guid.empty()) {
                    effectiveOpts.typelibRefs.push_back(obj.guid);
                    // Fix 143: 记录 OCX 文件路径, 供运行时 LoadLibrary+DllGetClassObject 免注册实例化第三方 OCX 控件.
                    // 注意区分两种路径:
                    //   - typelibRefs(下方) 用【绝对】路径: 那是【编译期】读取 OCX 类型库用, 必须在构建机找得到;
                    //   - ocxFiles_/ocxRefs_(下方) 烘焙【相对 exe】的路径: 那是【运行期】用, 支持把 OCX 放进
                    //     exe 旁的子目录 (如 bin\) 后在任意机器免注册加载, 不依赖构建机的绝对目录.
                    if (!obj.fileName.empty()) {
                        auto ocxPath = project.resolvePath(obj.fileName);
                        if (std::filesystem::exists(ocxPath)) {
                            effectiveOpts.typelibRefs.push_back(pathToUtf8(std::filesystem::absolute(ocxPath)));
                            std::string g143 = obj.guid;
                            std::transform(g143.begin(), g143.end(), g143.begin(), ::tolower);
                            g143.erase(std::remove(g143.begin(), g143.end(), '{'), g143.end());
                            g143.erase(std::remove(g143.begin(), g143.end(), '}'), g143.end());
                            ocxFiles_[g143] = obj.fileName;   // 相对 exe 的路径 (如 "bin\\NewTab01.ocx")
                            ocxRefs_.push_back({g143, obj.fileName});
                            // Fix <vbeclipse> 2026-10-06: canonical 绝对路径 → 相对 exe 路径,
                            // 供 runTypeLibImport 按 typelib 文件路径反查 OCX 免注册表.
                            std::string canon = pathToUtf8(std::filesystem::absolute(ocxPath));
                            for (char& c : canon) {
                                if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
                                else if (c == '\\') c = '/';
                            }
                            ocxCanonMap_[canon] = obj.fileName;   // 同路径去重
                        }
                    }
                }
            }
            // Fix 160: ComLib=<相对 exe 的组件 DLL 路径> — 免注册 COM (与 Object= 控件同款机制)
            //   编译期: 绝对路径压入 typelibRefs → loadByPath → LoadTypeLibEx(REGKIND_NONE),
            //           读取 DLL 内嵌类型库的全部 coclass (CLSID 来自 TYPEATTR->guid,
            //           ProgID 来自 coclass 的 progid 类型属性, 都不查注册表);
            //   运行期: runTypeLibImport 收集成 {ProgID, CLSID, coclass名, 相对exe路径} 表,
            //           cgen 烘焙进产物, vb6_CreateObject 按 ProgID 命中后走
            //           LoadLibrary+DllGetClassObject 免注册激活.
            //   路径语义与 Object= 一致: typelibRefs 用【绝对】路径 (构建机读类型库用),
            //   烘焙进产物的用【相对 exe】路径 (便携分发, 不依赖构建机目录).
            for (const auto& libRaw : project.comLibs) {
                auto libPath = project.resolvePath(libRaw);
                if (!std::filesystem::exists(libPath)) {
                    // 与 Reference= 缺失同款提示 (上方 P24-04 续), 不静默丢弃
                    diag_->warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                "ComLib path not found: " + pathToUtf8(libPath));
                    continue;
                }
                std::string absLib = pathToUtf8(std::filesystem::absolute(libPath));
                effectiveOpts.typelibRefs.push_back(absLib);
                // canonical 键: 小写 + 统一分隔符, 与 loadByPath 的 canonPath 归一方式一致
                // (loadByPath 额外做 GetLongPathNameW 短路径展开, 反查时两条都试)
                std::string canon = absLib;
                for (char& c : canon) {
                    if (c >= 'A' && c <= 'Z') c = (char)(c - 'A' + 'a');
                    else if (c == '\\') c = '/';
                }
                comLibCanonMap_[canon] = libRaw;   // 同路径去重: 重复 ComLib= 只留一条
            }

            // P23-05: Collect version info from VBP for VS_VERSION_INFO resource
            verMajor_ = project.majorVer;
            verMinor_ = project.minorVer;
            verRevision_ = project.revisionVer;
            verCompanyName_ = project.companyName;
            verFileDescription_ = project.fileDescription;
            verLegalCopyright_ = project.legalCopyright;
            verProductName_ = project.productName;
            verComments_ = project.comments;
            verLegalTrademarks_ = project.legalTrademarks;
            verOriginalFileName_ = project.originalFileName;
            verTitle_ = project.title;
            verHelpFile_ = project.helpFile;
            // P23-03: Collect ResFile path
            if (!project.resFile.empty()) {
                userResFile_ = pathToUtf8(project.resolvePath(project.resFile));
            }
            // 账 #305 第328刀: 图标来处存原样, 由链接期一次性解析 (driver_link.cpp)。
            // Startup 那一位早就有了（上面 Fix 142 那段），这里只补 IconForm 这一问。
            iconFormName_ = project.iconForm;
        }
    }

    // === 静态库搜索根 (单文件模式, 无 .vbp) ===
    // 基准 = 第一个源文件所在目录 (E2: 绝不引入 cwd 基准)。多源文件直编时以首个为准,
    // 这时用 --libdir 显式给根才是可靠做法。
    if (staticLibPaths_.baseDir().empty() && !effectiveOpts.sourceFiles.empty()) {
        std::error_code ec;
        std::filesystem::path sp = std::filesystem::absolute(
            utf8ToPath(effectiveOpts.sourceFiles[0]), ec);
        if (ec) sp = utf8ToPath(effectiveOpts.sourceFiles[0]);
        staticLibPaths_.setBaseDir(pathToUtf8(sp.parent_path()));
        for (const auto& d : options.libDirs) {
            staticLibPaths_.addRoot(d);
        }
        staticLibPaths_.addDefaultRoot();
        for (const auto& x : options.extraLibs) extraLibRaw_.push_back(x);
        if (options.verbose && !staticLibPaths_.roots().empty()) {
            std::cout << "C3: 静态库搜索根 (" << staticLibPaths_.roots().size() << "):";
            for (const auto& r : staticLibPaths_.roots()) std::cout << " " << r;
            std::cout << std::endl;
        }
    }

    // === P7: .frm窗体描述解析 ===
    if (effectiveOpts.dumpFrm) {
        bool hasFrm = false;
        for (const auto& srcFile : effectiveOpts.sourceFiles) {
            if (srcFile.size() >= 4 &&
                (srcFile.compare(srcFile.size()-4, 4, ".frm") == 0 ||
                 srcFile.compare(srcFile.size()-4, 4, ".FRM") == 0)) {
                hasFrm = true;
                auto frm = FrmParser::parse(srcFile);

                std::cout << "=== FrmParser: " << srcFile << " ===\n";
                std::cout << "Version: " << frm.version << "\n";
                std::cout << "FormName: " << frm.form.formName << "\n";
                std::cout << "ControlType: " << FrmParser::controlTypeToVb6Name(frm.form.formControl.controlType) << "\n";

                // 窗体属性
                std::cout << "Properties:\n";
                for (const auto& [k, v] : frm.form.formControl.properties) {
                    std::cout << "  " << k << " = " << v.rawText << "\n";
                }

                // 控件列表
                std::cout << "Controls (" << frm.form.formControl.children.size() << "):\n";
                for (const auto& ctrl : frm.form.formControl.children) {
                    std::cout << "  " << FrmParser::controlTypeToVb6Name(ctrl.controlType)
                              << " " << ctrl.controlName;
                    if (ctrl.index >= 0) std::cout << "(" << ctrl.index << ")";
                    std::cout << " [" << ctrl.controlTypeName << "]\n";
                    for (const auto& [k, v] : ctrl.properties) {
                        std::cout << "    " << k << " = " << v.rawText << "\n";
                    }
                    // 子控件
                    for (const auto& child : ctrl.children) {
                        std::cout << "    " << FrmParser::controlTypeToVb6Name(child.controlType)
                                  << " " << child.controlName << "\n";
                    }
                }

                // 复合属性块
                for (const auto& block : frm.form.formControl.propertyBlocks) {
                    std::cout << "PropertyBlock: " << block.blockName << "\n";
                    for (const auto& [k, v] : block.properties) {
                        std::cout << "  " << k << " = " << v.rawText << "\n";
                    }
                }

                std::cout << "CodeSection: " << frm.codeSection.size() << " chars\n";
                std::cout << "\n";
            }
        }
        if (!hasFrm) {
            std::cerr << "C3: --dump-frm: 未找到.frm文件\n";
        }
    result.success = true;
        return result;
    }

    // === Fix 195: .frx 设计期取值 -> VB 代码 ===
    // 出口 = 生成 <窗体>.frx.bas, 把 .frx 里的设计期数据搬成 Form_Load 里的赋值,
    // 之后 .frx 可删 (编译期本来就把它内联进 C 代码, exe 从不读它)。
    if (effectiveOpts.extractFrx) {
        bool hasFrm = false;
        for (const auto& srcFile : effectiveOpts.sourceFiles) {
            std::string lower = srcFile;
            for (auto& c : lower) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
            if (lower.size() < 4 || lower.compare(lower.size() - 4, 4, ".frm") != 0) continue;
            hasFrm = true;

            auto frm = FrmParser::parse(srcFile);
            auto frxPath = resolveFrmResourceFile(frm, ".frx");
            auto exported = frxExtractToVb(frm, frxPath);
            if (!exported.error.empty()) {
                std::cerr << "C3: --extract-frx: " << srcFile << ": " << exported.error << "\n";
                result.errorCount = 1;
                return result;
            }

            auto outPath = std::filesystem::path(utf8ToPath(srcFile));
            outPath.replace_extension(".frx.bas");
            std::ofstream ofs(outPath, std::ios::binary);
            if (!ofs.is_open()) {
                std::cerr << "C3: --extract-frx: 无法写入 " << pathToUtf8(outPath) << "\n";
                result.errorCount = 1;
                return result;
            }
            ofs << exported.content;
            ofs.close();

            std::cout << "C3: 已导出 " << exported.assignmentCount << " 条赋值 -> "
                      << pathToUtf8(outPath) << "\n";
            // 大工程可能有几十上百个图片资源, 控制台只提示前几条, 全量清单在生成的文件里
            for (size_t si = 0; si < exported.skipped.size() && si < 6; ++si) {
                std::cout << "C3:   需手工处理: " << exported.skipped[si] << "\n";
            }
            if (exported.skipped.size() > 6) {
                std::cout << "C3:   (另有 " << (exported.skipped.size() - 6)
                          << " 项需手工处理, 清单见生成文件)\n";
            }
        }
        if (!hasFrm) {
            std::cerr << "C3: --extract-frx: 未找到.frm文件\n";
        }
        result.success = result.errorCount == 0;
        return result;
    }

    c3PhaseMark("vbp+expand");  // ai/030 续: C3_TIMING 相位计时 (下同)
    // === 阶段1: 词法分析 ===
    if (!runLexer(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // dump-tokens模式: 输出完token就结束, 不继续流水线
    if (effectiveOpts.dumpTokens) {
        result.success = true;
        return result;
    }

    c3PhaseMark("lex");
    // === 阶段1.5: 预处理 (条件编译) ===
    if (!runPreprocess(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // dump-preprocess模式: 输出完预处理token就结束
    if (effectiveOpts.dumpPreprocess) {
        result.success = true;
        return result;
    }

    c3PhaseMark("preprocess");
    // === 阶段2: 语法分析 ===
    if (!runParser(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // dump-ast模式: 已在runParser中输出, 结束
    if (effectiveOpts.dumpAST) {
        result.success = true;
        return result;
    }

    c3PhaseMark("parse");
    // === 阶段2.5: TypeLib导入 (P6.3, 前期绑定) ===
    if (!runTypeLibImport(effectiveOpts)) {
        // TypeLib加载失败不阻断编译, 仅降级为后期绑定
        if (effectiveOpts.verbose) {
            std::cerr << "C3: note: TypeLib import skipped, using late binding" << std::endl;
        }
    }

    // C30-11 第十一刀（只读诊断）: --dump-com-sigs —— 把已加载类型库的类型逐条打到 stdout 后退出。
    // 存在的理由只有一个: 内建兜底表要用**本机真库**生成, 不能手抄。
    if (effectiveOpts.dumpComSigs) {
        dumpComSigs(std::cout, effectiveOpts.dumpComSigsFilter);
        result.success = true;
        return result;
    }

    // === 阶段2.6: 泛型单态化 (tB 扩展, G2) — 模板登记 + 使用点物化.
    // 必须早于语义: 注入的特化声明要作为普通声明被注册/发码.
    if (!runGenericsPrepass()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段2.7: Interface 契约登记表 (tB 扩展, B02) — 名字/Extends 链/展平槽表.
    // 必须早于语义: 每个模块各一张符号表, 而接口名是工程级唯一的, 契约比对要跨模块查表.
    if (!runInterfacePrepass(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段2.8: 类继承链登记表 (tB 扩展, B07a) — 基名解析/环/深度/v1 边界.
    // 必须早于语义: 派生类的成员合并 (B07b) 要按链序读基类声明, 而每模块各一张符号表.
    // 工程里没有一条 Inherits 时本阶段直接早退, 不改任何生成物 (D24 护栏口径).
    if (!runClassChainPrepass()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段2.9: 静态库引用校验 (ai/024, 批次 T01) — 只校验, 不发码 ===
    // 遍历全部 Declare, 对静态形态的 Lib 串 (Lib "xxx.lib"/"xxx.obj") 做寻址 +
    // 后端格式匹配 + 参数形态检查。工程里没有静态 Declare 时立即早退, 不改生成物
    // (E3 护栏: 动态路径的字节输出必须与基线全同)。
    if (!validateStaticLibRefs(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    c3PhaseMark("typelib+prepasses");
    // === 阶段3: 语义分析 ===
    if (!runSemanticAnalysis(effectiveOpts)) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    c3PhaseMark("semantic");
    // === 阶段3.4: 继承成员合并 (tB 扩展, B07b) — 祖先自有成员并进派生类 Class 符号.
    // 必须早于 3.5: driver_crossmod.cpp 把 Class 符号的成员表逐字段拷给外部工程副本.
    // 工程无 Inherits 时立即 return true (2.8 未建表), 生成物逐字节不变.
    if (!mergeInheritedMembers()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段3.4b: 类虚表槽表 (tB 扩展, B08d) — 每类的有序虚槽清单, 发码按它生成 `__cvtbl`
    // 字段、表类型与表实例。必须早于 3.5: 槽表读的是本工程模块的声明与 3.4 的 inhProcs。
    // 工程无 Inherits、或链上没人写 Overrides 时本阶段只清表不改物, 生成物逐字节不变。
    if (!buildVirtualSlotTables()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段3.4c: CoClass 契约聚合 (tB 扩展, ai/022 D50, 批次 B11/C03b) ===
    // 块里每列一个接口, 就要去 [Implementation] 那个类**连同祖先**查每一槽有没有实现。
    // 必须晚于 2.8 的链表与 3.4 的成员合并: 派生类自己不写成员、由祖先提供那份实现, 是合法形状。
    // 工程没有 CoClass 块时本阶段立即 return true, 生成物逐字节不变。
    if (!runCoClassContractCheck()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    c3PhaseMark("inherit-merge");
    // === 阶段3.5: 跨模块符号链接 ===
    // 多模块项目: 解析跨模块Public符号引用
    if (modules_.size() > 1) {
        if (!runCrossModuleResolution()) {
            std::cerr << diag_->toString();
            result.errorCount = diag_->errorCount();
            result.warningCount = diag_->warningCount();
            return result;
        }
    }

    // === 阶段3.5b: 泛型推断 fixpoint (tB 扩展, G3) ===
    // 裸调泛型的类型实参在延后点解析时绑定并上报; 此处的循环 收请求→物化→
    // 增量分析→重链 至收敛. 无泛型模板立即 return true (逐字节护栏路径).
    if (!runGenericsFixpoint()) {
        std::cerr << diag_->toString();
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === 阶段3.5c: AddressOf 取址的过程标记 (账 #184) ===
    // 放在跨模块链接与泛型 fixpoint 之后: 两者都会改变符号归属, 而发码期各模块
    // 只认自己符号表里的那份标记。
    markAddressOfCallbacks();

    // === 阶段3.6: P6.4 标记接口类 ===
    // 遍历所有模块的类符号, 将被Implements引用的类标记为isInterface
    for (size_t i = 0; i < analyzers_.size(); i++) {
        SymbolTable& symTab = analyzers_[i]->symbolTable();
        for (auto& [key, sym] : symTab.moduleScope()->symbols()) {
            if (sym->kind == SymbolKind::Class && !sym->implementsNames.empty()) {
                // 这个类有Implements列表, 它实现的接口需要标记
                for (const auto& ifaceName : sym->implementsNames) {
                    // 在所有模块中查找并标记接口类
                    for (size_t j = 0; j < analyzers_.size(); j++) {
                        SymbolTable& otherSymTab = analyzers_[j]->symbolTable();
                        Symbol* ifaceSym = otherSymTab.lookupModule(ifaceName);
                        if (ifaceSym && ifaceSym->kind == SymbolKind::Class) {
                            ifaceSym->isInterface = true;
                        }
                    }
                }
            }
        }
    }

    // === 阶段3.6b (b970): Implements 的 typelib 接口成员 → 类符号 ===
    // 类 `Implements MSXML2.IVBSAXContentHandler` 等方法实现的是外部 typelib 接口成员。
    // 把接口成员（真 DISPID/名字/参数）投影到类符号，后端据此给类 COM 包装器补方法表项 +
    // 适配器，使 native/COM 对端按 IDispatch 回调能命中 VB 实现（IVBSAX* 回调路线）。
    if (typelibTable_) {
        for (size_t i = 0; i < analyzers_.size(); i++) {
            SymbolTable& symTab = analyzers_[i]->symbolTable();
            for (auto& [key, sym] : symTab.moduleScope()->symbols()) {
                if (sym->kind != SymbolKind::Class || sym->implementsNames.empty()) continue;
                for (const auto& ifaceName : sym->implementsNames) {
                    Symbol* isym = typelibTable_->lookupModule(ifaceName);
                    if (!isym) isym = typelibTable_->lookup(ifaceName);
                    if (!isym) {
                        size_t dot = ifaceName.rfind('.');
                        if (dot != std::string::npos) {
                            std::string seg = ifaceName.substr(dot + 1);
                            isym = typelibTable_->lookupModule(seg);
                            if (!isym) isym = typelibTable_->lookup(seg);
                        }
                    }
                    if (!isym || isym->kind != SymbolKind::ComInterface) continue;
                    // 纯 vtable sink（ISAXXMLReader/WebView2 handler 等）走 typelibSinks_ 薄 vtable 路径；
                    // 只有 dual/dispatch 接口才投影到 COM 包装器方法表（SAX IVBSAX* 回调路线）。
                    // b972: pure vtable interfaces that still carry real DISPIDs (IMXSchemaDeclHandler /
                    // IXTLRuntime ...) are IDispatch-callable in C3's native model, so project those members;
                    // interfaces with no DISPIDs stay on the typelibSinks_ thin vtable path.
                    bool vtblWithDid = false;
                    if (!isym->comIsDual && isym->comVtblBase != 7) {
                        // explicit --typelib pure-vtable sinks are served by the typelibSinks_ thin
                        // vtable path; do not duplicate them as IDispatch wrapper rows.
                        if (typelibSinks_.count(Symbol::toLower(isym->name))) continue;
                        for (const auto& kv : isym->P().comMethods) {
                            if (kv.second.memid > 0) { vtblWithDid = true; break; }
                        }
                        if (!vtblWithDid) continue;
                    }
                    // 只投影**本类真的实现**的成员（VB 源里声明了 `<接口短名>_<成员>` 的过程），
                    // 并跳过 IUnknown/IDispatch 七枚继承方法（它们不是 SAX/接口契约成员）。
                    std::unordered_set<std::string> declNames;
                    if (i < modules_.size() && modules_[i]) {
                        for (const auto& dd : modules_[i]->declarations) {
                            if (!dd) continue;
                            if (dd->kind == ASTNodeKind::SubDecl)
                                declNames.insert(Symbol::toLower(static_cast<const SubDecl&>(*dd).name));
                            else if (dd->kind == ASTNodeKind::FunctionDecl)
                                declNames.insert(Symbol::toLower(static_cast<const FunctionDecl&>(*dd).name));
                            else if (dd->kind == ASTNodeKind::PropertyDecl)
                                declNames.insert(Symbol::toLower(static_cast<const PropertyDecl&>(*dd).name));
                        }
                    }
                    std::string ifaceLow = Symbol::toLower(ifaceName);
                    std::string ifaceShortLow = ifaceLow;
                    {
                        size_t dot = ifaceLow.rfind('.');
                        if (dot != std::string::npos) ifaceShortLow = ifaceLow.substr(dot + 1);
                    }
                    static const char* kSkipNames[] = { "queryinterface", "addref", "release",
                        "gettypeinfocount", "gettypeinfo", "getidsofnames", "invoke" };
                    for (const auto& kv : isym->P().comMethods) {
                        const ComMethodSig& sg = kv.second;
                        std::string mname = sg.realName.empty() ? kv.first : sg.realName;
                        std::string mlow = Symbol::toLower(mname);
                        bool skip = false;
                        for (const char* sn : kSkipNames) if (mlow == sn) { skip = true; break; }
                        if (skip) continue;
                        if (!declNames.count(ifaceShortLow + "_" + mlow)
                            && !declNames.count(ifaceLow + "_" + mlow)) continue;
                        if (!isym->comIsDual && isym->comVtblBase != 7 && sg.memid <= 0) continue;
                        ImplIfaceMethod im;
                        im.ifaceName = isym->name;
                        im.memberName = mname;
                        im.sig = sg;
                        sym->W().implIfaceMethods.push_back(std::move(im));
                    }
                }
            }
        }
    }

    c3PhaseMark("crossmod+generics+marks");
    // 如果只做语法检查, 到此结束
    if (effectiveOpts.syntaxOnly) {
        result.success = true;
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        return result;
    }

    // === P11.1: Determine output directory ===
    // Priority: user-specified --output-dir > VBP Path32 > source file directory
    std::string outputDir;
    if (!effectiveOpts.outputDir.empty()) {
        // User explicitly specified --output-dir
        outputDir = effectiveOpts.outputDir;
    } else if (!projectPath32_.empty()) {
        // VBP specified Path32
        outputDir = projectPath32_;
    } else {
        // Default: source file directory
        if (effectiveOpts.sourceFiles.size() == 1) {
            std::filesystem::path srcPath(utf8ToPath(effectiveOpts.sourceFiles[0]));
            outputDir = pathToUtf8(srcPath.parent_path());
            // parent_path() returns empty for bare filename (e.g. "hello.bas")
            if (outputDir.empty()) outputDir = ".";
        } else {
            outputDir = ".";
        }
    }
    outputDir = pathToUtf8(std::filesystem::absolute(utf8ToPath(outputDir)));
    if (!std::filesystem::exists(utf8ToPath(outputDir))) {
        std::filesystem::create_directories(utf8ToPath(outputDir));
    }

    // === P11.2: Create session for intermediates ===
    SessionManager session;
    std::string rtlDir = session.create();
    if (rtlDir.empty()) {
        std::cerr << "C3: error: failed to create session directory" << std::endl;
        result.errorCount = 1;
        return result;
    }
    // Intermediates (.c/.h/.obj) go to session root dir; RTL is in session_dir/rtl/
    std::string intermediatesDir = session.sessionDir();
    c3PhaseMark("unpack-rtl");
    // === Stage 4: Code Generation ===
    if (!runCodeGeneration(effectiveOpts, intermediatesDir)) {
        std::cerr << diag_->toString();
        writeErrorLog(outputDir + "/c3-error.log", "code-generation");
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        session.release();
        return result;
    }

    c3PhaseMark("codegen");

    // 账 §56.55: 发码之后放掉 AST 与语义产物, **让 cl 拿到内存**。
    // --emit-c 不跑 cl (driver_link.cpp:714 直接 return) ⇒ 那条路**不释放**,
    // 形状门那条路径一个字节都不碰。
    if (!effectiveOpts.emitC) {
        releaseAstAfterCodegen();
    }

    // === Stage 5: Link ===
    if (!runLinker(effectiveOpts, outputDir, intermediatesDir, session)) {
        std::cerr << diag_->toString();
        writeErrorLog(outputDir + "/c3-error.log", "linking");
        result.errorCount = diag_->errorCount();
        result.warningCount = diag_->warningCount();
        std::cout << "C3: [debug] intermediates kept at: " << intermediatesDir << std::endl;
        session.release();
        return result;
    }

    c3PhaseMark("link");
    // Success: clean up intermediates (unless --keep-for-debug)
    if (!effectiveOpts.keepTemps) {
        session.cleanup();
    } else {
        session.release();  // clear paths so destructor won't delete
        std::cout << "C3: [debug] intermediates kept at: " << intermediatesDir << std::endl;
    }

    // 成功路径也要露出警告 (否则 ai/023 D7 "缺文件→警告不拒收" 这类诊断完全不可见;
    // 只在 warningCount>0 时才打, 避免每次成功构建多打空行)
    if (diag_->hasWarnings()) {
        std::cerr << diag_->toString();
    }
    result.success = true;
    result.outputFile = effectiveOpts.outputFile;
    result.errorCount = diag_->errorCount();
    result.warningCount = diag_->warningCount();
    return result;
}

// === 账 §56.55: 发码后释放 AST 与语义产物, 让 cl 拿到内存 ===
//
// 为什么 (读数来自 PD 整编 CI run 43218740715 的 pd_build.mem.csv):
//   cl 阶段 PEAK_TREE_WS_MB = 9678, 而其中 c3_ws_mb = 9451 —— **9.45 GB 全是 C3
//   自己攥着的**: 623 个 TU 的 AST (modules_) + 539 份语义分析产物 (analyzers_,
//   每个带一份 SymbolTable)。那些东西在 cl 编译期间**一个字节都用不到**, 却把机器
//   的内存占着, 逼得 cl 的 4 个 c1.exe 在内存压力下跑那 190.5 s
//   (= BUILD_SECONDS 308 s 的 62%)。
//
// 放什么 (边界是查过的, 不是猜的):
//   · analyzers_ —— 539 份 SemanticAnalyzer。**link 阶段一个引用都没有**
//     (driver_link.cpp 全文不提 analyzers_); 发码阶段用完 (driver_codegen_module_loop.inc:80)
//     之后即可放。
//   · 每个 Module 的 **AST 内容**: declarations / options / implements / interfaces /
//     coclasses / defTypes / attributes。
//   · **模块元数据一律保留** (moduleName / filename / isFormModule / classTypeParams /
//     packageName / docKind / instancing …) —— driver_link.cpp 的收集段只读这些:
//     driver_link.cpp:744-753 (classTypeParams + moduleName)、:818-820 (isFormModule)、
//     :1274-1280 (isFormModule + moduleName + filename)。动了它们链接就找不到 .c。
//
// 顺带一条 Windows 的事实: **释放 ≠ 工作集变小**。malloc 拿到的页留在进程工作集里
// 不还给系统 ⇒ 必须显式 EmptyWorkingSet, 否则 CI 的 mem.csv 一个字节都看不出来
// (PEAK 是峰值, 释放也不会改它; 能看到的是采样列 tree_ws_mb / c3_ws_mb 在 cl 阶段掉下来)。
void Driver::releaseAstAfterCodegen() {
#ifdef _WIN32
    ProcMem before = readProcMem();
    auto t0 = std::chrono::steady_clock::now();
#endif

    // 1) 539 份语义分析产物 (每个含一份 SymbolTable) —— link 阶段没人用
    analyzers_.clear();

    // 2) 每个模块的 AST 内容 (元数据保留)
    size_t cleared = 0;
    for (auto& m : modules_) {
        if (!m) continue;
        m->declarations.clear();
        m->options.clear();
        m->implements.clear();
        m->interfaces.clear();
        m->coclasses.clear();
        m->defTypes.clear();
        m->attributes.clear();
        ++cleared;
    }

#ifdef _WIN32
    // 把空闲页还给系统 —— 否则"释放了"只是 PrivateUsage 降, 物理内存还占着
    EmptyWorkingSet(GetCurrentProcess());
    ProcMem after = readProcMem();
    double ms = std::chrono::duration<double, std::milli>(
        std::chrono::steady_clock::now() - t0).count();
    if (c3TimingOn()) {
        std::fprintf(stderr,
                     "C3: MEM ast-release modules=%zu cost=%.0f ms ws=%lluMB->%lluMB priv=%lluMB->%lluMB\n",
                     cleared, ms, before.ws, after.ws, before.priv, after.priv);
        std::fflush(stderr);
    }
#endif
}

} // namespace vb6c3
