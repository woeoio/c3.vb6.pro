// driver_codegen_module_loop.inc - runCodeGeneration 函数体片段：逐模块代码生成主循环
// 由 src/driver/driver.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 371~462 行，逐行未改。


    // 账 §B97: 外部模块名单的**唯一排法** = modules_ 的下标序。⚠ 它**不是** .vbp 里
    // Module=/Class=/Form= 的字面先后 —— runParse 末尾有一步**刻意**的稳定前移（类模块排在
    // 标准模块之前，理由见 driver_frontend.cpp:327-339：标准模块里 `Dim WithEvents x As 某类`
    // 要那枚类符号先进表），所以这里的「序」= 前移之后的序（同类之间、窗体与标准模块之间
    // 仍保持 .vbp 的先后）。要点是它**有序且确定**，而不是照抄文件行序。
    // 这份名单往下决定三处输出的行序：
    // 聚合 .c 的 #include 段、.h 的 crossmod #include 段、入口点里 vb6_mod_<X>_init()
    // 的调用序（= 各模块全局的初始化先后）。以前它是 unordered_set，由符号表那枚
    // unordered_map 的遍历造出 ⇒ 「启动序」随编译器二进制漂（实测 tests/cc_id/Id.vbp：
    // HEAD 交 IdMain,VbpImpl,CircleImpl,IdIfaces,IdBlocks，本刀交 IdMain,CircleImpl,VbpImpl,
    // IdIfaces,IdBlocks）。口径：**要保的是确定性**，不是照抄 VB6 ——
    // VB6 的模块级变量只在首次引用时才建，本来就没有这条 eager 序，它是 C3 的实现选择。
    std::unordered_set<std::string> projectModNames;
    for (size_t j = 0; j < modules_.size(); j++) {
        if (modules_[j]) projectModNames.insert(modules_[j]->moduleName);
    }
    auto extModulesInModuleVectorOrder = [&](size_t self) {
        std::vector<std::string> out;
        for (size_t j = 0; j < modules_.size(); j++) {
            if (!modules_[j] || j == self) continue;
            // 泛型模板类 (G4): 不发码 → 不进 include 依赖 (否则悬空 #include)
            if (!modules_[j]->classTypeParams.empty()) continue;
            out.push_back(modules_[j]->moduleName);
        }
        return out;
    };

    // Fix 142: 确定启动对象 (决定哪个模块生成进程入口点).
    // VBP 未写 Startup= 时按 VB6 语义取工程中的第一个窗体模块作为启动窗体;
    // 全无窗体则留空 (此时只有含 Public Sub Main 的模块生成 main).
    std::string startupObject = startupObject_;
    if (startupObject.empty() && modules_.size() > 1) {
        for (size_t k = 0; k < modules_.size(); k++) {
            if (frmFiles_.count(modules_[k]->moduleName)) {
                startupObject = modules_[k]->moduleName;
                break;
            }
        }
    }

    // Fix 143: OCX 文件表 (vbp Object= 收集, CLSID → ocx 绝对路径)
    const std::map<std::string, std::string>& ocxFiles = ocxFiles_;
    const std::vector<std::pair<std::string, std::string>>& ocxRefs = ocxRefs_;

    // Fix 160: ComLib= 免注册组件表 {ProgID, CLSID, coclass名, 相对exe路径}
    const std::vector<std::array<std::string, 4>>& comLibRefs = comLibRefs_;

    // Fix <vbeclipse> 2026-10-06: Object= OCX 免注册组件表 {ProgID, CLSID, coclass名, 相对exe路径}
    const std::vector<std::array<std::string, 4>>& ocxLibRefs = ocxLibRefs_;

    // 账 §G1 / §G1b: 两阶段发码的产物暂存 (模块序) + 工程级 UDT 定义表。
    // G1b: 同名 UDT 按 (模块, 类型名) 区分 —— 模块私有 Type 不再被别模块顶替。
    struct ModArtifact {
        std::string baseName;
        std::string moduleName;   // VB_Name (单文件模式下与 baseName 不同)
        std::string header;
        std::string source;
    };
    struct UdtRec {
        std::string moduleLower;
        std::string typeName;
        std::string block;
    };
    std::vector<ModArtifact> artifacts;
    artifacts.reserve(modules_.size());
    // 账 §56.53: PCH 分组名单重新起算 (runCodeGeneration 只跑一趟, 但别让它继承上一次的残留)
    pchFormModules_.clear();
    // key = moduleLower + '\x1f' + lower(typeName)
    std::unordered_map<std::string, UdtRec> projectUdtDefs;        // 全部定义 (含私有)
    std::unordered_map<std::string, UdtRec> projectPublicUdtDefs;  // 仅 Public, 按类型名
    // TypeLib record 的 C 定义 (键 = lower("vb6_type_X"))：项目 UDT 字段可能按值引用
    // 类型库 record (如 CWPic.PICSize As D3DRECT)，注入项目 UDT 定义时要一并带上。
    std::unordered_map<std::string, std::string> projectRawRecordDefs;
    auto lowerName = [](const std::string& s) { return Symbol::toLower(s); };

    // b861: 全工程 Declare 别名目标预登记。必须在第一个模块 generate 之前完成 ——
    // 否则调用模块先于声明模块时会查不到 DI 目标，退回裸 VB 名并被 SDK A/W 宏改写。
    {
        std::vector<const DeclareDecl*> declareAliasDecls;
        for (const auto& m : modules_) {
            if (!m || !m->classTypeParams.empty()) continue;
            for (const auto& d : m->declarations) {
                if (d && d->kind == ASTNodeKind::DeclareDecl)
                    declareAliasDecls.push_back(static_cast<const DeclareDecl*>(d.get()));
            }
        }
        CCodeGen::preRegisterDeclareAliasTargets(declareAliasDecls);
    }

    for (size_t i = 0; i < modules_.size(); i++) {
        auto& module = modules_[i];
        auto& analyzer = analyzers_[i];

        // 泛型模板类 (tB, G4): 本体不发码 (成员 As T 无法编译); 特化副本作为
        // 独立 Module 已在 runGenericsPrepass 注入 modules_, 各自发码.
        if (!module->classTypeParams.empty()) continue;

        // 确定输出基名
        std::string baseName;
        if (modules_.size() == 1 && !options.outputFile.empty()) {
            // 单文件: 用输出文件名作为基名
            std::filesystem::path p(utf8ToPath(options.outputFile));
            baseName = pathToUtf8(p.stem());
        } else {
            // Fix 013: 多文件: 用 module.moduleName (VB_Name) 作为基名
            // 确保输出文件名与 #include 指令、跨模块 sourceModule 一致
            baseName = module->moduleName;
        }

        // 收集跨模块include需求（账 §B97: 名单按工程声明序排，见文件头那两条）。
        // Fix 075 的语义原样保留：多模块工程里「所有其他模块」都必须在名单里，
        // 否则函数定义名不带模块前缀而跨模块调用带前缀 ⇒ LNK2019。
        auto externalModules = extModulesInModuleVectorOrder(i);
        // 兜底：符号表报了**不在工程表里**的名字（实测本项目内是空集）也留着，
        // 成员集合与改动前一致；getExternalModuleNames() 自身已升序，追加段因此也确定。
        for (const auto& nm : analyzer->symbolTable().getExternalModuleNames()) {
            if (!projectModNames.count(nm)) externalModules.push_back(nm);
        }

        // 账 #305 第318刀 (账 #594): 与 cProcName 同一条条件 —— externalModules 为空
        //   （本工程只有这一枚发码模块）且不是类模块时，本模块的函数发**裸名** vb6_<proc>；
        //   预扫描只登记了 vb6_<模块>_<proc> / vb6_pv_<proc> 两形，裸名这一支从没进过
        //   variantReturnFuncs ⇒ 单模块工程的 Variant 函数被 cExprIsVariant 当裸标量：
        //   `Select Case TagVal()` 发 `BSTR v = vb6_TagVal();`（cl C2440），
        //   `l = VariantFn()` 少一次解包（§B148 同形）。
        if (externalModules.empty() && !module->isClassModule) {
            auto bareIt = variantBareProcNames.find(module->moduleName);
            if (bareIt != variantBareProcNames.end()) {
                for (const auto& bareProc : bareIt->second) {
                    variantReturnFuncs.insert("vb6_" + bareProc);
                }
            }
        }

        // 调用C代码生成器
        // Fix 023: 传入 void* 字段表供 cgen_expr.cpp fallback 路径查询
        CCodeGen cgen(*diag_, analyzer->symbolTable(), analyzer->typeSystem(),
                      &classVoidFieldMap, &classTypedFieldMap, &variantReturnFuncs, options.verbose);
        cgen.setFormModuleNames(formModuleNames);
        cgen.setTypelibLibNames(typelibLibNames);  // b848  // Fix 086: 跨模块窗体默认实例引用
        // 账 §56.48: 「这个 WithEvents 的源类是不是 UC」那一问的名单 (工程内 .ctl 模块名)。
        cgen.setControlModuleNames(controlModuleNames);
        cgen.setDeclareAnsiNames(declareAnsiNames);  // b820: 跨模块 Declare ANSI 编组名
        // 账 #305 第320刀 (账 #592): App.Title 真值 = .vbp 的 Title（空则工程 Name）。
        // 单文件编译（无 .vbp）时为空 ⇒ 入口点一行不发，读取侧退 EXEName（旧口径）。
        // 第330刀 (账 #605) + 第三百五十九刀: 算法仍只住 appTitleSeed() 一处 (DLL 的
        // dllCgen 要同一个值, 两处各抄一遍就会在「Title 与 Name 谁优先」上分家)。
        // 359 刀把「无 Title=」那一档从工程 Name 改成 **exe 名** (ExeName32 的 stem):
        // 参考二进制 (Codejock GUISample.exe) 的 SaveSetting(App.Title, ...) 键就是
        // exe 名, 编译产物要与参考运行的持久化状态同键才能表现一致。
        cgen.setProjectTitle(appTitleSeed());
        cgen.setProjectName(vbpProjectName_);
        // 第387格: App 作为真对象后，版本与信息串从 .vbp 递进去（入口点播种）。
        cgen.setProjectAppVersion(verMajor_, verMinor_, verRevision_);
        cgen.setProjectAppInfo(verCompanyName_, verProductName_, verFileDescription_,
                               verLegalCopyright_, verLegalTrademarks_, verComments_);
        cgen.setProjectHelpFile(verHelpFile_);
        cgen.setStartupObject(startupObject);      // Fix 142: 启动对象 (入口点归属模块)
        cgen.setModulePublicConsts(&modulePublicConsts);  // Fix 086: 跨模块常量内联
        cgen.setDesignerFiles(&frmFiles_);  // Fix 112: 工程内 UserControl 设计器描述
        cgen.setOcxFiles(&ocxFiles);        // Fix 143: vbp Object= 的 ocx 路径表
        cgen.setOcxRefs(&ocxRefs);          // Fix 143b: 实例化 CLSID 以 vbp Object= 为准
        cgen.setComLibRefs(&comLibRefs);    // Fix 160: ComLib= 免注册组件表 (入口点烘焙)
        cgen.setOcxLibRefs(&ocxLibRefs);    // Fix <vbeclipse>: Object= OCX 免注册表 (入口点烘焙)
        // 2026-11-04 免注册 COM 运行期模式: 空串 = 未指定 ⇒ 入口点零注入（产物逐字节不变）
        cgen.setComMode(options.comMode);
        cgen.setComManifest(options.comManifest);
        cgen.setStaticModuleVarNames(&dupModuleVarNames);  // Fix 093b: 撞名模块级变量转 static
        cgen.setShadowModuleVarNames(&shadowModuleVarNames);  // 富贵竹 FIX-004: 非 Public 副本影子名+宏
        cgen.setUdtFieldNames(&udtFieldNamesLower);  // UDT field names never shadow-macro
        cgen.setInterfaceImplementers(&ifaceImplementersMap);  // P6.4+: 接口唯一实现类映射
        cgen.setInterfaceAllImplementers(&ifaceAllImplementersMap);  // Fix <vbeclipse>: 接口全部实现类 (桩分派用)
        cgen.setLegacyIfaceShapes(&legacyIfaceShapeMap);  // 账 #305 新账 #464: legacy 接口槽表的形状归接口自己定
        cgen.setClassChainRegistry(&classes_);  // tB 类继承 (B07b): stage 2.8 只读链登记表
        cgen.setProjectClassNames(&projectClassNames);  // 工程级类名表 (不受同名成员遮蔽)
        cgen.setClassDefaultMembers(&classDefaultMembers);  // 账 #611: 工程类 VB_UserMemId=0 默认成员
        // §11.285 续: 带必填参数的默认成员名单 —— 裸读 `v = obj` 那一站答 449。
        cgen.setClassDefaultMemberNeedsArgs(&classDefaultMemberNeedsArgs);
        cgen.setProjectCoclassNames(&projectCoclassNames);  // 账 #305 §B187: 装箱腿问"这类在 coclass 表里有没有一行"
        cgen.setProjectImplementedNames(&projectImplementedNames);  // 账 #305 §B189 第二档: 接口视图那一族不许按声明档折 TypeName
        cgen.setInterfaceRegistry(&ifaces_);  // tB Interface 契约 (B04): stage 2.7 只读登记表
        cgen.setInterfaceIidMap(&ifaceIds_);  // tB 接口 IID 唯一出口 (B13c): 同一个 Pass E 建的表
        cgen.setTypelibSinks(&typelibSinks_);  // 账 #305 第50刀 (blade-450): typelib 纯 vtable 接口服务端表 (仅发码层, 不进语义层)
        cgen.setRawVtableAbis(&rawVtableAbis_, &rawVtableRecords_);  // TypeLib 驱动的通用纯 vtable 客户端调用 ABI 表
        cgen.setTypelibSinkClasses(&typelibSinkClasses_);  // 方案2 路1: 有 sink 的类名 (ByRef 转换闸)
        cgen.setViaRegistry(&vias_);          // tB 委托式实现 (B10): stage 2.7 Pass D 裁决表
        cgen.setDefaultInstanceClasses(&defaultInstanceClasses);  // P6.4+: 类模块默认实例
        cgen.setClassFieldKindMap(&classFieldKindMap);  // 账 #305 §B168/§B169: 工程级「类 → 标量字段 → 声明档」表
        cgen.setClassWithEventsFieldMap(&classWithEventsFieldMap);  // 「类 → WithEvents 字段 → 源类事件/处理器」表
        cgen.setClassNewFieldMap(&classNewFieldMap);   // 第392格: 「类 → As New 字段 → 目标类名」表 (字段直读的惰性实例化)
        cgen.setClassComNewFieldMap(&classComNewFieldMap);  // 第398格: 「类 → 外部 COM As New 字段 → COM 类型名」表 (With 接收者惰性构造)
        cgen.setClassMemberArrayMap(&classMemberArrayMap);  // 账 #476 §B190: 「类 → 动态数组成员 → 声明语法」表 (只运语法, 档位在出口里映射)
        cgen.setTargetArch(options.arch);            // ai/vb-asm-extension-spec: Asm 块仅 x64
        // 账 §56.52: 裁剪的判据**不再**由 driver 用 AST 扫描提供 —— 那份名单漏类型引用
        // 位点 (VariableDecl/ParameterDecl/TypeDecl/TypeMember 里的类型引用, AST 遍历
        // 走不到), 会把还需要的头裁掉 ⇒ 编译断。判据现在只有一处: 发码器在**发出**
        // 外部引用那一刻登记 (见 cgen_state.inc 的 usedExternalModules_), 外加发码文本反查兜底。

        // 传入模块基名和外部模块列表
        // P6.6: 传递ActiveX DLL模式信息
        // P7: 传递窗体描述 (仅.frm模块有效)
        const FrmFormDesc* frmDescPtr = nullptr;
        auto frmIt = frmFiles_.find(module->moduleName);
        if (frmIt != frmFiles_.end()) {
            frmDescPtr = &frmIt->second.form;
        }
        bool ok = cgen.generate(*module, baseName, externalModules,
                                options.isDll, options.dllProgId, frmDescPtr);
        if (!ok) return false;
        c3PhaseMark("gen " + baseName);   // ai/030 续: 逐模块发码计时 (含串料化)
        // 账 §56.53: 前奏档位**由发码器报** (它知道 isFormModule / isDesignerModule_)。
        // driver 不重判 —— 重判就多一处权威, 两边一旦分家, PCH 头与 TU 的前奏就对不上,
        // 套用 PCH 后的预处理状态与不开 PCH 时不同构 ⇒ 编译结果可能变。
        if (cgen.usesFormPrelude()) {
            pchFormModules_.push_back(baseName);
        }
        c3StatDump("mod " + baseName);    // ai/030 续: 本模块的热函数累计 (emitLine/infer/emitExpr)

        // ai/vb-asm-extension-spec: 回收本模块的 Asm 过程 (体=单个 Asm 块), 交 runLinker 生成 .asm
        for (auto& ap : cgen.asmProcs()) {
            asmProcs_.push_back({baseName, ap});
        }

        // 账 §G1 / §G1b: 生成与落盘拆两阶段 —— 这里只收产物与 UDT 定义块, 不写盘。
        // 原因: 模块 i 的头可能要按值用模块 j>i 定义的 UDT, 单趟边生成边写拿不到 j 的定义块。
        artifacts.push_back({baseName, module->moduleName, cgen.headerCode(), cgen.sourceCode()});
        for (const auto& rec : cgen.udtDefs()) {
            const std::string key = rec.moduleLower + '\x1f' + lowerName(rec.typeName);
            projectUdtDefs.emplace(key, UdtRec{rec.moduleLower, rec.typeName, rec.block});
            if (!rec.isPrivate) {
                projectPublicUdtDefs.emplace(lowerName(rec.typeName),
                                             UdtRec{rec.moduleLower, rec.typeName, rec.block});
            }
        }
        for (const auto& rawKey : cgen.rawRecordDefOrder()) {
            auto rit = cgen.rawRecordDefs().find(rawKey);
            if (rit != cgen.rawRecordDefs().end()) {
                projectRawRecordDefs.emplace(lowerName(rawKey), rit->second);
            }
        }
    }

    // ===== 阶段 2 (账 §G1 / §G1b): 让每个 .h 自足, 再落盘 =====
    // 头里出现的 `vb6_type_X` 若本工程有定义块, 就按依赖序把完整 struct 体提到
    // `#include "vb6rtl.h"` 之后。C 的值成员要求完整类型, 旧的"只给前向 typedef"必然
    // 让消费方撞 C2079; 而靠 vbp 的模块先后蒙过去不算解法 —— 这里不改变任何模块的顺序,
    // 每个头自己带够定义。
    // G1b: 本模块自有同名 Type 时一律注入**自己的**块 (字段名不会串类); 只有本模块
    // 没有该类型时才找 Public 定义注入。别处的模块私有 Type 不能跨模块可见, 不注入
    // (真跨模块用了会留下 C2079/未定义, 不拿别人的结构体蒙过去)。
    auto collectTokens = [](const std::string& s, const char* prefix, std::set<std::string>& out) {
        const size_t n = std::strlen(prefix);
        size_t p = 0;
        while ((p = s.find(prefix, p)) != std::string::npos) {
            size_t q = p + n, r = q;
            while (r < s.size()
                   && (std::isalnum((unsigned char)s[r]) || s[r] == '_')) r++;
            if (r > q) out.insert(s.substr(q, r - q));
            p = r;
        }
    };
    for (auto& art : artifacts) {
        std::string& hdr = art.header;
        const size_t incPos = hdr.find("#include \"vb6rtl.h\"");
        if (incPos == std::string::npos) continue;
        std::set<std::string> usedTypes;
        collectTokens(hdr, "vb6_type_", usedTypes);
        if (usedTypes.empty()) continue;
        const std::string curMod = lowerName(art.moduleName);
        std::set<std::string> emitted;
        std::set<std::string> emittedRaw;
        std::string block;
        // TypeLib record (如 D3DRECT) 的定义块：项目 UDT 字段按值引用它时，仅靠
        // projectUdtDefs/Public 表找不到（它来自 typelib，不在 VB Type 列表里），
        // 需要把后端为该 record 生成的定义块一并注入消费方 .h。
        std::function<void(const std::string&)> emitRaw = [&](const std::string& token) {
            const std::string rkey = lowerName("vb6_type_" + token);
            if (!emittedRaw.insert(rkey).second) return;
            auto rit = projectRawRecordDefs.find(rkey);
            if (rit == projectRawRecordDefs.end()) return;
            std::set<std::string> rdeps;
            collectTokens(rit->second, "vb6_type_", rdeps);
            for (const auto& rd : rdeps) {
                if (lowerName("vb6_type_" + rd) == rkey) continue;
                emitRaw(rd);
            }
            const std::string& rb = rit->second;
            const size_t nl = rb.find('\n');
            const std::string guardLine = rb.substr(0, nl == std::string::npos ? rb.size() : nl);
            if (hdr.find(guardLine) != std::string::npos) return;  // 本头已含
            block += rb;
        };
        // ownerMod: 该定义块所属模块 —— 依赖先在同一模块里找 (公共 Type 可以引用
        // 同模块的私有 Type), 找不到再退回 Public 表。
        std::function<void(const UdtRec&, const std::string&)> emitOne =
            [&](const UdtRec& rec, const std::string& ownerMod) {
            const std::string key = ownerMod + '\x1f' + lowerName(rec.typeName);
            if (!emitted.insert(key).second) return;
            std::set<std::string> deps;
            collectTokens(rec.block, "vb6_type_", deps);
            for (const auto& d : deps) {
                if (lowerName(d) == lowerName(rec.typeName)) continue;
                auto selfDep = projectUdtDefs.find(ownerMod + '\x1f' + lowerName(d));
                if (selfDep != projectUdtDefs.end()) {
                    emitOne(selfDep->second, ownerMod);
                    continue;
                }
                auto pubDep = projectPublicUdtDefs.find(lowerName(d));
                if (pubDep != projectPublicUdtDefs.end()) {
                    emitOne(pubDep->second, pubDep->second.moduleLower);
                    continue;
                }
                emitRaw(d);
            }
            block += rec.block;
        };
        for (const auto& t : usedTypes) {
            auto selfIt = projectUdtDefs.find(curMod + '\x1f' + lowerName(t));
            if (selfIt != projectUdtDefs.end()) {
                emitOne(selfIt->second, curMod);
                continue;
            }
            auto pubIt = projectPublicUdtDefs.find(lowerName(t));
            if (pubIt != projectPublicUdtDefs.end())
                emitOne(pubIt->second, pubIt->second.moduleLower);
            // 只有别模块的私有定义 → 不可见, 留前向 typedef (不静默换体)。
        }
        if (block.empty()) continue;
        // 定义块里可能提到别的类的指针 (`vb6_cls_Foo*`), 那些名字在消费方头里未必有
        // 前向 typedef —— 补上 (C11 允许同类型 typedef 重复声明, 已有的不会冲突).
        std::set<std::string> clsNames;
        collectTokens(block, "vb6_cls_", clsNames);
        std::string pre;
        for (const auto& c : clsNames) {
            pre += "typedef struct vb6_cls_" + c + " vb6_cls_" + c + ";\n";
        }
        // 账 §56.41 (FlexGridX86): **类型库接口**那一族 (`vb6_ComIface_*`) 也是同一件事 ——
        // UDT 字段可以声明成早期绑定的接口类型 (`OriginalIOleIPAO As IOleInPlaceActiveObject`
        // ⇒ C 侧 `vb6_ComIface_IOleInPlaceActiveObject*`)。那一族的前向 typedef 由**后端**
        // 发 (cgen_base_generate_epilogue.inc 的 P6.3 段), 但它插在 `#include "vb6rtl.h"`
        // **之后** —— 与这里注入 UDT 定义块的是**同一个位置**, 而注入发生在后端之后 ⇒
        // UDT 块落在那批 typedef **前面** ⇒ 字段类型名当未声明标识符 ⇒ cl C2061/C2143/C2059
        // (VTableHandle.h:26/27/28 × 9 个 TU; 实物 = tests\VBFlexGridDemo\Builds\VTableHandle.bas)。
        // 修法与 vb6_cls_ 同一件: 在注入块**前面**把那族前向 typedef 一并补上 (C11 允许
        // 同类型 typedef 重复声明 ⇒ 与后端那一批重发不冲突)。只影响「UDT 块里真的提到
        // vb6_ComIface_*」的那几张头, 别的头发码形状一字不动。
        std::set<std::string> comIfaceNames;
        collectTokens(block, "vb6_ComIface_", comIfaceNames);
        for (const auto& c : comIfaceNames) {
            pre += "typedef struct vb6_ComIface_" + c + " vb6_ComIface_" + c + ";\n";
        }
        // 账 #305 第354刀: 与 vb6_cls_ / vb6_ComIface_ **同一件事、同一站** —— UDT 字段
        // 可以声明成**新式接口视图** (`Private Type LVINSERTGROUPSORTED: pvData As ISubclass`
        // ⇒ C 侧 `vb6_ivref_ISubclass*`)。那一族的 ivref typedef 由后端 emitIfaceContractTypedefs
        // 发 (header_open:63), 但它落进模块 h_ 流、位置在本 UDT 注入块**之后** (真 ComCtlsDemo
        // ListView.h: UDT @160 vs ivref typedef @566) ⇒ 字段类型名当未声明标识符 ⇒ cl C2061
        // → 整 struct 崩 → 级联 C2079/C2037/C2065/C2223。修法照 §56.41: 在注入块前补 ivref 前向
        // typedef (C11 允许同类型 typedef 重声明 ⇒ 与后端那批不冲突)。只影响「UDT 块真提到
        // vb6_ivref_*」的那几张头, 别头发码形状一字不动。
        std::set<std::string> ivrefNames;
        collectTokens(block, "vb6_ivref_", ivrefNames);
        for (const auto& c : ivrefNames) {
            pre += "typedef struct vb6_ivref_" + c + " vb6_ivref_" + c + ";\n";
        }
        size_t insertAt = hdr.find('\n', incPos);
        if (insertAt == std::string::npos) insertAt = incPos + std::strlen("#include \"vb6rtl.h\"");
        else insertAt += 1;
        // TypeLib record C 定义由后端插在 include 行后；项目 UDT 定义（可能引用
        // record 字段类型，如 APIMSG.pt As APIPOINT）必须排在它后面。
        const std::string rawEndMarker = "/* VB6_RAW_RECORD_DEFS_END */";
        const size_t rawEndPos = hdr.find(rawEndMarker);
        if (rawEndPos != std::string::npos) {
            const size_t rawEndLine = hdr.find('\n', rawEndPos);
            if (rawEndLine != std::string::npos) insertAt = rawEndLine + 1;
        }
        hdr.insert(insertAt, pre + block);
    }

    // 阶段 2 落盘 + --emit-c 输出 (顺序与阶段 1 的模块序一致, 保证产物确定性)
    for (auto& art : artifacts) {
        std::string hPath = outputDir + "/" + art.baseName + ".h";
        {
            std::ofstream ofs = ofstreamUtf8(hPath, std::ios::out | std::ios::trunc);
            if (!ofs) {
                std::cerr << "C3: 无法写入文件: " << hPath << std::endl;
                return false;
            }
            ofs << art.header;
        }

        std::string cPath = outputDir + "/" + art.baseName + ".c";
        {
            std::ofstream ofs = ofstreamUtf8(cPath, std::ios::out | std::ios::trunc);
            if (!ofs) {
                std::cerr << "C3: 无法写入文件: " << cPath << std::endl;
                return false;
            }
            ofs << art.source;
        }
        c3PhaseMark("io " + art.baseName);    // ai/030 续: .h/.c 落盘计时

        if (options.verbose) {
            std::cout << "C3: 生成 " << hPath << " (" << art.header.size() << " bytes)" << std::endl;
            std::cout << "C3: 生成 " << cPath << " (" << art.source.size() << " bytes)" << std::endl;
        }

        // --emit-c 模式: 输出C代码后结束
        // 账 #267: 这份产物要和上面那两份 .h/.c **同一口径**（内部 UTF-8 原样），所以绕开 std::cout
        // 上那层「管道/文件就按控制台代码页转字节」的 streambuf —— 它是为给人看的诊断装的，
        // 用在产物上就变成「同一个问题两个答案，其中一个随机器变」：本机 936 交 GBK、CI 65001 交 UTF-8。
        // 先 flush 诊断，再直接 fwrite（stdout 是文本流，'\n' 照旧翻成 CRLF，与 ofstream 写的那两份一致）。
        if (options.emitC) {
            std::cout.flush();
            std::string dump = art.header;
            dump += "\n";
            dump += art.source;
            dump += "\n";
            writeStdoutRaw(dump);
            std::fflush(stdout);
        }
    }
