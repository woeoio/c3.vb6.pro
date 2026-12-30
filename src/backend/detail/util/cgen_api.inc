// cgen_api.inc - CCodeGen 的 public 接口段（类体片段）
// 由 src/backend/cgen.hpp 拆出（2026-09-17），在类体内被 #include，非独立头文件。
// 内容 = 原 cgen.hpp 第 77~275 行，逐行未改；`public:` 由伞头给出。

    CCodeGen(Diagnostics& diag, const SymbolTable& symTab,
             const TypeSystem& typeSys,
             const std::unordered_map<std::string, std::set<std::string>>* classVoidFieldMap = nullptr,
              const std::unordered_map<std::string, std::unordered_map<std::string, std::string>>* classTypedFieldMap = nullptr,
              const std::unordered_set<std::string>* variantReturnFuncs = nullptr,
              bool verbose = false);

    // 主入口: 生成C代码，返回是否成功
    // externalModules: 当前模块引用的外部模块基名列表 (用于生成 #include)。
    // 账 §B97: 类型是有序 vector —— 这份名单的**顺序**就是发码里 #include 段与入口点
    // init 调用段的行序，权威在 driver 那一头（modules_ 的下标序），后端只按它逐行发。
    // isDll: P6.6 ActiveX DLL模式, 生成COM服务端代码
    // dllProgId: P6.6 DLL的ProgID前缀
    // frmDesc: P7 窗体描述 (仅.frm有效, nullptr=非窗体模块)
    bool generate(Module& module, const std::string& baseName,
                  const std::vector<std::string>& externalModules = {},
                  bool isDll = false, const std::string& dllProgId = "",
                  const FrmFormDesc* frmDesc = nullptr);

    // 账 §56.52: 本模块真正引用到的外部模块(小写) —— 跨模块 include 瘦身的**唯一权威**,
    // 由发码器在发出外部引用那一刻登记 (见 cgen_state.inc 的 usedExternalModules_)。
    // 不用 AST 扫描 (扫描漏类型引用位点 ⇒ 会把还需要的头裁掉 ⇒ 编译断);
    // 发码文本反查只作**兜底** (记漏时多留一个头, 而不是少留一个)。

    // 账 §56.53: 本模块用哪一副前奏 (普通档 / 窗体档) —— PCH 分组的**唯一判据**。
    // isDesignerModule_ (.ctl/.pag 设计期模块) 是发码器内部状态, driver 拿不到也
    // 不该重判 —— driver 只**转述**这个结果去分两组, 再把组交给 msvc_driver 建两份
    // PCH (两份前奏内容不同, 混用会让 PCH 状态与 TU 自己解析出来的状态不同构)。
    bool usesFormPrelude() const { return isFormModule_ || isDesignerModule_; }

    // Fix 142: 设置 VBP 的 Startup= 启动对象 ("Sub Main" 或窗体模块名).
    // 多模块工程下仅该模块生成进程入口点 (WinMain/main), 其余模块不生成,
    // 否则每个窗体模块各出一个 WinMain → LNK2005.
    void setStartupObject(const std::string& s) { startupObject_ = s; }

    // ai/vb-asm-extension-spec: 目标架构 ("x64"/"x86") — Asm 块 v1 仅 x64 (x86 报 3030)
    void setTargetArch(const std::string& a) { targetArch_ = a; }
    // ai/vb-asm-extension-spec: 已收集的 Asm 过程 (函数体=单个 Asm 块),
    // driver 侧据此生成 .asm 并调 ml64 → obj → 链接 (见 driver_link.cpp)
    const std::vector<AsmProcInfo>& asmProcs() const { return asmProcs_; }

    // Fix 086: 设置工程内全部窗体模块名集合(小写), 由driver预扫描提供.
    // 跨模块窗体默认实例引用 (cLogs 里 FLogs.Visible / Unload FLogs) 需要知道
    // FLogs 是窗体, 才能生成 vb6_form_hwnd_FLogs() 访问器调用而非裸标识符.
    void setFormModuleNames(const std::unordered_set<std::string>& names) { knownFormModuleNames_ = names; }
    // 账 #b848: 已加载 typelib 库名/模块名 (小写), driver 下发, 供成员访问识别 `Lib.Member`。
    void setTypelibLibNames(const std::unordered_set<std::string>& names) { knownTypelibLibNames_ = names; }
    // 账 #b851 (KafraDesk 簇 D/A3): 登记 typelib [dllimport] 函数的 DI 桩 extern 原型。
    //   调用点 (ident Declare 分支 / m22 库限定分支) 发 vb6_di_<entry> 前调用; 同一目标
    //   只收一份, epilogue 注入模块头 (见 cgen_base_generate_epilogue.inc)。
    void ensureTypelibDiProto(const Symbol& sym) {
        if (sym.typelibDiTarget.empty() || sym.typelibDiProto.empty()) return;
        typelibDiProtos_.emplace(sym.typelibDiTarget, sym.typelibDiProto);
    }
    // 账 §56.48: 工程内**用户控件 (.ctl) 模块名**（小写）—— 发码侧那一问
    // 「这个 WithEvents 的源类是不是 UC」的唯一来源 (UC 那一路的汇不接上线:
    // 那一路的包装器按值、处理器按地址, 本来就对不上, 接上线 = 把不一致接活)。
    void setControlModuleNames(const std::unordered_set<std::string>& names) { knownControlModuleNames_ = names; }
    // b820: 跨模块 Declare 的 ANSI 编组名集 (非-wide) —— driver 预扫全部模块下发。
    // knownDeclareAnsi_ 原本只在「声明所在模块」发码时填, 跨模块调用 (libxl 声明在
    // xlDeclaration.bas、调用在 Form1.frm) 查不到 → isDeclareAnsiCall=false → ByVal String
    // 裸传 BSTR 给 ANSI DLL 函数 → 存盘失败/表名乱码。这里 merge 并集补上。
    void setDeclareAnsiNames(const std::unordered_set<std::string>& names) {
        for (const auto& n : names) knownDeclareAnsi_.insert(n);
    }
    // 链接期收口: driver 装「<链接库名>.lib 在链接搜索路径上找得到吗」—— 动态 Declare 发不发
    // `#pragma comment(lib, ...)` 问它 (cgen_decl_api.cpp)。空/不装 ⇒ 不探测, 照发 (旧行为);
    // --emit-c 不装: 发码不依赖 MSVC 环境, 形状与基线全同。
    static void setImportLibProbe(std::function<bool(const std::string&)> probe);
    // b861: 在模块发码循环之前按全工程声明预登记别名路 DI 目标，消除模块顺序依赖
    // (调用模块排在声明模块之前时，跨模块调用点不再退裸 VB 名被 SDK A/W 宏抢占)。
    static void preRegisterDeclareAliasTargets(const std::vector<const DeclareDecl*>& decls);
    // Fix 086: 各模块 Public 常量表 (小写模块名 → 小写常量名 → 整数值).
    // 本地同名过程符号会阻止跨模块常量注入 (如 cSerialPort.Sub SetDTR 与
    // modSerialPortAPI.Const SETDTR), 此表兜底内联数值.
    void setModulePublicConsts(const std::unordered_map<std::string,
        std::unordered_map<std::string, long long>>* consts) { modulePublicConsts_ = consts; }

    // Fix 093b: 跨模块同名模块级变量集合 (小写名), 由 driver 预扫描提供.
    // 两个不同模块各自声明同名模块级变量时 (如 Tools.bas 与 mDelay.bas 都有
    // Public Delay As New cDelay; FToastDrawer/FToastCenter 都有 Dim m_Theme /
    // PosVal / m_ParentToast ...), C 语言下会生成同名全局符号 → LNK2005.
    // 命中的名字改为 static 内部链接: VB6 语义下模块内引用绑定本模块副本,
    // 跨模块引用必须写 "模块名.变量名" (不会与裸名撞), 故 static 不改变行为.
    void setStaticModuleVarNames(const std::unordered_set<std::string>* names) {
        staticModuleVarNames_ = names;
    }
    // 名字(大小写不敏感)是否命中"跨模块同名模块级变量"
    bool isStaticForcedVarName(const std::string& vb6Name) const {
        if (!staticModuleVarNames_) return false;
        std::string lower;
        lower.reserve(vb6Name.size());
        for (char ch : vb6Name) {
            lower += (ch >= 'A' && ch <= 'Z') ? (char)(ch - 'A' + 'a') : ch;
        }
        return staticModuleVarNames_->count(lower) != 0;
    }
    // 模块级变量: Public 且撞名 → 强制 static (内部链接)
    bool isPublicModuleDecl(const VariableDecl& n) const {
        if (n.access != AccessLevel::Public) return false;
        return !isStaticForcedVarName(n.name);
    }
    // 模块级常量: 生成 #define 宏, 不产生符号, 不受撞名影响
    bool isPublicModuleDecl(const ConstDecl& n) const {
        return n.access == AccessLevel::Public;
    }

    // 富贵竹 FIX-004 (账 #610 第340刀): 跨模块同名模块级变量集合 (小写名, **不分 access**),
    // 由 driver 预扫描提供 (driver_codegen_dup_module_vars.inc 的 allVarOwners ≥2 张表)。
    // 模块级非 Public 副本命中时: 定义改用影子名 vb6_shadow_<名>__<模块>, 并补
    //   #define <名> vb6_shadow_<名>__<模块>
    // 把本模块过程体/With/ReDim/moduleInit 里的全部裸名引用经宏换绑到自家副本 ——
    // 即 VB6「模块内 Dim 遮蔽全局」语义; 真 Public 全局符号照常 extern, 供未遮蔽的
    // 模块裸名引用。没有影子宏时, 本 TU 一旦 include 进声明方的 extern, 自家 static
    // 定义就是 C2370/C2369 链接性冲突。
    void setShadowModuleVarNames(const std::unordered_set<std::string>* names) {
        shadowModuleVarNames_ = names;
    }
    // 名字(大小写不敏感)是否命中影子名集合
    bool isShadowForcedVarName(const std::string& vb6Name) const {
        if (!shadowModuleVarNames_) return false;
        return shadowModuleVarNames_->count(Symbol::toLower(vb6Name)) != 0;
    }
    // 影子 C 名: vb6_shadow_<VB6名>__<模块名> (两段都过 cIdent, 模块名带 __ 分隔)
    std::string shadowCNameFor(const std::string& vb6Name) const {
        return "vb6_shadow_" + cIdent(vb6Name) + "__" + cIdent(moduleName_);
    }
    // Project UDT member names (lowercase): never shadow-macro these (would rewrite .Field too).
    void setUdtFieldNames(const std::unordered_set<std::string>* names) { udtFieldNamesLower_ = names; }
    const std::unordered_set<std::string>* udtFieldNamesLower_ = nullptr;
    // 模块级非 Public 副本命中影子集合 → 定义前补一条 #define 宏。放在定义之前,
    // 定义行自身与之后本 TU 的全部裸名引用 (过程体/With/ReDim/moduleInit) 都经宏
    // 换绑到影子名 —— 不必逐发射点改写。真 Public (含被 093b 强制 static 的那份)
    // 不补: 前者要保持 extern 供跨模块裸名引用, 后者两份都无 extern、互不相撞。
    void emitShadowMacroIfAny(const VariableDecl& n) {
        if (trackOnly_) return;
        if (n.access == AccessLevel::Public) return;
        if (!isShadowForcedVarName(n.name)) return;
        // A UDT field access (`.Status`, `.TTL`) uses the same preprocessor token:
        // `#define Status ...` also rewrites `p->Status` to a non-member. Keep the
        // plain name for project UDT field names (field namespace is separate in C).
        if (udtFieldNamesLower_ && udtFieldNamesLower_->count(Symbol::toLower(n.name))) return;
        c_.emitLine("#define " + cIdent(n.name) + " " + shadowCNameFor(n.name));
    }

    // P6.6: 单独生成ActiveX DLL入口文件 (dll_entry.c)
    // 当DLL工程只有类模块(无标准模块)时, 由Driver调用此方法生成DLL导出代码
    // progId: DLL的ProgID前缀
    // ExeComBridge 01: includeDllExports=false 时只生成 coclass 表 (EXE 工程的
    //   com_entry.c), 跳过 DllGetClassObject/DllMain 等 DLL 导出段.
    // 返回: 生成的dll_entry.c文件内容
    std::string generateDllEntry(const std::string& progId,
                                  const std::vector<SymbolTable*>& allSymTabs = {},
                                  bool includeDllExports = true,
                                  // 第414格: ActiveX EXE —— 生成 com_entry.c 时额外发一枚
                                  // `main` (vb6_ComExeMain); 普通 EXE/DLL 传 false 时逐字节不变。
                                  bool exeServerEntry = false);

    // 获取生成的代码
    const std::string& headerCode() const { return header_; }
    const std::string& sourceCode() const { return source_; }

    // 账 §G1 / §G1b: UDT 定义块的内存形状 (由 driver 汇总后注入各 .h 顶部)。
    // G1b: 带上模块与可见性 —— 同名但不同模块的模块私有 Type 是**不同的类型**。
    struct UdtDefRecord {
        std::string moduleLower;   // 定义模块 (lower)
        std::string typeName;      // C 标识符 (cIdent 之后)
        bool isPrivate = false;    // Private Type / 类、窗体模块内的 Type
        std::string block;         // 完整定义块 (含 #ifndef 守卫)
    };
    // 账 §G1 / §G1b: 本模块生成过的 UDT 定义块 (模块 + 类型名 + 可见性 + 原样文本).
    // driver 汇总成全工程表后注入各 .h 顶部, 让"头里按值用到 UDT"不再依赖模块先后;
    // 同名类型按模块区分, 跨模块只注入 Public Type。
    const std::vector<UdtDefRecord>& udtDefs() const { return udtDefs_; }

    // 类型库 record 的 C 定义 (键 `vb6_type_X`, 值完整 `#ifndef` 守卫块；顺序已按嵌套依赖排好)。
    const std::unordered_map<std::string, std::string>& rawRecordDefs() const {
        return usedRawRecordDefs_;
    }
    const std::vector<std::string>& rawRecordDefOrder() const {
        return usedRawRecordDefOrder_;
    }

    // --- 声明 ---
    void visit(SubDecl& node) override;
    void visit(FunctionDecl& node) override;
    void visit(PropertyDecl& node) override;
    void visit(TypeDecl& node) override;
    void visit(TypeMember& node) override;
    void visit(EnumDecl& node) override;
    void visit(EnumMember& node) override;
    void visit(DeclareDecl& node) override;
    void visit(EventDecl& node) override;
    void visit(ConstDecl& node) override;
    void visit(VariableDecl& node) override;
    void visit(ParameterDecl& node) override;

    // --- 语句 ---
    void visit(Block& node) override;
    void visit(AssignmentStmt& node) override;
    void visit(SetStmt& node) override;
    void visit(LetStmt& node) override;
    void visit(IfStmt& node) override;
    void visit(ElseIfClause& node) override;
    void visit(ForStmt& node) override;
    void visit(ForEachStmt& node) override;
    void visit(DoLoopStmt& node) override;
    void visit(WhileWendStmt& node) override;
    void visit(SelectCaseStmt& node) override;
    void visit(CaseClause& node) override;
    void visit(WithStmt& node) override;
    void visit(GoToStmt& node) override;
    void visit(GoSubStmt& node) override;
    void visit(OnGoSubStmt& node) override;  // P17.4
    void visit(OnGoToStmt& node) override;  // P18-A
    void visit(MidStmt& node) override;  // P18-A
    void visit(OnErrorStmt& node) override;
    void visit(ResumeStmt& node) override;
    // §11.249: Resume 的「无未结异常 ⇒ 报 20」门口（声明与 cgen_jumps.cpp 里的定义配对）
    void emitResumeNoErrorGate249();
    void visit(ErrorStmt& node) override;
    void visit(ExitStmt& node) override;
    void visit(CallStmt& node) override;
    void visit(ReDimStmt& node) override;
    void visit(EraseStmt& node) override;
    // Fix 084y-5: ReDim/Erase 目标的 C 标识符解析 — 处理成员访问形态
    // (.Field With块成员 → _vb6_with_N->Field; obj.Field UDT成员 →
    // (*obj).Field 或 obj.Field), 避免 cIdent 把 '.' 替换成 '_' 生成
    // 未声明的单标识符 (uOutput.Buffer → uOutput_Buffer → C2065)
    std::string resolveArrayTargetIdent(const std::string& varName);
    // Fix 180: ReDim/Erase 的"owner 不带下标的点号链"目标 (h1.Items) 的元素 UDT C 类型。
    // 入参是小写后的 node.varName; 解析不到返回空串, 由调用方保持原有 Variant 回落。
    std::string resolveUdtMemberArrayCType(const std::string& lowerVar) const;
    // Fix 084aa: 判断标识符是否引用 String 类型常量 (#define 宏, 不可取址)
    bool isStringConstIdent(const std::string& name) const;
    // Fix 084aa: 查找常量符号 (Constant kind), 无则返回 nullptr
    Symbol* lookupConstSym(const std::string& name) const;
    // Fix 084aa: 判断标识符是否引用任何类型的常量 (#define 宏)
    bool isConstIdent(const std::string& name) const;
    // Fix 084aa: 获取常量标识符的 VB6 类型
    Vb6Type constIdentType(const std::string& name) const;
    // Fix 084aa: 常量宏作为 ByRef 实参 → 生成可寻址复合字面量包装
    std::string wrapConstArgForByRef(const std::string& argVal, Vb6Type paramVb6Type) const;
    // Fix 189: 当前函数的 ByRef 具体类型形参作为 ByRef Variant 实参 → 字段式 VARIANT 包装
    std::string wrapByRefVariantParamArg(const std::string& paramName, Vb6Type curParamType) const;
    // 账 #608: Print # 与 Write # 那句「这枚实参是不是已经是一枚 BSTR」收成一位主人
    // (原先两条语句各抄一份名单+闸门，两份都只问**局部**那张表)。
    bool fileOutArgIsBstr(const std::string& expr, Expr& argNode) const;
    // 账 #305 第331刀: 上面那道闸 + 非 BSTR 那半的取值出口，合起来是「实参形状」这一问的主人。
    std::string fileOutArgBstrExpr(const std::string& expr, Expr& argNode);
    void visit(OpenStmt& node) override;
    void visit(CloseStmt& node) override;
    void visit(PrintStmt& node) override;
    void visit(WriteStmt& node) override;
    void visit(LineInputStmt& node) override;
    void visit(InputStmt& node) override;
    void visit(GetStmt& node) override;
    void visit(PutStmt& node) override;
    void visit(SeekStmt& node) override;
    void visit(LockStmt& node) override;
    void visit(UnlockStmt& node) override;
    void visit(ResetStmt& node) override;
    void visit(WidthStmt& node) override;
    void visit(KillStmt& node) override;
    void visit(NameStmt& node) override;
    void visit(MkDirStmt& node) override;
    void visit(RmDirStmt& node) override;
    void visit(ChDirStmt& node) override;
    void visit(ChDriveStmt& node) override;
    void visit(FileCopyStmt& node) override;
    void visit(LabelStmt& node) override;
    void visit(OptionStmt& node) override;
    void visit(LocalDeclStmt& node) override;
    // Fix 086: LocalDeclStmt 的实际声明发射代码 (visit 判重后调用; 提升阶段也直接调用)
    void emitLocalDeclCode(LocalDeclStmt& node);
    void visit(RaiseEventStmt& node) override;
    void visit(BeepStmt& node) override;
    void visit(DoEventsStmt& node) override;

    // --- 表达式 (返回C表达式字符串) ---
    void visit(BinaryExpr& node) override;
    void visit(UnaryExpr& node) override;
    void visit(LiteralExpr& node) override;
    void visit(IdentifierExpr& node) override;
    void visit(MemberAccessExpr& node) override;
    void visit(DictionaryAccessExpr& node) override;
    void visit(IndexOrCallExpr& node) override;
    void visit(NewExpr& node) override;
    void visit(TypeOfExpr& node) override;
    void visit(AddressOfExpr& node) override;
    void visit(MeExpr& node) override;
    void visit(WithMemberExpr& node) override;

    // --- 类型引用 ---
    void visit(SimpleTypeRef& node) override;
    void visit(ArrayTypeRef& node) override;
    void visit(FixedStringTypeRef& node) override;

    // --- 模块 ---
    void visit(Module& node) override;

    // 限定类型名符号查找: "Scripting.Dictionary" → 先查全名，失败则查短名 "Dictionary"
    Symbol* lookupModuleDotted(const std::string& name) const {
        auto* sym = symTab_.lookupModule(name);
        if (!sym) {
            size_t dot = name.find('.');
            if (dot != std::string::npos) {
                sym = symTab_.lookupModule(name.substr(dot + 1));
            }
        }
        return sym;
    }
    // 第403格: 限定名 (`Scripting.Dictionary`) 解析 —— 短名被本工程同名类遮蔽时，
    // 限定名在 VB6 里仍指向类型库；裸名 `Dictionary` 仍保持“工程类优先”。
    // 只用于**类型名**解析（声明类型 / New）；过程名等不走这里。
    Symbol* lookupTypeQualified(const std::string& name) const {
        auto* sym = lookupModuleDotted(name);
        size_t dot = name.find('.');
        if (dot != std::string::npos && sym && sym->kind == SymbolKind::Class) {
            const Scope* sh = symTab_.sharedScope();
            if (auto* ext = sh ? sh->peek(Symbol::toLower(name.substr(dot + 1))) : nullptr) {
                if (ext->kind == SymbolKind::ComClass ||
                    ext->kind == SymbolKind::ComInterface) {
                    return ext;
                }
            }
        }
        return sym;
    }
    Symbol* lookupDotted(const std::string& name) const {
        auto* sym = symTab_.lookup(name);
        if (!sym) {
            size_t dot = name.find('.');
            if (dot != std::string::npos) {
                sym = symTab_.lookup(name.substr(dot + 1));
            }
        }
        return sym;
    }
    // `.frm` 控件类型名 (`Begin <库>.<CoClass>`) → 类型库 CoClass 符号.
    // 裸名可能被**工程内同名 Public 成员**遮蔽: 跨模块注入会把它变成外部符号, 于是
    // `lookupDotted("XtremeCalendarControl.CalendarControl")` 的第二跳拿到的是
    // frmTimeZone 的 `Property Get CalendarControl` 而不是 coclass —— 真 OCX 控件
    // 既不被创建 (vb6_hwnd_<名> 恒 NULL), 成员也认不出是方法 (误发"取属性 + Item" ⇒
    // 运行期 449). `.frm` 里这个位置永远是类型库 CoClass, 所以共享类型库层优先.
    Symbol* lookupControlComClass(const std::string& typeName) const {
        size_t dot = typeName.find('.');
        std::string shortName = (dot == std::string::npos)
            ? typeName : typeName.substr(dot + 1);
        if (const Scope* sh = symTab_.sharedScope()) {
            Symbol* s = sh->peek(Symbol::toLower(shortName));
            if (s && s->kind == SymbolKind::ComClass) return s;
        }
        Symbol* s = lookupDotted(typeName);
        return (s && s->kind == SymbolKind::ComClass) ? s : nullptr;
    }

    // P6.4+: 接口 → 唯一实现类名 映射 (小写接口名 → 实现类规范名), 由 driver 预扫描提供.
    void setInterfaceImplementers(const std::map<std::string, std::string>* m) {
        interfaceImplementers_ = m;
    }
    // Interface 契约 (tB, ai/022 B04): stage 2.7 建好的工程级只读登记表, 发码期取槽表.
    void setInterfaceRegistry(const IfaceRegistry* reg) { ivreg_ = reg; }
    // 委托式实现 (tB, ai/022 B10): stage 2.7 Pass D 的裁决表, 发码期据此把无自家实现的
    // 槽转调持有对象的同名槽.
    void setViaRegistry(const ViaRegistry* reg) { ivviareg_ = reg; }
    // 类继承 (tB, ai/022 B07b): stage 2.8 链登记表, 发码期取继承字段与转发桩清单.
    void setClassChainRegistry(const ClassChainRegistry* reg) { clsreg_ = reg; }
    // 工程级类名表 (小写类名 → 原大小写类名), driver 侧 runCodeGeneration 建.
    //
    // 为什么不能只靠本模块符号表判"X 是工程类": 每模块一张 SymbolTable, 同名成员
    // (字段自身 Variable / 同名 Sub / 同名 PropertyGet) 会遮蔽跨模块类名. vbeclipse:
    //   ucSplitBar.ctl `Private WithEvents SplitBar As SplitBar` → 类型名被字段自身占位;
    //   ucCaption.ctl `Private WithEvents m_PopupMenu As PopupMenu` → 被同名 Sub 占位.
    // (也不能用 ClassChainRegistry: 工程无 Inherits 时 driver_classchain.cpp:355 的
    //  D24 护栏让整表早退为空.)
    void setProjectClassNames(const std::unordered_map<std::string, std::string>* m) {
        projClassNames_ = m;
    }
    // 该名字是不是工程类 (空串 = 不是)
    std::string projectClassNameOf(const std::string& name) const {
        if (!projClassNames_ || name.empty()) return std::string();
        auto it = projClassNames_->find(Symbol::toLower(name));
        return it == projClassNames_->end() ? std::string() : it->second;
    }
    // 账 #611: 工程类 (.cls) 默认成员表, driver 侧从 `Attribute <M>.VB_UserMemId = 0`
    // 扫出 (小写类名 → 成员原名)。工程类的 `obj(args)` 要按 `obj.<M>(args)` 发码。
    void setClassDefaultMembers(const std::unordered_map<std::string, std::string>* m) {
        classDefaultMembers_ = m;
    }
    // §11.285 续: 「默认成员带必填参数」的类/接口名单（小写名）。
    void setClassDefaultMemberNeedsArgs(const std::unordered_set<std::string>* s) {
        classDefaultMemberNeedsArgs_ = s;
    }
    // 变量是不是「有默认成员的工程类实例」; 是则返回默认成员原名, 否则空串。
    // 只认 knownClassVars_ (Dim x As <工程类>)、knownIfaceVars_ 与 knownIvrefVars_
    // （接口视图）—— 真机 P347 I01 证明接口自己的 VB_UserMemId=0 同样参与 `f(args)` 解析。
    std::string classDefaultMemberOf(const std::string& varLower) const {
        if (!classDefaultMembers_ || varLower.empty()) return std::string();
        std::string clsName;
        auto itCls = knownClassVars_.find(varLower);
        if (itCls != knownClassVars_.end()) {
            clsName = itCls->second;
        } else {
            auto itIface = knownIfaceVars_.find(varLower);
            if (itIface != knownIfaceVars_.end()) {
                clsName = itIface->second;
            } else {
                auto itIv = knownIvrefVars_.find(varLower);
                if (itIv == knownIvrefVars_.end()) return std::string();
                clsName = itIv->second;
            }
        }
        auto it = classDefaultMembers_->find(Symbol::toLower(clsName));
        return it == classDefaultMembers_->end() ? std::string() : it->second;
    }
    // §11.285 续: 该变量的默认成员是不是**带必填参数**（裸读 `v = obj` ⇒ 449）。
    bool defaultMemberNeedsArgsOf(const std::string& varLower) const {
        if (!classDefaultMemberNeedsArgs_ || varLower.empty()) return false;
        std::string clsName;
        auto itCls = knownClassVars_.find(varLower);
        if (itCls != knownClassVars_.end()) {
            clsName = itCls->second;
        } else {
            auto itIface = knownIfaceVars_.find(varLower);
            if (itIface != knownIfaceVars_.end()) {
                clsName = itIface->second;
            } else {
                auto itIv = knownIvrefVars_.find(varLower);
                if (itIv == knownIvrefVars_.end()) return false;
                clsName = itIv->second;
            }
        }
        return classDefaultMemberNeedsArgs_->count(Symbol::toLower(clsName)) > 0;
    }
    // 账 #305 第320刀 (账 #592): 工程标题（.vbp 的 Title，空则 Name），driver 在模块循环前
    // 算好注入。入口点把它播种给 RTL 的 `vb6_SetAppTitle` —— App.Title 与 MsgBox 默认题头
    // 都只问那一格（见 vb6rtl_system.c 的所有权注释）。
    void setProjectTitle(std::string t) { projectTitle_ = std::move(t); }
    // §11.217: Err.Source 的种子（.vbp 的 Name=）。与 setProjectTitle 同一个入口模板里播种。
    void setProjectName(std::string n) { projectName_ = std::move(n); }
    // 第387格: .vbp 的 MajorVer/MinorVer/RevisionVer —— 入口点播种给 RTL（App.Major 族与
    // `Set x = App` 后的晚绑定读取都问那一格）。缺省 1.0.0 = VB6 默认。
    void setProjectAppVersion(int major, int minor, int revision) {
        appMajor_ = major; appMinor_ = minor; appRevision_ = revision;
    }
    // 第387格: .vbp 的 Version* 信息族（App.CompanyName/ProductName/FileDescription/
    // LegalCopyright/LegalTrademarks/Comments）。空串不播种。
    void setProjectAppInfo(std::string company, std::string product, std::string fileDesc,
                           std::string copyright, std::string trademarks, std::string comments) {
        appCompany_ = std::move(company);
        appProduct_ = std::move(product);
        appFileDesc_ = std::move(fileDesc);
        appCopyright_ = std::move(copyright);
        appTrademarks_ = std::move(trademarks);
        appComments_ = std::move(comments);
    }
    void setProjectHelpFile(std::string hf) { appHelpFile_ = std::move(hf); }
    // 账 #305 §B187 第二腿: 注入"在运行期 coclass 描述表里占一行"的类名名单 (小写)。
    void setProjectCoclassNames(const std::unordered_set<std::string>* s) {
        projCoclassNames_ = s;
    }
    // 「vb6_FindCoClassDesc("<类名>") 查不查得中」—— 这一问的**唯一**出口。
    // 名单由 driver 用 Symbol::isCoClassTableEntry() 扫全部模块符号表建 (与建表那侧同一
    // 判据、同一输入), 所以这里答"有"就是运行期真有。查不到的类**不许**装箱: 装箱出
    // NULL 包装器 = 槽里一枚 Nothing, 比裸指针更坏 (§B216 第一百一十九刀量完照旧作数,
    // 那一刀的归一把行内 New 那一臂也拉到这一问上来, 表外那一档两臂同答"原样")。
    bool classHasCoClassDesc(const std::string& className) const {
        return projCoclassNames_ && !className.empty()
            && projCoclassNames_->count(Symbol::toLower(className)) > 0;
    }
    // 账 #305 §B189 第二档: 注入「本工程里被谁 Implements 过」的名单 (小写)。
    void setProjectImplementedNames(const std::unordered_set<std::string>* s) {
        projImplementedNames_ = s;
    }
    // 「这个名字在本工程里被当接口用过没有」—— 这一问的**唯一**出口。
    // 只要有任何一枚类 Implements 它，按声明档答 TypeName 就是错的 (VB6 答实体的真身类名)，
    // 那一族一律不折，留在原来问运行期的那一路。
    bool classUsedAsInterface(const std::string& className) const {
        return projImplementedNames_ && !className.empty()
            && projImplementedNames_->count(Symbol::toLower(className)) > 0;
    }

    // ---- 账 #305 §B187 装箱腿的"读者那一问" ------------------------------------
    // 「这枚 C 表达式现在装的是不是一枚 vb6_ComObject 包装器」—— 判据只问
    // wrappedComVars_ 那一张登记表 那一站按「最后一次 Set 交的是不是包装器」登记 / 注销，站点不许各自抄。
    // 三处读者都问它:
    //   ① Fix 179b  `Set <typed 字段> = <装箱变量>` → 解包回裸实例 (原来就在问)
    //   ② deliverToClassSlot  装箱变量交给**类形参槽**
    //   ③ BinaryOp::Is  同一性比较 (Is 落的是 C `==`，两侧得同一档才答对)
    // 只认**裸变量名 / me-> 字段**两形: 登记表跟的是变量，不是值；表达式 (调用结果、
    // 取址、数组元素) 一律答"不是" —— 宁可少解包，也不要解错。
    bool varHoldsComWrapper(const std::string& cExpr) const {
        std::string nm = cExpr;
        if (nm.rfind("me->", 0) == 0) nm = nm.substr(4);
        if (nm.empty()) return false;
        for (unsigned char ch : nm) {
            const bool alnum = (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z')
                || (ch >= '0' && ch <= '9');
            if (!alnum && ch != '_' && ch != '.') return false;
        }
        return wrappedComVars_.count(Symbol::toLower(nm)) > 0;
    }
    // 剥回裸实例 (RTL: vb6_ComObject_GetInstance 认 g_ComObjectVtable，其余交回 NULL)。
    std::string unwrapComVarExpr(const std::string& cExpr) const {
        return "vb6_ComObject_GetInstance((void*)" + cExpr + ")";
    }
    // 账 #305 §B168/§B169: 工程级「类 → (标量数据字段 → 声明档)」表 (driver 预扫描).
    void setClassFieldKindMap(const std::unordered_map<std::string, std::unordered_map<std::string, Vb6Type>>* m) {
        classFieldKindMap_ = m;
    }
    // WithEvents 字段跨对象 Set 接线表 (driver 同一趟预扫描).
    void setClassWithEventsFieldMap(const ClassWithEventsFieldMap* m) {
        classWithEventsFieldMap_ = m;
    }
    // 第392格: 「类 → As New 字段 → 目标类名」表 —— 与上面那张同形、同一个建表趟。
    void setClassNewFieldMap(const std::unordered_map<std::string, std::unordered_map<std::string, std::string>>* m) {
        classNewFieldMap_ = m;
    }
    // 第398格: 「类 → 外部 COM 类 As New 字段 → COM 类型名」表 (同一趟扫描)。
    void setClassComNewFieldMap(const std::unordered_map<std::string, std::unordered_map<std::string, std::string>>* m) {
        classComNewFieldMap_ = m;
    }
    // 账 #476 §B190: 「类 → 动态数组成员 → 声明语法」表 (driver 同一次扫描另运一份)。
    // ⚠ 与上面那张表的分工: 那张刻意**不收数组字段** (数组元素的赋值是另一格账), 而
    // `clsreg_` 在无继承的工程里根本不建表 ⇒ 类字段那一腿只有这一份来源。
    // 本表只运语法 (`As <T>` 的 AST + 秩); 档位到 C 元素类型的映射在那一枚出口里做。
    void setClassMemberArrayMap(const ClassMemberArrayMap* m) {
        classMemberArrayMap_ = m;
    }
    // 「类 <className> 的字段 <memberName> 是哪一档」—— 这一问的**唯一**出口。
    // 交回 Vb6Type::Unknown = 表里没有这个名字 (不是标量数据字段, 或整个类不认识),
    // 调用点因此**不许**把它当成"那就是字段" —— 数组/定长串/对象字段/UDT 都走这里交回 Unknown。
    // 字段名两种拼法 (原名 / m_ 前缀) 都在表里, 与 classVoidFieldMap_ 的查法一致.
    Vb6Type classFieldKind(const std::string& className,
                           const std::string& memberName) const {
        if (!classFieldKindMap_ || className.empty() || memberName.empty()) {
            return Vb6Type::Unknown;
        }
        auto it = classFieldKindMap_->find(Symbol::toLower(className));
        if (it == classFieldKindMap_->end()) return Vb6Type::Unknown;
        const std::string mem = Symbol::toLower(memberName);
        auto f = it->second.find(mem);
        if (f == it->second.end()) f = it->second.find("m_" + mem);
        return f == it->second.end() ? Vb6Type::Unknown : f->second;
    }
    // 「类 <className> 的 As New 字段 <memberName> 的目标工程类名」—— 第392格。
    // 交回空串 = 表里没有这个名字（不是 `Public x As New <工程类>`，或目标不是工程类）。
    // 与 classFieldKind 同一把尺子：原名 / m_ 前缀两种拼法都查。
    std::string classFieldNewTarget(const std::string& className,
                                    const std::string& memberName) const {
        if (!classNewFieldMap_ || className.empty() || memberName.empty()) {
            return std::string();
        }
        auto it = classNewFieldMap_->find(Symbol::toLower(className));
        if (it == classNewFieldMap_->end()) return std::string();
        const std::string mem = Symbol::toLower(memberName);
        auto f = it->second.find(mem);
        if (f == it->second.end()) f = it->second.find("m_" + mem);
        return f == it->second.end() ? std::string() : f->second;
    }
    // 第398格: 「类 <className> 的外部 COM As New 字段 <memberName> 的 COM 类型名」——
    // 交回空串 = 表里没有这个名字（不是 `As New <外部 COM 类>` 字段）。
    std::string classComNewFieldTarget(const std::string& className,
                                       const std::string& memberName) const {
        if (!classComNewFieldMap_ || className.empty() || memberName.empty()) {
            return std::string();
        }
        auto it = classComNewFieldMap_->find(Symbol::toLower(className));
        if (it == classComNewFieldMap_->end()) return std::string();
        const std::string mem = Symbol::toLower(memberName);
        auto f = it->second.find(mem);
        if (f == it->second.end()) f = it->second.find("m_" + mem);
        return f == it->second.end() ? std::string() : f->second;
    }
    // 三个投影都问上面那一处, 站点不许各自抄 find (§B168 装箱那一档 / §B169 深拷贝那一档 /
    // §B169 With 站那一站的"是数据字段"那一问)。
    bool classFieldIsVariantSlot(const std::string& className,
                                 const std::string& memberName) const {
        return classFieldKind(className, memberName) == Vb6Type::Variant;
    }
    bool classFieldIsBstrSlot(const std::string& className,
                              const std::string& memberName) const {
        return classFieldKind(className, memberName) == Vb6Type::String;
    }
    bool classFieldIsScalarData(const std::string& className,
                                const std::string& memberName) const {
        const Vb6Type t = classFieldKind(className, memberName);
        return t != Vb6Type::Unknown && t != Vb6Type::Variant && t != Vb6Type::String;
    }
    // CoClass 身份出口 (tB, ai/022 B13b): 只喂 generateDllEntry。EXE 的 com_entry.c 本批
    // **不接线** —— 它今天整个跑在 legacy mint 上，接上就是把改码前编得过的存量工程换掉。
    void setCoClassIdentityRegistry(const std::unordered_map<std::string, CoClassIdentity>* reg) {
        ccreg_ = reg;
    }
    // 接口 IID 唯一出口 (ai/022 B13c): 同上，只读注入
    void setInterfaceIidMap(const std::unordered_map<std::string, std::string>* map) {
        iidreg_ = map;
    }
    // 账 #305 第50刀 (blade-450, typelib-sink 桥 B): typelib 纯 vtable 接口只读表, 只喂
    //   发码层专用薄 vtable 发射器 (不进 ivreg_/语义校验)。空指针 = 无 sink, 零 emit 变更。
    void setTypelibSinks(const TypelibSinkMap* map) { typelibSinks_ = map; }
    void setRawVtableAbis(const RawVtableAbiMap* abis, const RawRecordMap* records) {
        rawVtableAbis_ = abis;
        rawVtableRecords_ = records;
    }
    // 方案2 路1: 有 typelib sink 的类名集合 (ByRef 类实例→sink 形参那一闸)。
    void setTypelibSinkClasses(const std::unordered_set<std::string>* s) { tvSinkClasses_ = s; }
    // 查询接口唯一实现类名 (空串 = 无映射/多实现类, 不可用)
    std::string singleImplementationClass(const std::string& ifaceName) const {
        if (!interfaceImplementers_) return "";
        std::string lower = ifaceName;
        for (auto& ch : lower) {
            if (ch >= 'A' && ch <= 'Z') ch = (char)(ch - 'A' + 'a');
        }
        auto it = interfaceImplementers_->find(lower);
        if (it == interfaceImplementers_->end()) return "";
        return it->second;
    }
    // Fix <vbeclipse>: 注入"接口 → 全部实现类"表 (小写接口名 → 规范类名列表).
    void setInterfaceAllImplementers(const std::map<std::string, std::vector<std::string>>* m) {
        interfaceAllImplementers_ = m;
    }
    // 账 #305 新账 #464: 注入 driver 预扫描建好的 legacy 接口形状表
    // (小写接口名 → 接口模块自己的成员声明, 按声明顺序)。只读。
    void setLegacyIfaceShapes(const LegacyIfaceShapeMap* m) {
        legacyIfaceShapes_ = m;
    }
    // 查询接口的全部实现类 (保持 driver 预扫描的首见序)。空 vector = 无实现类
    // 或表未注入 => 接口桩退回零值。
    //
    // 为什么不能用上面的 singleImplementationClass: 它在**多实现类**接口上刻意
    // 返回空串 (让依赖唯一实现类的场景报错而非猜), 而 VbEclipse 的 IScheme 有 7 个
    // 实现类。接口桩需要的是"挨个试", 不是"唯一那个" —— 否则桩恒返回零值,
    // `m_Scheme.BackColor` 一律读到 0 (纯黑), 停靠面板整片黑底。
    std::vector<std::string> allImplementationClasses(const std::string& ifaceName) const {
        std::vector<std::string> out;
        if (!interfaceAllImplementers_) return out;
        std::string lower = ifaceName;
        for (auto& ch : lower) {
            if (ch >= 'A' && ch <= 'Z') ch = (char)(ch - 'A' + 'a');
        }
        auto it = interfaceAllImplementers_->find(lower);
        if (it == interfaceAllImplementers_->end()) return out;
        return it->second;
    }

    // P6.4+: 类模块默认实例 (VB_PredeclaredId=True), 小写类名 → 类规范名.
    void setDefaultInstanceClasses(const std::map<std::string, std::string>* m) {
        defaultInstanceClasses_ = m;
    }
    // 查询默认实例类名 (大小写不敏感); 非默认实例类返回空串
    std::string defaultInstanceClassName(const std::string& name) const {
        if (!defaultInstanceClasses_) return "";
        std::string lower = name;
        for (auto& ch : lower) {
            if (ch >= 'A' && ch <= 'Z') ch = (char)(ch - 'A' + 'a');
        }
        auto it = defaultInstanceClasses_->find(lower);
        if (it == defaultInstanceClasses_->end()) return "";
        return it->second;
    }
    // 若 name 是默认实例类, 注册到 knownClassVars_, 返回类规范名; 否则返回空串.
    std::string registerDefaultInstanceClass(const std::string& name);

    // Fix 112: 工程内 UserControl (.ctl) 模块的设计器描述 (模块名小写 → FrmFile).
    void setDesignerFiles(const std::map<std::string, FrmFile>* m) { designerFiles_ = m; }

    // Fix 143: vbp Object= 的 OCX 文件表 (CLSID 小写去花括号 → ocx 绝对路径).
    // 供 vb6_OcxHost_Create 免注册 LoadLibrary 实例化第三方 OCX 控件.
    void setOcxFiles(const std::map<std::string, std::string>* m) { ocxFiles_ = m; }

    // Fix 143b: vbp Object= 的原始引用列表 (CLSID 小写去花括号, ocx 绝对路径).
    // 控件的实例化 CLSID 是 vbp Object= 里的 GUID (OCX 的 DllGetClassObject 只认它),
    // 而 typelib 的 coclass GUID 是类型信息 ID, 两者在 VB6 UserControl 上**不同** —
    // 用 typelib GUID 会实例化出错误/失败的对象. 命中规则:
    //   typelib CLSID 在列表里 → 用它; 否则列表恰有一条 → 直接用 (单 OCX 工程).
    void setOcxRefs(const std::vector<std::pair<std::string, std::string>>* v) { ocxRefs_ = v; }

    // Fix 160: vbp ComLib= 免注册 COM 组件表 {ProgID, CLSID, coclass名, 相对exe路径}.
    // 入口点生成时烘焙成 static 表 + vb6_ComLibRegister 调用; 表空则一行不发.
    void setComLibRefs(const std::vector<std::array<std::string, 4>>* v) { comLibRefs_ = v; }
    // 免注册 COM 运行期模式（-ComMode）；空串 = 未指定（不注入任何行）
    void setComMode(const std::string& m) { comMode_ = m; }
    void setComManifest(const std::string& p) { comManifest_ = p; }

    // Fix <vbeclipse> 2026-10-06: vbp Object= OCX 免注册表 {ProgID, CLSID, coclass名, 相对exe路径}.
    // 入口点生成时烘焙成 static 表 + vb6_OcxRefRegister 调用; 表空则一行不发.
    void setOcxLibRefs(const std::vector<std::array<std::string, 4>>* v) { ocxLibRefs_ = v; }
