// cgen_expr_member_m22_module.inc - 函数体片段：M22 跨模块变量访问与函数调用结果上的方法调用
// 由 src/backend/expr/cgen_expr_member.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 775~943 行，逐行未改。

    // M22: 跨模块变量访问 Module1.myName → vb6_Module1_myName
    // 优先级4: object不是已知变量, 成员也不是函数 → 模块名.变量名
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& objIdent2 = static_cast<IdentifierExpr&>(*node.object);
        std::string objLower2 = objIdent2.name;
        std::transform(objLower2.begin(), objLower2.end(), objLower2.begin(), ::tolower);
        // 账 #305 第四百八刀 (簇D2-Controls.Add): 窗体代码里**裸写** `Controls.Add(ProgID, Name)`
        // (frmListBox.cmdNew_Click) —— 接收者 `Controls` 不是变量/模块/宿主伪对象, 会一路落到下面
        // 第 185 行的"模块名限定符"兜底, 拼成 `vb6_Controls_Add` (无 RTL 定义) → x86 LNK2019。
        // 而 `ident_builtin.inc:292` 早已把**裸读** `Controls` 认成窗体的 Controls 集合
        // (vb6_ComGetObjectProp(vb6_hwnd_<Form>, L"Controls")), 集合的 `.Add` 再由
        // cgen_expr_call_com_bind.inc:718 (Fix 057) 折成 vb6_Form_ControlsAdd。此处只是当
        // `Controls` 作为**成员访问的接收者**出现时, 走同一座码头 —— 交回 COM 标记, 让下游
        // com_bind 用既有的 vb6_Form_ControlsAdd 出口, 而不是发一个不存在的自由函数名。
        // 判据与 292 逐字对齐 (Form 模块、非设计器、非同名局部变量), 故与裸读同一语义, 无新面。
        if (isFormModule_ && !isDesignerModule_ && objLower2 == "controls"
            && !knownLocalVars_.count(objLower2)
            && !knownFormControls_.count(objLower2)) {
            comObjExpr_ = "vb6_ComGetObjectProp(vb6_hwnd_" + moduleName_ + ", L\"Controls\")";
            comMemberName_ = node.memberName;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            lastExpr_ = comObjExpr_;
            return;
        }
        bool isVarName2 = false;
        auto* objSym2 = symTab_.lookup(objIdent2.name);
        if (!objSym2) objSym2 = symTab_.lookupModule(objIdent2.name);
        if (objSym2 && (objSym2->kind == SymbolKind::Variable || objSym2->kind == SymbolKind::Parameter)) {
            isVarName2 = true;
        }
        // M22-fix: symTab_在模块作用域, 找不到过程级局部变量
        // 补充检查cgen层的跟踪集合: UDT变量、类实例变量、Dim As New变量、COM对象变量
        if (!isVarName2 && knownUdtVars_.count(objLower2)) isVarName2 = true;
        if (!isVarName2 && knownClassVars_.find(objLower2) != knownClassVars_.end()) isVarName2 = true;
        if (!isVarName2 && knownNewVars_.count(objLower2)) isVarName2 = true;
        if (!isVarName2 && knownObjectVars_.count(objLower2)) isVarName2 = true;
        if (!isVarName2 && knownTypedComVars_.count(objLower2)) isVarName2 = true;
        if (!isVarName2 && knownIfaceVars_.count(objLower2)) isVarName2 = true;
        // Fix 056b: 属性符号也是有效对象表达式 (PropertyGet/Let/Set),
        // 不能当作"模块名限定符"处理, 否则 LastError.Number → vb6_LastError_Number (C2065)
        if (!isVarName2 && objSym2 &&
            (objSym2->kind == SymbolKind::PropertyGet ||
             objSym2->kind == SymbolKind::PropertyLet ||
             objSym2->kind == SymbolKind::PropertySet)) {
            isVarName2 = true;
        }
        // Fix 235: 同上 —— **无参 Function** (返回工程类) 的名字也不是"工程内模块名"。
        // `ShadowCoolBar.ImageList` 落进这里会发成 vb6_ShadowCoolBar_ImageList (C2065);
        // 按对象表达式放行, 交给 Fix 088c AST 层兜底 (inferClassTypeOfExpr 认 Function)。
        // 同样排除当前过程自身的函数名 (那是 vb6_ret_X 引用槽语义)。
        if (!isVarName2 && objSym2 && objSym2->kind == SymbolKind::Function
            && !objSym2->variableTypeName.empty()
            && !(currentProc_ && Symbol::toLower(currentProc_->name) == objLower2)) {
            const Symbol* fnClsSym2 = symTab_.lookup(objSym2->variableTypeName);
            if (fnClsSym2 && fnClsSym2->kind == SymbolKind::Class) isVarName2 = true;
        }
        // Fix 084y-8: 枚举类型名.成员 (EnumLogLevel.LvCustom) — 枚举类型不是
        // 变量也不是模块, 原逻辑落入模块名限定符 → vb6_EnumLogLevel_LvCustom
        // (C2065, 声明名是 vb6_enum_EnumLogLevel_LvCustom 带 enum_ 层). 成员
        // 有常量值则内联数值 (LvCustom=5), 否则生成声明同构名.
        if (!isVarName2 && objSym2 && objSym2->kind == SymbolKind::EnumType) {
            // 第375刀: 限定 Enum.Member 优先用**本枚举**的 per-enum 值映射取内联值。
            // 旧路径用扁平裸名 symTab_.lookup(member) —— 跨枚举同名成员 (如三个枚举各含
            // [None]) 会串到 first-wins 那个枚举的值 (不同值即取错)。单枚举无碰撞时
            // enumMemberValues[lower] == 扁平值 == 同一整数, 发码不变 (emit-shape 无回归)。
            const std::string memLower22 = Symbol::toLower(node.memberName);
            auto itEm22 = objSym2->enumMemberValues.find(memLower22);
            if (itEm22 != objSym2->enumMemberValues.end()) {
                lastExpr_ = intConstLiteral(itEm22->second);
                return;
            }
            Symbol* enumMemSym = symTab_.lookup(node.memberName);
            if (enumMemSym && enumMemSym->kind == SymbolKind::EnumMember
                && enumMemSym->hasConstValue) {
                lastExpr_ = intConstLiteral(enumMemSym->constIntValue);
                return;
            }
            lastExpr_ = "vb6_enum_" + cIdent(objIdent2.name) + "_" + cIdent(node.memberName);
            // 账 §56.52: 枚举成员的裸名引用要靠**定义方**的头 (枚举 typedef 在那里)
            // ⇒ 登记归属模块; 否则裁 include 会把那一行头裁掉 ⇒ C2065。
            // (有常量值的那一支在上一行就返回了 —— 数值内联, 不构成依赖。)
            if (objSym2->isExternal) {
                noteExternalModule(objSym2->sourceModule);
            }
            return;
        }

        if (!isVarName2) {
            // 账 (Outlook2013 frmInbox:222/244/732): 跨窗体**控件**成员
            // (`frmMain.CommandBars`) — 控件句柄是另一 .c 的 static, 模块限定
            // 发 vb6_frmMain_CommandBars 裸名 = LNK2019。form_builtin 的
            // extCtrl 臂只覆盖部分上下文 (同一表达式不同访问点命中不一, 实测
            // 4 命中 2 漏), 这里按 findExternalFormControl 兜底发访问器。
            if (std::getenv("C3_DBG_ST") && node.memberName == "CommandBars") {
                std::cerr << "[ST-M22CB] obj=" << objIdent2.name << " forms="
                          << knownFormModuleNames_.count(objLower2) << std::endl;
            }
            if (knownFormModuleNames_.count(objLower2)
                && objLower2 != Symbol::toLower(moduleName_)) {
                const FrmControl* extCtrlM22 = findExternalFormControl(objIdent2.name, node.memberName);
                if (extCtrlM22) {
                    std::string accM22 = "vb6_form_ctrl_" + cIdent(objIdent2.name)
                                       + "_" + cIdent(node.memberName);
                    if (extCtrlM22->controlType == FrmControlType::TreeView)
                        externalTreeViewAccs_[accM22] = accM22;
                    // 控件数组: 访问器带 (int32_t idx) 形参, 下标由外层
                    // IndexOrCallExpr 追加; 普通控件 0 参调用。
                    lastExpr_ = (extCtrlM22->index >= 0)
                        ? accM22 : (accM22 + "()");
                    return;
                }
            }
            // object不是已知变量 → 假设是模块名限定符
            // 成员是变量: Module1.myName
            // When module is #included, use the unprefixed name directly
            std::string modName2 = objIdent2.name;
            std::string varName2 = cIdent(node.memberName);
            std::string modLower2 = modName2;
            std::transform(modLower2.begin(), modLower2.end(), modLower2.begin(), ::tolower);
            // Fix 086: 在指定模块中解析成员实际符号 (大小写无关).
            // 1) 常量: 内联数值 (跨模块常量引用 modSerialPortAPI.SetDTR —
            //    模块头文件只发 #define SETDTR, 无 vb6_<mod>_<name> 标识符,
            //    且使用处大小写可能与 #define 不同 → C2065).
            // 2) 变量: 用符号的规范大小写 (extern 声明名与使用处不同).
            Symbol* qSym = nullptr;
            if (symTab_.moduleScope()) {
                const std::string wantLower = Symbol::toLower(node.memberName);
                for (const auto& [qkey, qsym] : symTab_.moduleScope()->symbols()) {
                    if (!qsym) continue;
                    if (qsym->lowerName != wantLower && Symbol::toLower(qsym->name) != wantLower) continue;
                    if (!qsym->isExternal || Symbol::toLower(qsym->sourceModule) != modLower2) continue;
                    qSym = qsym.get();
                    break;
                }
            }
            // 账 #b848 (KafraDesk 簇 A1): obj 是已加载 typelib 的库限定名 → 裸枚举/常量成员按
            //   driver 登记的 hasConstValue 内联 (WinSubHook.MSG_BEFORE → 其值)。上面 qSym 只认
            //   isExternal && sourceModule==mod, 而 driver 登记 typelib 枚举成员未设这俩 → 命中不到,
            //   才落 `vb6_WinSubHook_MSG_BEFORE` C2065。此处直接按裸名查已登记符号折值。仅 modLower2
            //   命中 knownTypelibLibNames_ (非空) 才激活 → 既有 VB 模块限定工程逐字节不变 (零漂移)。
            //   3 段 Lib.Enum.Member (eWindowClass.X) 归 b849。
            if (!qSym && !knownTypelibLibNames_.empty() && knownTypelibLibNames_.count(modLower2)) {
                Symbol* bs848 = symTab_.lookup(Symbol::toLower(node.memberName));
                // 账 #b851: 本模块同名 Declare/过程会遮蔽共享层的 typelib 符号
                //   (KafraDesk cSubclass 有 Private Declare CopyMemory, 而 `WinSubHook.CopyMemory`
                //   限定的是 typelib 入口); 库限定调用以共享层里的 typelib 符号为准。
                if (const Scope* shTl851 = symTab_.sharedScope()) {
                    Symbol* shSym851 = shTl851->lookupLocal(node.memberName);
                    if (shSym851
                        && (shSym851->kind == SymbolKind::DeclareSub
                            || shSym851->kind == SymbolKind::DeclareFunc)
                        && !shSym851->typelibDiTarget.empty()) {
                        bs848 = shSym851;
                    }
                }
                if (bs848 && bs848->hasConstValue
                    && (bs848->kind == SymbolKind::EnumMember || bs848->kind == SymbolKind::Constant)) {
                    lastExpr_ = intConstLiteral(bs848->constIntValue);
                    return;
                }
                // 账 #b851 (KafraDesk 簇 D/A3): 库限定的 typelib [dllimport] 函数
                //   (`WinSubHook.CopyMemory(...)` / `WinSubHook.CallWindowProc(...)` /
                //   `WinSubHook.SetWindowLong(...)` …)。driver 已登记成内置 Declare 符号
                //   (typelibDiTarget 非空); 这里直发 RTL DI 桩名 + 登记 extern 原型, 与裸名
                //   走同一条 Declare 通路 (前面 callee_params 保留形参表 → 取址/As Any/ANSI
                //   编组全部生效)。此前落 `vb6_WinSubHook_<F>` 未声明 (C4013→LNK2019)。
                if (bs848 && (bs848->kind == SymbolKind::DeclareSub || bs848->kind == SymbolKind::DeclareFunc)
                    && !bs848->typelibDiTarget.empty()) {
                    ensureTypelibDiProto(*bs848);
                    lastExpr_ = bs848->typelibDiTarget;
                    if (bs848->kind == SymbolKind::DeclareFunc && bs848->P().params.empty() && !asCallCallee_)
                        lastExpr_ += "()";
                    return;
                }
            }
            if (qSym && qSym->kind == SymbolKind::Constant && qSym->hasConstValue) {
                if (qSym->constType == Vb6Type::Long || qSym->constType == Vb6Type::Integer
                    || qSym->constType == Vb6Type::Boolean || qSym->constType == Vb6Type::Byte
                    || qSym->constType == Vb6Type::Error) {
                    lastExpr_ = intConstLiteral(qSym->constIntValue);
                    return;
                }
                if (qSym->constType == Vb6Type::Single || qSym->constType == Vb6Type::Double) {
                    lastExpr_ = std::to_string(qSym->constFloatValue);
                    return;
                }
                varName2 = cIdent(qSym->name);
            } else if (qSym && qSym->kind == SymbolKind::Variable) {
                varName2 = cIdent(qSym->name);
            } else if (!qSym && modulePublicConsts_) {
                // Fix 086: 注入被本地同名符号阻止时, 查 driver 预扫描常量表
                auto itMod = modulePublicConsts_->find(modLower2);
                if (itMod != modulePublicConsts_->end()) {
                    auto itVal = itMod->second.find(Symbol::toLower(node.memberName));
                    if (itVal != itMod->second.end()) {
                        lastExpr_ = intConstLiteral(itVal->second);
                        return;
                    }
                }
            }
            bool isIncluded2 = false;
            for (const auto& extMod : externalModules_) {
                std::string extLower = extMod;
                std::transform(extLower.begin(), extLower.end(), extLower.begin(), ::tolower);
                if (extLower == modLower2) { isIncluded2 = true; break; }
            }
            // Fix <vbeclipse>: 宿主伪对象 (UserControl/Ambient/...) 的成员名按 RTL 约定
            // 规范化 (源码 `UserControl.hDc` → RTL 只有 vb6_UserControl_hDC), 否则
            // 生成未声明的 vb6_UserControl_hDc (C2065 ×3: ucButton/ucCaption/ucTab).
            // 账 #278 §B120: 第四处装配点。宿主伪对象那一段交回唯一出口 (对象名与成员名都出自
            // 那张表) —— 从前这里把**源码拼写**直接抄进 C 标识符, 于是 `usercontrol.hDC` 发成
            // vb6_usercontrol_hDC (没人声明它) ⇒ C2065, 而同一份文档写 `UserControl.hDC` 是通的。
            // 其余限定符是工程内模块名, 那条路一字不动。
            if (!isIncluded2 && hostPseudoIsObject(modName2)) {
                // `UserControl.<本 UC 的设计期控件>` —— VB6 里这是「UC 自身对象 → 它的子控件」
                // 的写法，与 `Me.<控件>` 同义（实测 Controls\pdResize.ctl:733 的
                // `UserControl.cmbWidthUnit.ListIndex = …`）。宿主伪成员表里没有控件名，
                // 直接走 hostPseudoRtlSymbol 会拼出 `vb6_UserControl_cmbWidthUnit`
                // （没人声明它 ⇒ 整编 C2065 ×4: pdResize.c 799/800/802/803）。
                // 控件的唯一出口与裸控件名一致：`vb6_hwnd_<原拼写>`，其后的成员再按
                // formCtrlSlot 认回控件类型（与 Me 路同一条）。
                {
                    const std::string ucCtrlLowerM22 = Symbol::toLower(node.memberName);
                    if (knownFormControls_.count(ucCtrlLowerM22)) {
                        auto orgM22 = knownFormControlOriginalNames_.find(ucCtrlLowerM22);
                        lastExpr_ = "vb6_hwnd_" + cIdent(
                            orgM22 != knownFormControlOriginalNames_.end()
                                ? orgM22->second : node.memberName);
                        return;
                    }
                }
                lastExpr_ = hostPseudoRtlSymbol(modName2, varName2);
                return;
            }
            varName2 = cIdent(canonicalHostPseudoMember(modName2, varName2));
            if (std::getenv("C3_DBG_ST") && modLower2 == "frmmain") {
                std::cerr << "[ST-M22EMIT] var=" << node.memberName << " incl=" << isIncluded2 << std::endl;
            }
            lastExpr_ = isIncluded2 ? varName2 : ("vb6_" + cIdent(modName2) + "_" + varName2);
            return;
        }
    }

    // Fix 083d: 函数调用结果上的方法调用 — pvToSocket(.SocketPtr(lIdx)).frNotifyGetHostByName(...)
    // object 是非标识符表达式(方法调用返回类实例) → 用类型推断得到类名,
    // 生成全局方法调用 vb6_<Class>_<Method>((void*)<objExpr>, args...),
    // 避免生成 objExpr.member(args) 非法 C (C2039/结构体无此成员)
    // Fix 084y-4: 调用上下文 (asCallCallee_=true, 如 db.Sql(s).Exec(...)) 时跳过本
    // 分支 — 它生成 func((void*)objExpr) 只含 this 指针, 绕过外层 IndexOrCallExpr
    // 的 Optional 默认参数填充 → C2198 参数太少 (cDataBase.Exec 声明5参却传1参).
    // 调用上下文应交给 Fix 015 (IndexOrCallExpr 链 → pendingChainObj_ 裸函数名,
    // 由外层补齐参数). 值上下文 (bX = obj.Fn().Prop) 才走本分支.
    if (node.object && node.object->kind != ASTNodeKind::IdentifierExpr && !asCallCallee_) {
        std::string className = inferClassTypeOfExpr(*node.object);
        if (!className.empty()) {
            std::string resolvedFn = resolveClassMemberCall(className, node.memberName);
            if (!resolvedFn.empty()) {
                emitExpr(*node.object);
                std::string objExpr = std::move(lastExpr_);
                // 账 #305 第一百九十刀: 接收者是 legacy 接口视图的**表达式** (属性链 / With 成员),
                // 零参属性读被当成类方法 `vb6_<I>_<成员>((void*)…)` ⇒ C2440。
                // 与调用站同一答案: 落临时量 (只求值一次) + 按值适配器。
                {
                    const Symbol* cs190d = symTab_.lookup(className);
                    if (cs190d && cs190d->kind == SymbolKind::Class && cs190d->isInterface) {
                        std::string rl190d = objExpr;
                        std::transform(rl190d.begin(), rl190d.end(), rl190d.begin(), ::tolower);
                        if (slotLegacyIfaceViewName(rl190d).empty()) {
                            const std::string want190d = cIdent(node.memberName);
                            for (const LegacyIfaceSlot& s190d : legacyIfaceSlots(cs190d->name)) {
                                if (s190d.field != want190d || !s190d.params.empty()) continue;
                                const std::string bound190d = "vb6_" + cIdent(cs190d->name) + "_" + s190d.field;
                                if (resolvedFn != bound190d) break;
                                std::string recv190d = objExpr;
                                if (recv190d.rfind("(void*)", 0) == 0) recv190d = recv190d.substr(7);
                                const std::string tmp190d = "__vbvread" + std::to_string(tempCounter_++);
                                c_.addPending("vb6_iface_" + cIdent(cs190d->name) + " " + tmp190d + " = " + recv190d + ";");
                                lastExpr_ = legacyIfaceSlotCallFn(cs190d->name, s190d.field) + "(" + tmp190d + ")";
                                return;
                            }
                        }
                    }
                }
                // 类虚表 (tB, ai/022 B08e 第⑪站): 这一支的 object 是"非标识符表达式", 但
                // `Me.<字段>` 这种字段链发出来仍是纯读 (`me->m_up`), 所以 `Me.m_up.<属性>` 的读
                // 实测落在这里 —— 上一版地图把它一概判成"按构造不纯 → 只能判死", 本轮按证据订正。
                // 口径同 ①⑤: 纯的换成按 __cvtbl 索引, 不纯的由 mustDispatch 出 VB3027;
                // 派发串与 this 实参共用下面这一个 thisArg083d (拼两遍 = 双副作用)。
                // 两个方向坑: 属性写 (`_prop_let_`/`_prop_set_`) 不改写 (3.4b 无该方向的槽),
                // 左值求值 (`suppressVirtDispatch_`) 也不改写 —— Pattern C/D2 会字符串级换后缀。
                std::string thisArg083d = "(void*)" + objExpr;
                if (!suppressVirtDispatch_
                    && resolvedFn.find("_prop_let_") == std::string::npos
                    && resolvedFn.find("_prop_set_") == std::string::npos) {
                    const std::string dispatchFn083d = virtDispatchCallee(
                        className, node.memberName, thisArg083d,
                        /*mustDispatch=*/true, node.loc);
                    if (!dispatchFn083d.empty()) resolvedFn = dispatchFn083d;
                }
                // Fix 090am: 值上下文无括号方法引用 (If Db.Sql(s).Param(p).QueryParam Then)
                // — object 是非标识符链式调用 → 本 Fix 083d 分支只发 this ((void*)obj)
                // → C2198 参数太少 (QueryParam 声明5参传1参). 与 Fix 089h/090ak 同模板:
                // 按 findClassMemberCallParams 形参表补默认值. 属性 (prop_get_/prop_let_)
                // 不 pad (无括号属性读只发 this 即正确, pad 反致 C2197).
                std::vector<ParameterInfo> params090am;
                bool isB090am = false;
                if (resolvedFn.find("_prop_") == std::string::npos
                    && findClassMemberCallParams(className, node.memberName,
                                                 params090am, isB090am)
                    && !params090am.empty() && !isB090am) {
                    std::string argList090am = thisArg083d;
                    for (size_t i = 0; i < params090am.size(); i++) {
                        const auto& param = params090am[i];
                        argList090am += ", ";
                        std::string defVal090am;
                        if (param.hasDefaultValue && !param.defaultValueExpr.empty()) {
                            defVal090am = param.defaultValueExpr;
                        } else {
                            defVal090am = defaultValueForParam(param);
                        }
                        if (param.isByVal) {
                            argList090am += defVal090am;
                        } else {
                            std::string cType090am = mapType(param.type);
                            if (param.type == Vb6Type::Variant
                                || param.type == Vb6Type::Empty
                                || param.type == Vb6Type::Null
                                || param.type == Vb6Type::Object) {
                                argList090am += "&(" + cType090am + "){0}";
                            } else {
                                argList090am += "&(" + cType090am + "){" + defVal090am + "}";
                            }
                        }
                    }
                    for (size_t i = 0; i < params090am.size(); i++) {
                        const auto& param = params090am[i];
                        if (param.isOptional && !param.isParamArray) {
                            argList090am += ", 0";
                        }
                    }
                    lastExpr_ = resolvedFn + "(" + argList090am + ")";
                } else {
                    lastExpr_ = resolvedFn + "(" + thisArg083d + ")";
                }
                return;
            }
        }
    }
