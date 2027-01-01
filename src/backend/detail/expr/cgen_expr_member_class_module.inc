// cgen_expr_member_class_module.inc - 函数体片段：类实例成员分派与模块名.方法、模块前缀解析
// 由 src/backend/expr/cgen_expr_member.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 553~774 行，逐行未改。

            // 优先级2: 类实例成员访问: obj.Method → vb6_ClassName_MethodName(obj)
            // Fix 010r-10: 使用map查找, 可获取类名用于方法分发
            // Fix 011r-1: 当obj在knownClassVars_中时, 优先用resolveClassMemberCall
            // 精确解析该类的方法/属性, 避免memSym捡错模块的同类同名方法/属性
            // P6.4+: 类模块默认实例 (VB_PredeclaredId=True) 的裸类名 (cTT.CreateToolTip
            // / cTT.EnableTooltips(...) 在 frm 里) — 注册为"类实例变量"并按类精确
            // 解析成员 (注入 me 首参与类型化形参), 对象表达式用 vb6_cls_X_Default().
        // 账 #305 第二百一十刀 S2: 接收者交出来的是**新式接口视图**时，属性读那一发不许走「类实例成员」
        // 那一路 —— 这一支按类名精确解析成员，于是拼出 vb6_<接口名>_prop_get_<成员>(视图)，
        // 而宿主那一带 (体内 vb6_iv_thin_of_<实现类>((void*)me)) 的首形参契约是**实例** ⇒ 视图喂进去
        // 每枚实现者都试不中、属性恒 0 (VbEclipse 实测 70 处读 modPublic 的模块级视图槽 m_Scheme，
        // 色板整个黑掉)。只接**读**那一档 (槽键带 get_ ⇒ 方法与 Let/Set 席位一律留给原有各站)，
        // 形状交唯一主人 ivrefVtableCall (哨兵①钉着 `->vt->` 只许一处发射)，站点一枚不拼。
        // 两侧同 C 返回 (vtable 那一席与宿主 prop_get 都出自 ivSlotRetType) ⇒ 换发不掉类型。
        if (node.object && !asCallCallee_) {
            const std::string ivCls210 = ifaceViewOfExpr(*node.object);
            const IfaceView* ivV210 = ivCls210.empty() ? nullptr : ivLookupIface(ivCls210);
            const std::string ivSlot210 =
                ivV210 ? ivSlotKeyForMember(*ivV210, node.memberName) : std::string();
            if (ivSlot210.compare(0, 4, "get_") == 0) {
                emitExpr(*node.object);
                const std::string ivRecv210 = lastExpr_;
                lastExpr_ = ivrefVtableCall(ivCls210, node.memberName, ivRecv210,
                                            std::vector<std::string>());
                return;
            }
        }
            std::string defaultInstCls = registerDefaultInstanceClass(objLower);
            auto itClassVar = knownClassVars_.find(objLower);
            if (itClassVar == knownClassVars_.end() && node.object) {
                // Fix 090al: 链式对象 (Db.Sql(s).Param(p).QueryParam) 或局部类变量
                // 未注册 knownClassVars_ → AST 推断类名再分发 (含值上下文补参),
                // 否则无括号裸调用只发 this → C2198 参数太少.
                std::string inferredCls = inferClassTypeOfExpr(*node.object);
                if (!inferredCls.empty()
                    && !resolveClassMemberCall(inferredCls, node.memberName).empty()) {
                    itClassVar = knownClassVars_.emplace(objLower, inferredCls).first;
                }
            }
            if (itClassVar != knownClassVars_.end()) {
                // 用对象的真实类名查找方法, 防止跨模块同名冲突
                std::string resolvedFn = resolveClassMemberCall(itClassVar->second, node.memberName);
                if (!resolvedFn.empty()) {
                    std::string objExpr;
                    if (!defaultInstCls.empty()) {
                        objExpr = "vb6_cls_" + cIdent(defaultInstCls) + "_Default()";
                    } else {
                        // Fix 180: 接收者是值上下文, 必须在值语境发射. 外层 IndexOrCallExpr
                        // / CallStmt 会把 asCallCallee_ 置 true 后才 emit 本 MemberAccessExpr,
                        // 若直接泄漏到接收者求值, 接收者是 PropertyGet (如 cTlsRemaster 内
                        // pvSocket.Bind(...) 的 pvSocket) 时 IdentifierExpr 只发裸函数名
                        // (本意"我是callee, 外层补参"), 外层却把它当对象表达式前置 →
                        // 生成 vb6_cTlsSocket_Bind(vb6_cTlsReMaster_prop_get_pvSocket, ...)
                        // 把函数指针当实例传 → 运行期解 vtable 0xC0000005 (VBMAN CI 实证).
                        bool savedObjCtx180 = asCallCallee_;
                        asCallCallee_ = false;
                        emitExpr(*node.object);
                        asCallCallee_ = savedObjCtx180;
                        objExpr = std::move(lastExpr_);
                    }
                    // 类虚表 (tB, ai/022 B08d): 静态类型是"链上有虚槽的类" → 改按 __cvtbl 索引。
                    // 覆盖 `Me.M()` 与 `obj.M()` 两种写法, 后者才真正修掉"基类型变量持有派生实例
                    // 却静默绑基类实现"那个 B07b 遗留的切片问题。directFn 留着给下面的 _prop_ 判据。
                    const std::string directFn = resolvedFn;
                    const std::string dispatchFn = virtDispatchCallee(
                        itClassVar->second, node.memberName, objExpr,
                        /*mustDispatch=*/defaultInstCls.empty(), node.loc);
                    if (!dispatchFn.empty()) resolvedFn = dispatchFn;
                    // Fix 089h: 值上下文无括号方法引用 (Trim(FileStream.ReadLine)
                    // → vb6_cToolsStream_ReadLine(me->FileStream) 只发 this) —
                    // C2198 参数太少. 补默认参数 (Optional/必选), 与链式值上下文
                    // / With 分支 (Fix 044a) 一致. asCallCallee_ 由外层补参.
                    // 属性 (prop_get_/prop_let_/prop_set_) 不 pad — findClassMemberCallParams
                    // 对 Get+Let 并存属性返回 Let 参数, 无括号属性读只发 me 即正确
                    // (prop_get_State(oClient)), pad 反而 C2197 参数过多.
                    if (!asCallCallee_
                        && directFn.find("_prop_") == std::string::npos) {
                        std::vector<ParameterInfo> params89h;
                        bool isBuiltin89h = false;
                        if (findClassMemberCallParams(itClassVar->second, node.memberName,
                                                       params89h, isBuiltin89h)
                            && !params89h.empty() && !isBuiltin89h) {
                            std::string argList89h = objExpr;
                            for (size_t i = 0; i < params89h.size(); i++) {
                                const auto& param = params89h[i];
                                argList89h += ", ";
                                std::string defVal89h;
                                if (param.hasDefaultValue && !param.defaultValueExpr.empty()) {
                                    defVal89h = param.defaultValueExpr;
                                } else {
                                    defVal89h = defaultValueForParam(param);
                                }
                                if (param.isByVal) {
                                    argList89h += defVal89h;
                                } else {
                                    std::string cType89h = mapType(param.type);
                                    if (param.type == Vb6Type::Variant
                                        || param.type == Vb6Type::Empty
                                        || param.type == Vb6Type::Null
                                        || param.type == Vb6Type::Object) {
                                        argList89h += "&(" + cType89h + "){0}";
                                    } else {
                                        argList89h += "&(" + cType89h + "){" + defVal89h + "}";
                                    }
                                }
                            }
                            for (size_t i = 0; i < params89h.size(); i++) {
                                const auto& param = params89h[i];
                                if (param.isOptional && !param.isParamArray) {
                                    argList89h += ", 0";
                                }
                            }
                            lastExpr_ = resolvedFn + "(" + argList89h + ")";
                        } else {
                            lastExpr_ = resolvedFn + "(" + objExpr + ")";
                        }
                    } else {
                        lastExpr_ = resolvedFn + "(" + objExpr + ")";
                    }
                    return;
                }
                // resolveClassMemberCall返回空 → 该类中无此方法/属性 → 数据字段访问
                // 落入下方cross-module fallback分支处理 obj->member
            }

            // 优先级3: 模块名.方法名: MathUtils.Add → vb6_MathUtils_Add
            //    object名称不是已知变量, 但成员是函数 → 视为模块限定调用
            bool isVarName = false;
            auto* objSym = symTab_.lookup(objIdent.name);
            if (!objSym) objSym = symTab_.lookupModule(objIdent.name);
            if (objSym && (objSym->kind == SymbolKind::Variable || objSym->kind == SymbolKind::Parameter)) {
                isVarName = true;
            }
            // Fix 084x: 补充检查cgen层跟踪集合 (与M22分支一致), 防止过程级
            // 局部类变量/UDT变量被误判为"模块名", 落入优先级3 "模块名.方法名"
            // 用 memSym->sourceModule 生成 vb6_<他类>_<member> 函数名 (C2065).
            // 例: oCallback.Socket.Accept 中 oCallback 是 Dim As cClientCallback 局部
            // 变量, 不在模块作用域符号表 → 原判定 isVarName=false, memSym 命中
            // cTlsSocket.Socket 属性 → 生成 vb6_cTlsSocket_Socket (错误).
            if (!isVarName && knownUdtVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownClassVars_.find(objLower) != knownClassVars_.end()) isVarName = true;
            if (!isVarName && knownNewVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownObjectVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownTypedComVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownIfaceVars_.count(objLower)) isVarName = true;

            // Fix 083c: obj 是当前模块的属性(返回类对象) → pvSocket.GetLocalHost(...)
            // 不能按"模块名.方法"处理(会丢失对象实例导致 me 参数缺失 C2198),
            // 生成: vb6_<ObjClass>_<Method>((void*)vb6_<Mod>_prop_get_pvSocket(me), args...)
            if (!isVarName && objSym && objSym->kind == SymbolKind::PropertyGet &&
                !objSym->variableTypeName.empty()) {
                std::string propMod = objSym->isExternal ? objSym->sourceModule
                                    : (isClassModule_ ? moduleName_ : "");
                if (!propMod.empty()) {  // 仅类模块属性带 me
                    std::string propClass = objSym->variableTypeName;
                    std::string resolvedFn = resolveClassMemberCall(propClass, node.memberName);
                    if (!resolvedFn.empty()) {
                        std::string propFn = cProcName("prop_get_" + objIdent.name, objSym->access, propMod);
                        std::string objExpr = propFn + "((void*)me)";
                        lastExpr_ = resolvedFn + "((void*)" + objExpr + ")";
                        return;
                    }
                }
            }

            // Fix 235: obj 是**无参 Function** (返回类对象) — `ShadowCoolBar.ImageList`
            // (ComCtlsDemo CbrBands.cls:74, 同类模块内 `Private Function ShadowCoolBar()
            // As CoolBar`)。函数名既不是变量也不是工程内模块名, 按"模块名.方法名"分支
            // 会发成 `vb6_ShadowCoolBar_ImageList` → C2065 (没人声明它); CbrBands.c:73 /
            // ImcComItems.c:75,81 共 3 处。这里只**摘掉模块名标签** (置 isVarName), 让
            // 后面的 Fix 088c AST 层兜底按 inferClassTypeOfExpr 认 Function 返回类
            // (cgen_util_classtype.cpp:76, Fix 218 已扩 Function), 由它生成
            // `<类成员取用>(vb6_<Mod>_<Fn>(me))` —— 方法/字段两条形态都走同一条路,
            // 不在这里另拼函数名 (Fix 083c 那条只认 PropertyGet 的 prop_get 形状)。
            // 排除**当前过程自身**的函数名: 那是"引用函数名 = 引用返回值槽 vb6_ret_X"
            // 的另一条语义 (与 inferClassTypeOfExpr 的同一处排除对称)。
            Symbol* stSymF235 = symTab_.lookupModuleByKind(objIdent.name, SymbolKind::Function);
            if (!stSymF235) stSymF235 = symTab_.lookupModuleByKind(objIdent.name, SymbolKind::PropertyGet);
            if (!isVarName && stSymF235
                && (stSymF235->kind == SymbolKind::Function || stSymF235->kind == SymbolKind::PropertyGet)
                && !stSymF235->variableTypeName.empty()
                && !knownLocalVars_.count(objLower)
                && !(currentProc_ && Symbol::toLower(currentProc_->name) == objLower)) {
                objSym = stSymF235;
                // 账 §11.298: 这个符号可能是 **Property Get** (`Property Get currentLV() As
                // ListView`) —— 它的 C 实体叫 `vb6_<类>_prop_get_<名>`, 不是
                // `vb6_<类>_<名>`。两处拼名 (Fix 235c / Fix 245) 过去一律用
                // `cProcName(objSym->name)`, 而 stSymF235 先问 Function 再问
                // PropertyGet —— 属性走到这里就丢掉 `prop_get_` 段, 产物里是一个
                // 没人定义的 `vb6_ucFilterList_currentLV` ⇒ LNK2019 (filterList 实测:
                // `currentLV.ListItems.Count` 两处)。命名只在这里修, 语义不改。
                const std::string fnName235 =
                    (objSym->kind == SymbolKind::PropertyGet)
                        ? ("prop_get_" + objSym->name) : objSym->name;
                const Symbol* fnClsSym = symTab_.lookup(objSym->variableTypeName);
                if (fnClsSym && fnClsSym->kind == SymbolKind::ComClass) {
                    // 返回 **typelib 类** 的无参函数作接收者 (frmMain 的
                    //   `Public Function RibbonBar() As RibbonBar` +
                    //   `RibbonBar.Minimized = ...` / `RibbonBar.FindTab(...)`,
                    //   Outlook2013 frmMain:426/434, pageBackstageInfo:374)。
                    // Fix 235 的工程内 Class 那条路走 Fix 088c <类成员取用>, 而
                    // ComClass 没有 C 侧成员函数 —— 原状落 M22 发成
                    // vb6_RibbonBar_Minimized / vb6_frmMain_RibbonBar_FindTab 平铺名
                    // (C2065)。先调函数得 IDispatch, 成员按 COM 晚绑定续链。
                    // 接收者形状按宿主类型: 窗体过程无 me (vb6_frmMain_RibbonBar()),
                    // 类模块过程带 me (vb6_cls_X_Fn((void*)me))。
                    std::string fnMod235c = objSym->isExternal ? objSym->sourceModule
                                          : moduleName_;
                    std::string fnRecv235c = isClassModule_ ? "((void*)me)" : "()";
                    std::string fnCall235c = cProcName(fnName235, objSym->access,
                                                       fnMod235c) + fnRecv235c;
                    comObjExpr_ = fnCall235c;
                    comMemberName_ = inMemberObjectEmit_ ? std::string() : node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = fnCall235c;
                    return;
                }
                if (fnClsSym && fnClsSym->kind == SymbolKind::Class) {
                    isVarName = true;
                } else if (Symbol::toLower(objSym->variableTypeName) == "object"
                           || Symbol::toLower(objSym->variableTypeName) == "variant") {
                    // Fix 245: 返回 **Object/Variant** 的无参 Function 名 + `.成员` ——
                    // ComCtlsDemo Pager.ctl:1203 `Private Function PropBuddyControl()
                    // As Object` 与 :1247/:1337/:1350 的
                    // `PropBuddyControl.Height / .Width / .Left / .Top`。
                    // 函数名既不是变量、不是工程内模块名, 返回类型又推不出项目类 ⇒
                    // 唯一合理的语义就是"(调用 Fn).成员"的**后期绑定** —— 直接发
                    // vb6_VariantFromComResult(vb6_ComGetProp(<Fn>(me), L"<成员>")),
                    // 与 lateBoundReadOnVariantCarrier 同形。
                    // 修复前落优先级3 发 `vb6_PropBuddyControl_prop_get_Height`
                    // (没有任何地方声明它) → C2065×8 (Pager.c)。
                    std::string fnMod245 = objSym->isExternal ? objSym->sourceModule
                                         : (isClassModule_ ? moduleName_ : std::string());
                    if (!fnMod245.empty()) {
                        std::string fnCall245 = cProcName(fnName235, objSym->access, fnMod245)
                                              + "((void*)me)";
                        lastExpr_ = "vb6_VariantFromComResult(vb6_ComGetProp(" + fnCall245
                                  + ", L\"" + escapeWideCString(node.memberName) + "\"))";
                        return;
                    }
                }
            }

            // Fix 086: 成员命中本模块符号但限定符是另一个模块名时, 优先在该模块
            // 中解析成员常量 (modSerialPortAPI.SetDTR — 本模块恰有同名 Sub SetDTR,
            // 误生成 vb6_modSerialPortAPI_SetDTR → C2065; 实际取的是模块常量 SETDTR=5).
            if (!isVarName && !memSym->isExternal) {
                std::string qModLower = Symbol::toLower(objIdent.name);
                std::string curModLower86 = Symbol::toLower(moduleName_);
                if (!qModLower.empty() && qModLower != curModLower86 && symTab_.moduleScope()) {
                    const std::string want86 = Symbol::toLower(node.memberName);
                    bool qResolved = false;
                    for (const auto& [qkey, qsym] : symTab_.moduleScope()->symbols()) {
                        if (!qsym || !qsym->isExternal) continue;
                        if (qsym->lowerName != want86 && Symbol::toLower(qsym->name) != want86) continue;
                        if (Symbol::toLower(qsym->sourceModule) != qModLower) continue;
                        if (qsym->kind == SymbolKind::Constant && qsym->hasConstValue) {
                            if (qsym->constType == Vb6Type::Long || qsym->constType == Vb6Type::Integer
                                || qsym->constType == Vb6Type::Boolean || qsym->constType == Vb6Type::Byte
                                || qsym->constType == Vb6Type::Error) {
                                lastExpr_ = intConstLiteral(qsym->constIntValue);
                                return;
                            }
                            if (qsym->constType == Vb6Type::Single || qsym->constType == Vb6Type::Double) {
                                lastExpr_ = std::to_string(qsym->constFloatValue);
                                return;
                            }
                        }
                        break;
                    }
                    // 注入被本地同名符号阻止时, 查 driver 预扫描的模块公共常量表
                    if (!qResolved && modulePublicConsts_) {
                        auto itMod = modulePublicConsts_->find(qModLower);
                        if (itMod != modulePublicConsts_->end()) {
                            auto itVal = itMod->second.find(want86);
                            if (itVal != itMod->second.end()) {
                                lastExpr_ = intConstLiteral(itVal->second);
                                return;
                            }
                        }
                    }
                }
            }

            if (!isVarName) {
                // Fix 159-F: 对象是**过程级变量** (symTab_ 只看模块作用域, 形参/局部
                // 不可见 → isVarName 误判为 false) 而成员是 hWnd 时, 直接取该变量的值.
                // 运行时约定"窗体/控件对象值本身就是它的 HWND"
                //   (vb6_Forms_Register(hwnd, 名)、Me→vb6_hwnd_MainForm、
                //    控件实例经 vb6_UC_InstanceOf(vb6_hwnd_X) 反查),
                // 故 VB6 的 Form.hWnd / RefForm.hWnd / CurrControl.hWnd 即该变量本身.
                // 此前落到下面的"模块.成员"分支: memSym 命中 VBFlexGrid.ctl 的 hWnd 属性
                // → 发出 vb6_VBFlexGrid_hWnd 全局 → C2065×17
                // (Common.bas:1172/1175…, VisualStyles.bas:230/236/239…).
                // 类实例变量 (knownClassVars_) 不介入 —— 它的 hWnd 应走上面的类成员分派.
                {
                    const std::string memL159F = Symbol::toLower(node.memberName);
                    const std::string objL159F = Symbol::toLower(objIdent.name);
                    bool objIsProcVar159F =
                        !knownClassVars_.count(objL159F)
                        && (knownLongVars_.count(objL159F)
                            || knownObjectVars_.count(objL159F)
                            || knownVariantVars_.count(objL159F)
                            || knownLongPtrVars_.count(objL159F));
                    if (memL159F == "hwnd" && objIsProcVar159F) {
                        emitExpr(*node.object);
                        std::string objE159F = std::move(lastExpr_);
                        lastExpr_ = "(intptr_t)(" + objE159F + ")";
                        if (std::getenv("C3_DBG159")) {
                            std::fprintf(stderr,
                                "[DBG159] 159F %s.hWnd -> %s (mod=%s)\n",
                                objIdent.name.c_str(), lastExpr_.c_str(),
                                moduleName_.c_str());
                        }
                        return;
                    }
                }
                // 确定函数名的模块前缀
                std::string sourceMod;
                // Fix 092v: `Common.Version()` — 限定符是**模块名**时以限定模块为准.
                // Common4DLL.bas 与 cVBMAN.cls 都有 Version: lookupModule("Version")
                // 命中 cVBMAN.Version → 前缀取 memSym->sourceModule = "cVBMAN" →
                // vb6_cVBMAN_Version(...) 少了 me 参数 → C2198
                // (cHttpServerResponse.cls 440; 实参已按 Common 版形参正确生成
                // vb6_Common_Version(void**, int)). 这里改用限定符对应的规范模块名.
                std::string modCanon092v;
                {
                    const std::string objL092v = Symbol::toLower(objIdent.name);
                    if (symTab_.moduleScope()) {
                        for (const auto& [k092v, s092v] : symTab_.moduleScope()->symbols()) {
                            if (!s092v || !s092v->isExternal) continue;
                            if (Symbol::toLower(s092v->sourceModule) == objL092v) {
                                modCanon092v = s092v->sourceModule;
                                break;
                            }
                        }
                    }
                    // Fix 092y: 兜底 — 限定符本身就是工程内的**标准模块**名时, 直接
                    // 采用其规范名. 当该模块的公开过程与其它类的成员**全部**同键冲突时
                    // (Common 的 Version/Path 与 cVBMAN 的 Version/Path 同键,
                    // storageKey(Function)=lowerName → defineExternal 先到先得, Common
                    // 的两个成员全被丢弃), 本模块作用域内不存在任何
                    // sourceModule=="Common" 的符号 → 上面的扫描落空 → sourceMod 误取
                    // memSym->sourceModule ("cVBMAN") → vb6_cVBMAN_Version 少 me 参数 →
                    // C2198 (cHttpServerResponse.cls 440 Common.Version()).
                    // 仅对非类模块生效, 不改变 类名.成员 / 窗体名.成员 的现有语义.
                    if (modCanon092v.empty()) {
                        for (const auto& extMod092y : externalModules_) {
                            if (Symbol::toLower(extMod092y) != objL092v) continue;
                            Symbol* extSym092y = symTab_.lookup(extMod092y);
                            if (extSym092y && extSym092y->kind == SymbolKind::Class) break;
                            modCanon092v = extMod092y;
                            break;
                        }
                    }
                }
                if (!modCanon092v.empty()) {
                    sourceMod = (Symbol::toLower(modCanon092v) == Symbol::toLower(moduleName_))
                                ? "" : modCanon092v;
                } else if (memSym->isExternal) {
                    sourceMod = memSym->sourceModule;
                } else {
                    // 同模块调用也允许 Module.Method 语法
                    // 检查object名是否匹配当前模块名
                    std::string modLower = moduleName_;
                    std::transform(modLower.begin(), modLower.end(), modLower.begin(), ::tolower);
                    if (objLower == modLower) {
                        sourceMod = "";  // 同模块, 不需要前缀
                    } else {
                        sourceMod = objIdent.name;  // 假设object名就是模块名
                    }
                }
                // Fix <vbeclipse> rev7: 模块限定路径必须按 **memSym->kind** 决定
                // prop_get_/prop_let_/prop_set_ 前缀, 不能一律用裸成员名。
                //
                // 为什么: 这条路径的前提是"obj 查不到局部变量 ⇒ 它是模块名"。但
                // **过程级局部类变量**恰好两边都查不到 (symTab_ 只有模块作用域,
                // knownClassVars_ 登记在 emit 声明处, 但本行在它之前判过一轮) ——
                // 于是 `l_View.View.hWnd` (l_View 是 `Dim l_View As View`) 里的
                // `.View` 段被当成"View 模块的 View 成员", memSym 命中 View.cls 的
                // `Property Get View() As Object`(kind=PropertyGet), 却不加前缀, 发出
                // `vb6_View_View` → C2065 "未声明的标识符" + C2224 ".hWnd 左侧必须是
                // 结构/联合" (实测 SubClass.c / ucPerspective.c / modSubClass 全线, 200+ 错误)。
                // 属性访问函数在 C 侧一律叫 `vb6_<Cls>_prop_get_<Name>` (见
                // cgen_expr_with.cpp ClassInstance 分支同款判定), 少前缀必不匹配。
                if (std::getenv("C3_DBG_ST") && node.memberName == "CommandBars") {
                    std::cerr << "[ST-CM3] obj=" << objIdent.name << " srcMod=" << sourceMod << std::endl;
                }
                std::string memberProcName = node.memberName;
                if (memSym->kind == SymbolKind::PropertyGet)      memberProcName = "prop_get_" + node.memberName;
                else if (memSym->kind == SymbolKind::PropertyLet) memberProcName = "prop_let_" + node.memberName;
                else if (memSym->kind == SymbolKind::PropertySet) memberProcName = "prop_set_" + node.memberName;
                std::string funcName = cProcName(memberProcName, memSym->access, sourceMod);
                // G3-E2: 模块限定**无参函数**在值上下文里是"调用它、取返回值", 不是取
                //   函数地址。Fix 086 已给裸标识符补过 `()` (cgen_expr_ident_builtin.inc),
                //   这条"模块名.函数名"的路当时漏了 —— 于是 `PDImages.GetActiveImage`
                //   作为接收者时, 外层 `.GetNumOfLayers` 拿到的是函数名而非对象
                //   (实测 PhotoDemon C2039 一族)。callee 上下文由外层 IndexOrCallExpr/
                //   CallStmt 补括注与实参, 这里不重复。
                //
                // 账 (PD 冒烟 2026-12-08, run 47982636404): 旧实现只对**形参表为空**的
                //   Function/PropertyGet 补 `()`; 带 Optional 形参的（如
                //   `UserPrefs.GetThemePath(Optional ByVal ... = False)`）既不补 `()` 也不补
                //   默认值 ⇒ 值上下文拿到的是 `vb6_UserPrefs_GetThemePath` **函数指针**当
                //   BSTR 用，实测返回空串。PhotoDemon 的
                //   `fullThemePath = UserPrefs.GetThemePath & themeFilename` 因此得到空路径
                //   ⇒ 初始主题文件定位失败、整个主题引擎空转（pdThemeColors 随后整片取色
                //   失败）。这里按与类成员裸引用同口径补齐形参：Optional 追加 `_has_=0`，
                //   未给默认值的形参用 0/空串（与 Fix 089h/090am 一致）。
                if (!asCallCallee_ && !std::getenv("C3_NO_BAREFN")
                    && (memSym->kind == SymbolKind::Function
                        || memSym->kind == SymbolKind::PropertyGet)) {
                    const auto& psG3 = memSym->P().params;
                    if (psG3.empty()) {
                        funcName += "()";
                    } else {
                        std::string argListG3;
                        for (const auto& p : psG3) {
                            if (!argListG3.empty()) argListG3 += ", ";
                            std::string defValG3;
                            if (p.hasDefaultValue && !p.defaultValueExpr.empty())
                                defValG3 = p.defaultValueExpr;
                            else
                                defValG3 = defaultValueForParam(p);
                            if (p.isByVal) {
                                argListG3 += defValG3;
                            } else {
                                std::string cTypeG3 = mapType(p.type);
                                if (p.type == Vb6Type::Variant || p.type == Vb6Type::Empty
                                    || p.type == Vb6Type::Null || p.type == Vb6Type::Object)
                                    argListG3 += "&(" + cTypeG3 + "){0}";
                                else
                                    argListG3 += "&(" + cTypeG3 + "){" + defValG3 + "}";
                            }
                        }
                        for (const auto& p : psG3) {
                            if (p.isOptional && !p.isParamArray) argListG3 += ", 0";
                        }
                        funcName += "(" + argListG3 + ")";
                    }
                }
                lastExpr_ = funcName;  // 仅输出函数名, 参数由IndexOrCallExpr添加
                return;
            }
        }
    }
