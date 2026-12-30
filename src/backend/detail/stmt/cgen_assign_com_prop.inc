// cgen_assign_com_prop.inc - visit(AssignmentStmt&) 函数体片段：参数化属性与 COM 写（P25/P25b / 类内 Property Let / COM SetProp / 返回值解封）
// 由 src/backend/stmt/cgen_assign.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 829~1055 行，逐行未改。

    // C30-2: TabStrip 集合链写（`Tabs(i).Caption/Key/Image/Selected`、`SelectedItem.Index`）。
    // 必须排在 tryEmitChainedComWrite 之前：那一枚只认“根是 COM 变量”的默认成员链，
    // 控件根它直接回 false，于是落下面那条通用臂 → `vb6_ComSetProp(vb6_ComCallObject(…))`。
    if (tryEmitTabStripChainWrite(node.target.get(), node.value.get())) {
        return;
    }
    // ---- P25b: 链式 COM 默认属性索引赋值 ---- (实现提取为
    // tryEmitChainedComWrite, 090ae; AssignmentStmt/SetStmt 共用)
    if (tryEmitChainedComWrite(node.target.get(), node.value.get())) {
        return;
    }

    // P25: 参数化COM属性赋值检测: dic.Item(key) = value → vb6_ComSetPropArg
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& callTarget = static_cast<IndexOrCallExpr&>(*node.target);
        if (callTarget.callee && callTarget.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maTarget = static_cast<MemberAccessExpr&>(*callTarget.callee);
            // 检查对象是否是COM变量
            // 第413格: `With client: .ReqHeaders.Item("Authorization") = ...` —— 接收者不是
            // 裸标识符, 而是 **With 成员的 COM 字段** (MiddleWare\client 的 cHttpClient.
            // ReqHeaders As New Dictionary)。旧闸只认 IdentifierExpr ⇒ 落通用路发成
            // `_vb6_with_0->ReqHeaders /* voidptr */->Item(...) = v` = C2223。
            // 判据只问既有唯一出口 classFieldIsComPtr (voidptr 字段表), 不另立名单。
            std::string objExpr;
            bool isComVar = false;
            if (maTarget.object && maTarget.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& objId = static_cast<IdentifierExpr&>(*maTarget.object);
                std::string objLower = objId.name;
                std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
                isComVar = knownObjectVars_.count(objLower) || knownVariantVars_.count(objLower);
                // 也检查前期绑定COM变量
                if (!isComVar) {
                    isComVar = knownTypedComVars_.count(objLower) > 0;
                }
            } else if (maTarget.object
                       && maTarget.object->kind == ASTNodeKind::WithMemberExpr
                       && !withObjectInfoStack_.empty()) {
                const auto& winfo413 = withObjectInfoStack_.back();
                const auto& wm413 = static_cast<const WithMemberExpr&>(*maTarget.object);
                if (winfo413.kind == WithObjKind::ClassInstance && !winfo413.className.empty()
                    && classFieldIsComPtr(winfo413.className, wm413.memberName)) {
                    isComVar = true;
                }
            }
            // FrmStats: `ListView1.ListItems(1).SubItems(1) = value`.  The receiver is
            // a chained IndexOrCallExpr (ListItem from ListItems.Item), not a simple
            // COM variable; without this it falls into the default-member chain and
            // emits vb6_ComSetPropArg(vb6_ComGetObjectProp(item, "SubItems"), NULL,...),
            // so ListView subitem values never get written.
            const bool isListItemSubItems =
                Symbol::toLower(maTarget.memberName) == "subitems"
                && maTarget.object
                && maTarget.object->kind == ASTNodeKind::IndexOrCallExpr;
            if ((isComVar || isListItemSubItems) && !callTarget.positional.empty()) {
                    // 生成: vb6_ComSetPropArg(obj, L"Prop", {pack(arg1),...}, argc, pack(value))
                    emitExpr(*maTarget.object);
                    objExpr = lastExpr_;
                    // `Item` may be a local Variant holding an object (CS Internet
                    // Tools `Set Item = ListView1.ListItems.Add(...)`); COM SetPropArg
                    // wants the IDispatch, not the VARIANT struct by value.
                    if (isVariantSlot(objExpr, maTarget.object.get()))
                        objExpr = "vb6_VariantToObject(&" + objExpr + ")";
                    std::string memberName = maTarget.memberName;
                    // 打包索引参数
                    std::vector<std::string> packedIdxArgs;
                    for (size_t i = 0; i < callTarget.positional.size(); i++) {
                        std::string packFn = comPackExpr(*callTarget.positional[i]);
                        emitExpr(*callTarget.positional[i]);
                        { std::string resolved = resolveComMarkerForPack(packFn); if (!resolved.empty()) lastExpr_ = resolved; }
                        packedIdxArgs.push_back(packArgValue(packFn, lastExpr_, callTarget.positional[i].get()));
                    }
                    int32_t idxArgc = (int32_t)packedIdxArgs.size();
                    std::string idxArgsArray = "(void*[]){";
                    for (int i = 0; i < idxArgc; i++) {
                        if (i > 0) idxArgsArray += ", ";
                        idxArgsArray += packedIdxArgs[i];
                    }
                    idxArgsArray += "}";
                    // 打包值参数并生成调用
                    emitExpr(*node.value);
                    // Fix 160w: RHS 为 WithMemberExpr/COM 成员时解封 (裸对象实参
                    // 送 vb6_ComPack* → C2440) 且避免 marker 泄漏.
                    //
                    // Fix <vbeclipse>: 解封类型必须**由 packer 反推**, 不能恒用
                    // "Variant"。此前固定 resolveComValue("Variant") 得到
                    // vb6_VariantFromComResult(vb6_ComCall(...)) (vb6_VARIANT 结构体),
                    // 紧接着 comPackExpr 又按 inferExprType 选出 BSTR/Double — 载荷与
                    // packer 期望类型不匹配, frmViewSnapshot.frm:106-107
                    //   li.SubItems(1) = .RefId / li.SubItems(2) = .Ratio
                    // → vb6_ComPackBSTR(vb6_VariantFromComResult(...)) C2440
                    //   (无法从 vb6_VARIANT 转换为 const wchar_t* / double, 4 处).
                    // 口径与下方 SetProp 分支的 Fix 110i 一致: packer 决定解封类型。
                    // comPackExpr 必须在 emitExpr 之前求 (它会消费/依赖部分状态),
                    // 故先算 packer 再解封。
                    const std::string packFnVal = comPackExpr(*node.value);
                    std::string valExpr = comMarkerValueForWrite(packFnVal, std::move(lastExpr_));
                    // Fix <vbeclipse> 2026-10-12: 与 SetProp 同一格 —— 右值整枚是
                    // COM 调用结果时先拆堆 VARIANT* (见 comUnpackForPack)。
                     valExpr = comUnpackForPack(packFnVal, valExpr);
                     c_.emitLine("vb6_ComSetPropArg(" + objExpr + ", L\"" + memberName + "\", " +
                                  idxArgsArray + ", " + std::to_string(idxArgc) + ", " +
                                  comPackScalarVsVariant(packFnVal, valExpr) + ");  /* COM SetPropArg */");
                    return;
            }
        }
    }

    // Fix 152e: With 块内 ListBox/ComboBox 的**可索引属性写** —
    //   .ItemData(i) = v / .Selected(i) = v / .List(i) = s
    // target 是 IndexOrCallExpr{callee=WithMemberExpr(.Prop), args}. 通用路径会
    // 走 prop_get 读 (vb6_GetItemData(tempVar) 单参) 再拼 " = value" → C2198 +
    // C2106 (非左值). 这里按 RTL 写函数 (hwnd, idx, value) 直接生成.
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr
        && !withObjectVars_.empty() && !withObjectInfoStack_.empty()) {
        auto& wcCall = static_cast<IndexOrCallExpr&>(*node.target);
        if (wcCall.callee && wcCall.callee->kind == ASTNodeKind::WithMemberExpr
            && !wcCall.positional.empty() && wcCall.named.empty()) {
            const auto& wcInfo = withObjectInfoStack_.back();
            if (wcInfo.kind == WithObjKind::FormControl
                && (wcInfo.ctrlType == FrmControlType::ListBox
                    || wcInfo.ctrlType == FrmControlType::ComboBox)) {
                auto& wcMem = static_cast<WithMemberExpr&>(*wcCall.callee);
                const std::string wcTempVar = withObjectVars_.back();
                std::string wcProp = Symbol::toLower(wcMem.memberName);
                if (wcProp == "itemdata" || wcProp == "selected" || wcProp == "list") {
                    std::string wcIdx = ctrlIndexIntArg(*wcCall.positional[0]);
                    emitExpr(*node.value);
                    // Fix 160w: RHS 为 WithMemberExpr/COM 成员时解封
                    // (.List(i)= → BSTR, .ItemData/.Selected(i)= → Long).
                    if (isComMarker_) resolveComValue(wcProp == "list" ? "BSTR" : "Long");
                    std::string wcVal = std::move(lastExpr_);
                    if (wcProp == "itemdata") {
                        c_.emitLine("vb6_SetItemData((void*)" + wcTempVar + ", " + wcIdx
                                    + ", (int32_t)(" + wcVal + "));  /* With .ItemData(i)= */");
                    } else if (wcProp == "selected") {
                        c_.emitLine("vb6_SetSelected((void*)" + wcTempVar + ", " + wcIdx
                                    + ", " + wcVal + ");  /* With .Selected(i)= */");
                    } else {
                        c_.emitLine("vb6_SetListItem((void*)" + wcTempVar + ", " + wcIdx
                                    + ", " + wrapToBSTR(wcVal, *node.value)
                                    + ");  /* With .List(i)= */");
                    }
                    return;
                }
            }
        }
    }

    // Fix 092u: 当前类内**参数化** Property Let/Set 赋值 —
    //   Extend(Array(A, C)) = Split(...)     (cToolsArray.cls 97, Sub test 内隐式 me)
    // 此前落到通用路径: emitExpr(target) 生成裸名 + 补的 value 占位
    // "Extend(&_arr_1, &(vb6_VARIANT){0})", 再拼 " = <RHS>" → C2106 ("=" 左侧必须
    // 是左值, ToolsArray.c 130). 正确形态是按**写方向**形参表生成
    //   vb6_cToolsArray_prop_let_Extend(me, &Vars, &Value);
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr && isClassModule_) {
        auto& plCall092u = static_cast<IndexOrCallExpr&>(*node.target);
        if (plCall092u.callee && plCall092u.callee->kind == ASTNodeKind::IdentifierExpr
            && !plCall092u.positional.empty() && plCall092u.named.empty()) {
            auto& plId092u = static_cast<IdentifierExpr&>(*plCall092u.callee);
            const std::string plLower092u = Symbol::toLower(plId092u.name);
            // 局部变量 / 当前过程名同名 → 不是属性 (同 642 段规则)
            bool plSkip092u = knownLocalVars_.count(plLower092u) > 0;
            if (!plSkip092u && currentProc_) {
                plSkip092u = (Symbol::toLower(currentProc_->name) == plLower092u);
            }
            if (!plSkip092u) {
                std::vector<ParameterInfo> wp092u;
                bool isSet092u = false;
                bool found092u = findClassMemberWriteParams(moduleName_, plId092u.name,
                                                            false, wp092u);
                Symbol* plSym092u = nullptr;
                if (found092u) {
                    plSym092u = symTab_.lookupModuleByKind(plId092u.name,
                                                           SymbolKind::PropertyLet);
                } else {
                    found092u = findClassMemberWriteParams(moduleName_, plId092u.name,
                                                           true, wp092u);
                    if (found092u) {
                        isSet092u = true;
                        plSym092u = symTab_.lookupModuleByKind(plId092u.name,
                                                               SymbolKind::PropertySet);
                    }
                }
                // 形参数须恰好比括号实参多 1 (末参是 value); 且**不含 Optional 形参** —
                // Optional 在 C 侧另有存在标志参数 (cAsyncSocket 2611:
                // Property Let ThunkPrivateData(pThunk, Optional ByVal Index, ByVal lValue)
                // 的 C 签名是 (me, IUnknown**, int32_t, int32_t, int)), 本路径只按符号表
                // 拼参会 C2198 → 这类仍交给原有 prop_get_ 重写路径 (Pattern C/D2) 处理.
                bool hasOptional092u = false;
                for (const auto& pOpt092u : wp092u) {
                    if (pOpt092u.isOptional) { hasOptional092u = true; break; }
                }
                if (found092u && plSym092u && !hasOptional092u
                    && wp092u.size() == plCall092u.positional.size() + 1) {
                    const std::string tmp092u = "_pv" + std::to_string(tempCounter_++) + "_";
                    std::string args092u;
                    int slot092u = 0;
                    auto pushArg092u = [&](Expr* argNode, const ParameterInfo& pi) {
                        emitExpr(*argNode);
                        std::string argExpr = std::move(lastExpr_);
                        std::string one092u;
                        if (pi.type == Vb6Type::Variant) {
                            if (pi.isByVal) {
                                // 装箱走 boxToVariant 这一权威 (按 VB 类型选档)
                                one092u = boxToVariant(argNode, argExpr);
                            } else {
                                // ByRef Variant 需可寻址: 先落到栈变量再取址
                                // (复合字面量 {Variant值} 触发 C2440)
                                std::string tv = tmp092u + std::to_string(slot092u++);
                                c_.emitLine("vb6_VARIANT " + tv + " = vb6_VariantFromValue("
                                            + argExpr + ");");
                                one092u = "&" + tv;
                            }
                        } else if (pi.type == Vb6Type::String && isVariantSlot(argExpr, nullptr)) {  // P1.3: ast 不可得 (argExpr 距 emitExpr 超 5 行)
                            one092u = wrapToBSTR(argExpr, *argNode);
                        } else if (!pi.isByVal) {
                            // ByRef 非 Variant 形参: 简单标识符直接取址; 函数结果 /
                            // 字段链等非左值先落栈变量再取址 — 否则 &<非左值> C2102
                            // (cAsyncSocket 2395: &vb6_BSTR_Concat(...)).
                            bool simple092u = !argExpr.empty()
                                && ((argExpr[0] >= 'a' && argExpr[0] <= 'z')
                                    || (argExpr[0] >= 'A' && argExpr[0] <= 'Z')
                                    || argExpr[0] == '_')
                                && argExpr.find('(') == std::string::npos
                                && argExpr.find("->") == std::string::npos
                                && argExpr.find('.') == std::string::npos
                                && argExpr.find(' ') == std::string::npos;
                            if (simple092u) {
                                one092u = "&" + argExpr;
                            } else {
                                std::string tv = tmp092u + std::to_string(slot092u++);
                                c_.emitLine(mapType(pi.type) + " " + tv + " = "
                                            + (isVariantSlot(argExpr, argNode)
                                                   ? "vb6_VariantToLong(" + argExpr + ")"
                                                   : argExpr) + ";");
                                one092u = "&" + tv;
                            }
                        } else if ((pi.type == Vb6Type::Long || pi.type == Vb6Type::Integer
                                    || pi.type == Vb6Type::Byte)
                                   && isVariantSlot(argExpr, argNode)) {
                            // 账 #305 第四百五刀: ByVal 整数形参收一个 Variant 实参时补显式拆箱。
                            // 索引 Property Let 的值参 (McListBox.ctl `Property Let SBValue(ByVal eBar
                            // As EFSScrollBarConstants, ByVal iValue As Long)`, :3283) 常接 `IIf(...,0,
                            // m_SelItem)` —— 两枝 Integer/Long 混型 → C3 发 vb6_IIfVariant (Variant),
                            // 直塞 int32_t 形参 → C2440。与 String/Variant 分支同一门 (isVariantSlot)。
                            one092u = "vb6_VariantToLong(" + argExpr + ")";
                        } else {
                            one092u = argExpr;
                        }
                        if (!args092u.empty()) args092u += ", ";
                        args092u += one092u;
                    };
                    for (size_t ai = 0; ai < plCall092u.positional.size(); ai++) {
                        pushArg092u(plCall092u.positional[ai].get(), wp092u[ai]);
                    }
                    pushArg092u(node.value.get(), wp092u.back());
                    c_.emitLine(cProcName((isSet092u ? "prop_set_" : "prop_let_")
                                              + plId092u.name,
                                          plSym092u->access, moduleName_)
                                + "((void*)me, " + args092u
                                + ");  /* Property Let/Set (param, own class) */");
                    return;
                }
            }
        }
    }

    // P6.4+: 类模块对象 (默认实例或类变量) 的 **参数化** Property Let/Set 赋值:
    //   cTT.EnableTooltips(cmdButtonInPic) = Not cTT.EnableTooltips(cmdButtonInPic)
    // target 是 IndexOrCallExpr{callee=MemberAccess(obj, Prop), args}. 通用路径会
    // 先按 prop_get 生成读调用再拼 " = value" → C2106 (非左值). 这里按**写方向**
    // 形参表直接生成 vb6_cX_prop_let_Prop(<obj>, <形参...>, <value>, <has标志...>).
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& plCallDef = static_cast<IndexOrCallExpr&>(*node.target);
        if (plCallDef.callee && plCallDef.callee->kind == ASTNodeKind::MemberAccessExpr
            && !plCallDef.positional.empty()) {
            auto& plMaDef = static_cast<MemberAccessExpr&>(*plCallDef.callee);
            if (plMaDef.object && plMaDef.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& plObjDef = static_cast<IdentifierExpr&>(*plMaDef.object);
                const std::string plObjLowerDef = Symbol::toLower(plObjDef.name);
                // 类解析: 默认实例 (裸类名) → 注册 + 访问器; 已知类变量 → 类名
                std::string plClsDef = registerDefaultInstanceClass(plObjDef.name);
                if (plClsDef.empty()) {
                    auto itClsDef = knownClassVars_.find(plObjLowerDef);
                    if (itClsDef != knownClassVars_.end()) plClsDef = itClsDef->second;
                }
                if (!plClsDef.empty()) {
                    // 写方向形参表 (Let 优先, Set 兜底)
                    std::vector<ParameterInfo> wpDef;
                    bool isSetDef = false;
                    Symbol* plSymDef = nullptr;
                    if (findClassMemberWriteParams(plClsDef, plMaDef.memberName, false, wpDef)) {
                        plSymDef = symTab_.lookupModuleByKind(plMaDef.memberName, SymbolKind::PropertyLet);
                    } else if (findClassMemberWriteParams(plClsDef, plMaDef.memberName, true, wpDef)) {
                        isSetDef = true;
                        plSymDef = symTab_.lookupModuleByKind(plMaDef.memberName, SymbolKind::PropertySet);
                    }
                    bool plOwnsDef = false;
                    if (plSymDef) {
                        std::string propModDef = plSymDef->isExternal ? plSymDef->sourceModule : plClsDef;
                        std::string propModLowerDef = Symbol::toLower(propModDef);
                        std::string clsLowerDef = Symbol::toLower(plClsDef);
                        plOwnsDef = (propModLowerDef == clsLowerDef);
                    }
                    if (plOwnsDef && wpDef.size() == plCallDef.positional.size() + 1) {
                        // 函数名 (按类内声明拼写规范化)
                        std::string srcModDef = plSymDef->isExternal ? plSymDef->sourceModule : plClsDef;
                        std::string fnDef = cProcName(
                            (isSetDef ? "prop_set_" : "prop_let_")
                                + canonicalClassMemberName(srcModDef, plMaDef.memberName),
                            plSymDef->access, srcModDef);
                        std::string objDef;
                        // Fix 152c: 放置于窗体的 UserControl 实例 (如 VBFlexGrid1)
                        // 的**参数化属性写** (VBFlexGrid1.TextMatrix(i,11,..) = "...").
                        // 裸 emitExpr(*plMaDef.object) 只输出控件名 (C 里无声明) →
                        // C2065。this 应取宿主窗口实例, 与 Fix 133y / 读取路径一致。
                        auto itUCdef = knownUserControlCtrlVars_.find(plObjLowerDef);
                        if (itUCdef != knownUserControlCtrlVars_.end()) {
                            auto itCtrlDef = knownFormControls_.find(plObjLowerDef);
                            std::string hwndArgDef = (itCtrlDef != knownFormControls_.end())
                                ? makeCtrlHwndArg(plObjLowerDef, itCtrlDef->second)
                                : ("vb6_hwnd_" + cIdent(plObjDef.name));
                            objDef = "(vb6_cls_" + cIdent(itUCdef->second)
                                   + "*)vb6_UC_InstanceOf(" + hwndArgDef + ")";
                        } else if (!defaultInstanceClassName(plObjDef.name).empty()) {
                            objDef = "vb6_cls_" + cIdent(plClsDef) + "_Default()";
                        } else {
                            emitExpr(*plMaDef.object);
                            objDef = std::move(lastExpr_);
                        }
                        // 逐形参打包 (含末参 value), 与 Fix 092u pushArg092u 规则一致
                        const std::string tmpDef = "_pv" + std::to_string(tempCounter_++) + "_";
                        std::string argsDef = objDef;
                        int slotDef = 0;
                        auto pushArgDef = [&](Expr* argNode, const ParameterInfo& pi) {
                            // Fix 143: 形参是对象类型 (Object/Control) 且实参是窗体控件
                            // 标识符时, 抑制默认属性解析, 传控件句柄引用而非默认属性值.
                            // 否则 ByRef Object 实参 (如 cTT.EnableTooltips(cmdButtonInPic))
                            // 会取到 Caption BSTR 指针, 被调方 *objControl 读到字符串指针
                            // 当对象 → 访问 hWnd 崩溃 (0xC000041D). 与 arg_emit.inc 的
                            // Fix 090q 同源.
                            bool savedSuppressDef143 = suppressDefaultProp_;
                            if (static_cast<Vb6Type>(static_cast<uint16_t>(pi.type)
                                    & ~static_cast<uint16_t>(Vb6Type::Array)) == Vb6Type::Object
                                && argNode && argNode->kind == ASTNodeKind::IdentifierExpr) {
                                std::string idLower143 = Symbol::toLower(
                                    static_cast<IdentifierExpr&>(*argNode).name);
                                if (knownFormControls_.count(idLower143)
                                    || knownWithEventsCtrlVars_.count(idLower143)) {
                                    suppressDefaultProp_ = true;
                                }
                            }
                            emitExpr(*argNode);
                            suppressDefaultProp_ = savedSuppressDef143;
                            std::string argExpr = std::move(lastExpr_);
                            std::string oneDef;
                            // Fix 264: `p.type == Variant` 有**两种**槽 —— 真 Variant 槽,
                            // 和**工程类槽** (类名被折成 Variant, 真名只留在 typeRefName,
                            // 类模块发的是 vb6_cls_X*)。后者装箱成 vb6_VARIANT 与形参声明的
                            // vb6_cls_X* ABI 不符 ⇒ C2440 "无法从 vb6_VARIANT 转换为 vb6_cls_X*"。
                            // 判据用 cParamClassPtrType (走 mapTypeRef, 与定义侧同一份映射),
                            // 与 Fix 251 (cgen_util_comwrite.cpp 的同一格) 同口径、同一理由。
                            //   实测 ComCtlsDemo LvwListItem.cls:345
                            //   `ShadowListView.FListItemGroup(PropIndex) = Value`
                            //   (`Property Let Group(ByVal Value As LvwGroup)`, LvwListItem.c:501)。
                            const std::string clsSlotDef264 = cParamClassPtrType(pi);
                            if (!clsSlotDef264.empty()) {
                                if (pi.isByVal) {
                                    oneDef = deliverToClassSlot(clsSlotDef264, argExpr);
                                } else {
                                    std::string tv = tmpDef + std::to_string(slotDef++);
                                    c_.emitLine(clsSlotDef264 + " " + tv + " = "
                                                + deliverToClassSlot(clsSlotDef264, argExpr) + ";");
                                    oneDef = "&" + tv;
                                }
                            } else if (pi.type == Vb6Type::Variant) {
                                if (pi.isByVal) {
                                    // 同上: 装箱走 boxToVariant 权威
                                    oneDef = boxToVariant(argNode, argExpr);
                                } else {
                                    std::string tv = tmpDef + std::to_string(slotDef++);
                                    c_.emitLine("vb6_VARIANT " + tv + " = "
                                                + boxToVariant(argNode, argExpr) + ";");
                                    oneDef = "&" + tv;
                                }
                            } else if (pi.type == Vb6Type::String && isVariantSlot(argExpr, nullptr)) {  // P1.3: ast 不可得 (argExpr 距 emitExpr 超 5 行)
                                oneDef = wrapToBSTR(argExpr, *argNode);
                            } else if (pi.type == Vb6Type::String && pi.isByVal && argNode
                                       && isScalarImplicitStr159(inferExprType(*argNode))) {
                                // Fix 159-B: ByVal String 形参收到**日期/数值**实参 —
                                // VB6 按 CStr 隐式转换, 此前只在实参是 vb6_VARIANT 时才
                                // wrapToBSTR, 标量/日期实参裸拼 → C2440 "double→BSTR".
                                //   UserEditingForm.frm: `TextMatrix(i,3) = DateAdd("d",i,Now())`
                                //   MainForm.frm:        `EditText = ComboCalendarValue`
                                // 仅收标量族 (Date/Double/Single/Long/Integer/Byte/Boolean/
                                // Currency), Object/Variant/String 一律不介入 (走原路径).
                                oneDef = wrapToBSTR(argExpr, *argNode);
                            } else if (!pi.isByVal) {
                                bool simpleDef = !argExpr.empty()
                                    && ((argExpr[0] >= 'a' && argExpr[0] <= 'z')
                                        || (argExpr[0] >= 'A' && argExpr[0] <= 'Z')
                                        || argExpr[0] == '_')
                                    && argExpr.find('(') == std::string::npos
                                    && argExpr.find("->") == std::string::npos
                                    && argExpr.find('.') == std::string::npos
                                    && argExpr.find(' ') == std::string::npos;
                                if (simpleDef) {
                                    oneDef = "&" + argExpr;
                                } else {
                                    std::string tv = tmpDef + std::to_string(slotDef++);
                                    c_.emitLine(mapType(pi.type) + " " + tv + " = " + argExpr + ";");
                                    oneDef = "&" + tv;
                                }
                            } else {
                                oneDef = argExpr;
                            }
                            argsDef += ", " + oneDef;
                        };
                        for (size_t ai = 0; ai < plCallDef.positional.size(); ai++) {
                            pushArgDef(plCallDef.positional[ai].get(), wpDef[ai]);
                        }
                        pushArgDef(node.value.get(), wpDef.back());
                        // _has_ 标志: 可选形参逐一追加 (出现在括号实参中 → 1, 否则 0)
                        for (size_t oi = 0; oi < wpDef.size(); oi++) {
                            const auto& poDef = wpDef[oi];
                            if (!poDef.isOptional) continue;
                            int hasFlagDef = (oi < plCallDef.positional.size()) ? 1 : 0;
                            if (oi + 1 == wpDef.size()) hasFlagDef = 1;  // value 形参必提供
                            argsDef += ", " + std::to_string(hasFlagDef);
                        }
                        c_.emitLine(fnDef + "(" + argsDef + ");  /* class prop_let_ (default-instance/class obj) */");
                        return;
                    }
                }
            }
        }
    }

    // 第一百八十六刀 (账 #305 站F 写侧): 多入口参数写在视图上 —— `x.Item(3) = "a"`。
    // 目标 = IndexOrCallExpr{callee = MemberAccessExpr(视图, 成员), args}; 通用路把它
    // 按普通左值发成 **Get 槽** (`x.vtbl->Item(x.obj, 3) = …`) ⇒ cl C2106。写席是
    // `put_` 那一档, 形参数 = 下标实参 + 值。两问都先问出来: ① 槽末形参的 C 类型
    // (唯一槽表) ② 值那一头同型吗 —— 只有都成立才换路, 否则原样落回 (不掩盖)。
    if (node.target && node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& ioc186 = static_cast<IndexOrCallExpr&>(*node.target);
        if (ioc186.callee && ioc186.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& ma186 = static_cast<MemberAccessExpr&>(*ioc186.callee);
            if (ma186.object && ma186.object->kind == ASTNodeKind::IdentifierExpr) {
                // 两问都**先问再发码**: 命中才求值接收者/下标/右值。
                // 旧写法是「先 emit 接收者再问」—— 落回时那一发已经求过值, 于是 `Dim As New`
                // 的变量多出一行自实例化 (实测 tests/b190_memberarray 清单 +360 字节)。
                const std::string recvName186 = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*ma186.object).name);
                const std::string wantLast186 = legacyViewSetterLastParamCType(
                    recvName186, ma186.memberName, ProcKind::PropertyLet, ioc186.positional.size());
                if (!wantLast186.empty()
                    && mapType(inferExprType(*node.value)) == wantLast186) {
                    const bool savedVd186 = suppressVirtDispatch_;
                    suppressVirtDispatch_ = true;
                    emitExpr(*ma186.object);
                    suppressVirtDispatch_ = savedVd186;
                    const std::string obj186 = std::move(lastExpr_);
                    std::vector<std::string> argExprs186;
                    for (auto& a186 : ioc186.positional) {
                        emitExpr(*a186);
                        argExprs186.push_back(std::move(lastExpr_));
                    }
                    emitExpr(*node.value);
                    std::string val186 = std::move(lastExpr_);
                    const std::string call186 = legacyViewSetterCallExpr(
                        obj186, ma186.memberName, val186, wantLast186,
                        ProcKind::PropertyLet, argExprs186);
                    if (!call186.empty()) {
                        c_.emitLine(call186 + ";  /* Property Let (视图直传参槽) */");
                        return;
                    }
                }
            }
        }
    }

    // ============================================================
    // C30-7: `rst!Field = value` —— Recordset 字段写。
    // DictionaryAccessExpr 的 emit 只产出 vb6_DictAccess(obj, L"F")，那是**函数调用**，
    // 后面拼上 " = ...;" 必然 C2106（左值要求）。真实例程实测：
    //   D:\vb_yqt4qPac\数据库\财务接口程序源码\…\diskinterface.vbp
    //   78 个 C 错误里 51 个是这条。VB6 语义是 rst.Fields("F").Value = v，
    // 故改发 RTL 的 vb6_DictAssign（内部 Fields→Item→SetProp("Value")）。
    // ============================================================
    if (node.target && node.target->kind == ASTNodeKind::DictionaryAccessExpr && node.value) {
        auto& daC307 = static_cast<DictionaryAccessExpr&>(*node.target);
        // comPackExpr 必须在 emitExpr 之前求（它会消费/依赖部分 cgen 状态）
        std::string packC307 = comPackExpr(*node.value);
        emitExpr(*daC307.object);
        std::string objC307 = std::move(lastExpr_);
        emitExpr(*node.value);
        std::string valC307 = std::move(lastExpr_);
        valC307 = comMarkerValueForWrite(packC307, valC307);
        valC307 = comUnpackForPack(packC307, valC307);
        c_.emitLine("vb6_DictAssign(" + objC307 + ", L\"" + escapeWideCString(daC307.key)
                    + "\", " + packC307 + "(" + valC307 + "));  /* Recordset !Field write */");
        return;
    }

    // Fix 170: 目标是 VB6 **整体数组** (`A() = expr`, 空括号) —— emit 期间置
    // wholeArrayLvalue_, 让 IndexOrCallExpr 发数组载体 (vb6_SafeArray1D*) 而不是
    // VB6_SA_AT(elem, A, 0)。值语义侧用 tgtIsWholeArray170 决定右侧是否需要深拷贝。
    bool tgtIsWholeArray170 = isWholeArrayRef(node.target.get());
    wholeArrayLvalue_ = tgtIsWholeArray170;
    // 左值求值期间关掉虚表派发 (ai/022 B08e-4 站点⑭: Pattern C/D2 要对这段文本做
    // `prop_get_` -> `prop_let_` 的字符串级改写, 派发表达式会被换成表里不存在的槽字段)
    const bool savedVirtLhs = suppressVirtDispatch_;
    suppressVirtDispatch_ = true;
    // 第396格: 只有这一小段是左值求值 —— As New 惰性实例化的三元不是左值, 目标期必须让位;
    //   右值 (本行之后 emit 的 value) 照旧按读点惰性实例化。
    const bool savedMemberLvalue = memberLvalue_;
    memberLvalue_ = true;
    emitExpr(*node.target);
    memberLvalue_ = savedMemberLvalue;
    suppressVirtDispatch_ = savedVirtLhs;
    std::string target = std::move(lastExpr_);
    wholeArrayLvalue_ = false;

    // 晚绑定对象临时值的属性写：`Col.Item(i).Text = s` / `Col.Item(i).Icon = n`。
    // Item 返回 void* 项目对象，C 侧不是结构体成员左值 —— 走 IDispatch SetProp。
    if (target.find("vb6_clsFastCollection_Item(") != std::string::npos
        && node.target && node.target->kind == ASTNodeKind::MemberAccessExpr) {
        const size_t p0 = target.find("vb6_clsFastCollection_Item(");
        int depth = 0; size_t p1 = p0;
        for (; p1 < target.size(); ++p1) {
            if (target[p1] == '(') ++depth;
            else if (target[p1] == ')') { if (--depth == 0) break; }
        }
        if (p1 < target.size()) {
            const std::string objLb = target.substr(p0, p1 - p0 + 1);
            const std::string memLb = static_cast<MemberAccessExpr&>(*node.target).memberName;
            emitExpr(*node.value);
            const std::string valLb = std::move(lastExpr_);
            c_.emitLine("vb6_ComSetProp((void*)" + objLb + ", L\"" + escapeWideCString(memLb)
                        + "\", vb6_ComPackValue(" + valLb + "));  /* late-bound item property write */");
            return;
        }
    }

    // COM属性赋值检测 (P6.2): obj.Property = value → vb6_ComSetProp(obj, L"Property", pack(value))
    if (isComMarker_) {
        isComMarker_ = false;
        std::string objExpr = std::move(comObjExpr_);
        std::string memberName = std::move(comMemberName_);
        // blade-458: WebView2 property put through raw vtable (put slot is
        // getter slot + 1; the companion typelib only keeps the getter sig).
        if (isEarlyBoundCom_ && earlyBoundSym_ && isRawVtableSymbol(earlyBoundSym_)) {
            const Symbol* putSym = earlyBoundSym_;
            if (emitRawVtablePropPutStmt(putSym, objExpr, memberName, *node.value)) {
                earlyBoundSym_ = nullptr;
                isEarlyBoundCom_ = false;
                return;
            }
        }
        // P20-40: StatusBar 原生复刻的**链式写** `StatusBar1.Panels(i).Prop = v`。
        // 必须在 vb6_ComSetProp 之前截住 —— 走 COM 就是拿 HWND 当 IDispatch 去
        // PutProp, 链接都过、运行静默无效 (读那边早已改道, 写这边漏了就只错一半)。
        {
            std::string sbMem = memberName;
            std::transform(sbMem.begin(), sbMem.end(), sbMem.begin(), ::tolower);
            std::string sbHwnd, sbIdx;
            std::string sbFn = statusBarPanelWriteFn(objExpr, sbMem, &sbHwnd, &sbIdx);
            if (!sbFn.empty()) {
                emitExpr(*node.value);
                std::string sbVal = std::move(lastExpr_);
                c_.emitLine(sbFn + "((void*)" + sbHwnd + ", " + sbIdx + ", " + sbVal + ");"
                            "  /* StatusBar Panels write */");
                return;
            }
        }
        /* Fix 294: `With UserControl ... .Extender.<成员> = v` 的对象修正 (纯属性赋值)。
           裸 `Extender` 标识符早就认得 (cgen_expr_ident_builtin.inc:234 →
           `(&vb6_UserControl_Extender)`, Fix 221); With 形态下 `.Extender` 走成员
           访问, 于是发成
               vb6_ComSetProp(vb6_ComGetObjectProp(_vb6_with_N, L"Extender"), L"Height", …)
           而 `_vb6_with_N = (void*)vb6_UserControl_hWnd` 是 **HWND 不是 IDispatch**
           ⇒ 取不到对象 ⇒ 整条写入静默丢弃(不报错)。ToolBar.ctl:1185 /
           MonthView.ctl:634 算自己的"自然高度"就走这条。

           把**属性赋值**这一种形态的对象换成那个同步伪结构, 让它落进既有的
           vb6_UC_IsExtender / vb6_UC_ExtenderField 通道 (Fix 168), 直接写
           vb6_Extender_Height。

           **只管赋值, 不碰方法**: Extender 上还有 SetFocus/ZOrder/Drag/Move/
           DataChanged, 它们走调用路径; 之前在 RTL 侧无条件把这个伪结构递出去,
           它们拿它进 vb6_ComCall → Invoke, 实测直接 C0000374 堆损坏。
           名单与 RTL `vb6_UC_ExtenderField` (uc_controls.c) 一一对应, 其余成员
           (DataChanged 之类不是 RTL 全局的) 照旧落回 COM 分支。 */
        {
            size_t g0 = objExpr.find("vb6_ComGetObjectProp(");
            if (g0 != std::string::npos && objExpr.find("L\"Extender\"", g0) != std::string::npos) {
                std::string memLow = memberName;
                std::transform(memLow.begin(), memLow.end(), memLow.begin(), ::tolower);
                static const struct { const char* vb; } kExtProps[] = {
                    { "left" }, { "top" }, { "width" }, { "height" }, { "align" },
                    { "visible" }, { "dragmode" }, { "helpcontextid" },
                    { "whatsthishelpid" }, { "tag" }, { "tooltiptext" },
                };
                bool known = false;
                for (const auto& ep : kExtProps) if (memLow == ep.vb) { known = true; break; }
                if (known) {
                    size_t lp = objExpr.find('(', g0);
                    size_t comma = (lp == std::string::npos) ? std::string::npos
                                                             : objExpr.find(',', lp);
                    std::string target = (comma == std::string::npos)
                        ? std::string() : objExpr.substr(lp + 1, comma - lp - 1);
                    std::string tLow = target;
                    std::transform(tLow.begin(), tLow.end(), tLow.begin(), ::tolower);
                    // 目标必须是 With 变量, 别把别的东西也劫持过来
                    if (tLow.rfind("vb6_with_", 0) == 0 || tLow.rfind("_vb6_with_", 0) == 0
                        || tLow.rfind("vb6_ext_", 0) == 0 || tLow.rfind("_vb6_ext_", 0) == 0) {
                        objExpr = "(&vb6_UserControl_Extender)";
                    }
                }
            }
        }
        // VB6: `o.Prop = Nothing` (不带 Set 关键字) 也走 DISPATCH_PROPERTYPUTREF,
        // 落 Property Set。oracle 实测 (真 VB6 6.00.9782):
        //   uc.X = 5 → LET   Set uc.X = obj → SET   Set uc.X = Nothing → SET
        //   uc.X = Nothing → SET   uc.X = Empty → LET   uc.X = obj → LET
        // 分流依据是**调用形态**而不是"值是不是对象"—— 所以这里不能按普通 PUT 发。
        if (node.value && node.value->kind == ASTNodeKind::LiteralExpr
            && static_cast<LiteralExpr&>(*node.value).literalKind == LiteralKind::Nothing) {
            c_.emitLine("vb6_ComSetRef(" + objExpr + ", L\"" + memberName
                        + "\", NULL);  /* COM SetRef Nothing (no Set keyword) */");
            return;
        }
        emitExpr(*node.value);
        std::string valExpr = std::move(lastExpr_);
        std::string packFn = comPackExpr(*node.value);
        // Fix 110i: 右侧本身也是 COM 属性读 (obj.Prop = other.Prop) 时, emitExpr 只
        // 留下对象表达式, 成员名还挂在 comMemberName_ 上 — 不消费就整体丢失
        // (Value = oPC.Min → vb6_ComPackDouble(me->oPC))。账 #260: 那张「packer →
        // 解封类型」的表收进 comMarkerValueForWrite 一处 (With 那一支以前没问它,
        // 就是同一格只接了一半)。
        valExpr = comMarkerValueForWrite(packFn, valExpr);
        // Fix <vbeclipse> 2026-10-12: 右值整枚是 COM 调用结果时先拆堆 VARIANT* (见
        // comUnpackForPack 的说明) —— 不拆则 vb6_ComPackValue(void*) 会把堆 VARIANT
        // 当 IDispatch 去 AddRef ⇒ AV。
        valExpr = comUnpackForPack(packFn, valExpr);
        // §11.283 (第三百零一刀): 写语境的 91 收口 —— 真机 P339 E18/E19:
        //   nObj.P = 1        ⇒ **91**（接收者 Nothing）
        //   nObj.P = Boom()   ⇒ **5**（**右值先求值**，右值出错后整条语句作废，不是 91）
        // 所以必须是「先算右值，再看接收者」这个次序。旧形直接把接收者递给
        // vb6_ComSetProp ⇒ 两句都静默（E18 err=0）。只对**裸静态对象变量**接闸
        // （别的接收者形态会重复求值，未量）。
        {
            const std::string lowW283 = Symbol::toLower(objExpr);
            const bool bare283 = !lowW283.empty()
                && lowW283.find_first_not_of("abcdefghijklmnopqrstuvwxyz0123456789_")
                       == std::string::npos;
            // 宿主伪对象（控件/窗体句柄）不是「可能没设」的那种变量：它们的句柄建好就在，
            // 接闸只改形状不改行为，还会把 tv/tb 两枚 EMITC-SHAPE 针顶红 —— 排除。
            if (bare283 && knownObjectVars_.count(lowW283)
                && !knownFormControls_.count(lowW283) && !hostPseudoIsObject(lowW283)) {
                c_.emitLine("{ const int32_t _ew = vb6_ErrSerial(); void* _wv = " + comPackScalarVsVariant(packFn, valExpr) +
                             "; if (!(void*)" + objExpr +
                             ") { if (vb6_ErrSame(_ew)) vb6_ErrRaiseNumber(91); } else"
                             " if (vb6_ErrSame(_ew)) vb6_ComSetProp((void*)" + objExpr +
                             ", L\"" + memberName + "\", _wv); }  /* COM SetProp (对象接收者 91 闸) */");
                return;
            }
        }
        c_.emitLine("vb6_ComSetProp(" + objExpr + ", L\"" + memberName + "\", " +
                     comPackScalarVsVariant(packFn, valExpr) + ");  /* COM SetProp */");
        return;
    }

    emitExpr(*node.value);
    // COM属性值: 如果右侧是COM属性, 根据目标变量类型解析为适当C类型
    if (isComMarker_) {
        // 推断目标变量类型, 用于COM值解封
        std::string unpackHint;
        if (node.target->kind == ASTNodeKind::IdentifierExpr) {
            auto& idExpr = static_cast<IdentifierExpr&>(*node.target);
            std::string lower = idExpr.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // 从已知变量集合推断类型
            if (knownLongPtrVars_.count(lower)) unpackHint = "LongPtr";
            else if (knownLongVars_.count(lower)) unpackHint = "Long";
            else if (knownDoubleVars_.count(lower)) unpackHint = "Double";
            else if (knownObjectVars_.count(lower)) unpackHint = "Object";
            else if (knownBstrVars_.count(lower)) unpackHint = "BSTR";
            else if (knownVariantVars_.count(lower)) unpackHint = "Variant";
        }
        // Fix 110d: 目标是数组/UDT 字段元素 (VB6_SA_AT(<C类型>, ...)) 时,
        // 从生成的目标表达式文本推断元素 C 类型 — 否则裸 vb6_ComCall (void*)
        // 会直接赋给 float/int32_t/BSTR 元素 → C2440.
        // 例: Values(i - 1) = cValues.Item(i) (ucTreeMaps.ctl)
        //   → VB6_SA_AT(float, _vb6_with_0->Values, ...) = vb6_ComCall(...) C2440
        // Fix 110r: 前缀长度修正 — "VB6_SA_AT(" 是 10 字符 (此前误写 11),
        // 导致本块实际从未命中 (out-v13 ucTreeMaps.c 326/336 残留 C2440).
        if (unpackHint.empty() && target.compare(0, 10, "VB6_SA_AT(") == 0) {
            const size_t comma = target.find(',');
            if (comma != std::string::npos && comma > 10) {
                std::string elemC = target.substr(10, comma - 10);
                while (!elemC.empty() && elemC.back() == ' ') elemC.pop_back();
                if (elemC == "float" || elemC == "double") unpackHint = "Double";
                else if (elemC == "BSTR") unpackHint = "BSTR";
                else if (elemC == "int16_t" || elemC == "int32_t" || elemC == "uint8_t"
                         || elemC == "LONG") unpackHint = "Long";
            }
        }
        // Fix 222: 目标是 **UDT 字段** (`VB6_SA_AT(vb6_type_<Udt>, arr, i).Field` 或
        // With 块内的 `<UdtWith>.Field`) 时, 上面那条按"元素 C 类型"的判据帮不上忙 ——
        // 它看到的是 `vb6_type_ShadowBandStruct` 这个**结构体**名, 不是标量 C 类型,
        // 于是 unpackHint 留空 → resolveComValue 取默认 BSTR → 整族字段一律发成
        // `vb6_ComGetStringProp` (BSTR), 赋给 Single/Boolean/enum-Long/Variant 字段
        // 全是 C2440。
        // 实测 ComCtlsDemo PPCoolBarBands.pag:585-604 (属性页 ApplyChanges 把
        // `PropertyPage.SelectedControls(0).Bands(i)` 的每个成员抄进
        // `PropShadowBands(i)`, 24 个字段 × 两条循环分支 = 48 处 C2440;
        // CoolBar/StatusBar/PPToolBar* /PPTabStrip* 各页同一形状, 合计 120 处)。
        // 字段的声明类型问 inferUdtFieldVb6Type —— 那是 UDT 字段类型的既有唯一出口
        // (cgen_util_type.cpp 的 inferExprType 也问它), 不另抄一份成员类型表。
        if (unpackHint.empty()) {
            switch (inferUdtFieldVb6Type(node.target.get(), nullptr)) {
                case Vb6Type::String:                       unpackHint = "BSTR";    break;
                case Vb6Type::Long:
                case Vb6Type::Byte:
                case Vb6Type::Error:                        unpackHint = "Long";    break;
                case Vb6Type::Integer:
                case Vb6Type::Boolean:                      unpackHint = "Int";     break;
                case Vb6Type::Single:                       unpackHint = "Single";  break;
                case Vb6Type::Double:                       unpackHint = "Double";  break;
                case Vb6Type::LongPtr:                      unpackHint = "LongPtr"; break;
                case Vb6Type::Object:                       unpackHint = "Object";  break;
                case Vb6Type::Variant:                      unpackHint = "Variant"; break;
                default: break;   // 其余 (Empty/Null/Date/Currency/…/Unknown) 维持原默认
            }
        }
        // Fix <vbeclipse> 2026-10-12 (账 #257 第八层): 上面两轮都没答案时问 inferExprType。
        // 前两轮的覆盖面是「knownXxxVars_ 里登记过的局部/模块变量」与「UDT 字段」,
        // 而 **本过程的返回变量** (`Function Count() As Long` 里的 `Count = o.Count` →
        // C 侧 `vb6_ret_Count`) 两边都不在 —— 前两轮都答空, 空串传到 resolveComValue
        // 会落到最后的 else 默认档 **BSTR**:
        //   int32_t vb6_ret_Count = vb6_ComGetStringProp(me->PropListImage, L"Count");
        // 即把 BSTR **指针**当整数 (实际值 0 转出来是 "0" 这个非空指针) ⇒ 截断成大整数
        // ⇒ `If ListImages.Count > 0` 恒真 ⇒ 误触发 Err.Raise 35611
        // ("Property is read-only if image list contains images") ⇒ 未处理 ⇒ 进程退出。
        // 实测 (ImageList.ctl 的 Property Let ImageWidth/ImageHeight; 同族还有
        // SbrPanels_prop_get_Count)。最小复现 3 行 (.temp/tof/t4.bas):
        //   Public Function Cnt(o As Object) As Long : Cnt = o.Count
        // 探针实测: target=[vb6_ret_Cnt] hint=[] udtFld=Unknown inferExpr=Long(3)。
        // 只接能明确映射的那几档到 hint 表 (342-353) 认得的字面; 其余 (含 Unknown /
        // Date / Currency / Empty) 维持原默认 —— 猜错会把 void* 目标发成
        // vb6_ComGetDoubleProp 那种 C2440, 而不检查只是保持今天的形状。
        // ⚠ 只对 **IdentifierExpr 目标** 开这一轮: inferExprType 的 MemberAccessExpr 支
        // 有一条按成员**裸名** lookupModule 的兜底 (cgen_util_type.cpp:354 的注释正警告
        // 它), 拿它当类字段的类型会被同名模块级/内置符号顶掉 ⇒ 这里刻意不收成员目标;
        // 成员字段那一族要接也该走 Fix 092m 的 classFieldComUnpackHint, 那是另一刀。
        // 账 #xxx (2026-11-07): 整体数组目标 `A() = obj.Prop` —— 上面几轮类型推断都认不出
        // 「数组目标」⇒ unpackHint 留空 ⇒ 默认档发成 vb6_ComGetStringProp (BSTR)。而
        // MSXML 的 responseBody 返回的是 VT_ARRAY|VT_UI1: 被当 BSTR 解就是一根乱指针
        // (实测 `.temp/urlprobe` S6b: lb=8 / ub=6619168, 元素读全错), 与 VB6 的
        // `Byte() = obj.responseBody` 语义完全不是一回事。数组目标一律取整只 VARIANT,
        // 交给值语义侧的 vb6_VariantToByteArray 按 VB6 语义解封 (数组→载体, 字符串→字节数组)。
        if (unpackHint.empty() && tgtIsWholeArray170) unpackHint = "Variant";
        if (unpackHint.empty() && node.target
            && node.target->kind == ASTNodeKind::IdentifierExpr) {
            switch (inferExprType(*node.target)) {
                case Vb6Type::String:                       unpackHint = "BSTR";    break;
                case Vb6Type::Long:
                case Vb6Type::Byte:
                case Vb6Type::Error:                        unpackHint = "Long";    break;
                case Vb6Type::Integer:
                case Vb6Type::Boolean:                      unpackHint = "Int";     break;
                case Vb6Type::Single:                       unpackHint = "Single";  break;
                case Vb6Type::Double:                       unpackHint = "Double";  break;
                case Vb6Type::LongPtr:                      unpackHint = "LongPtr"; break;
                case Vb6Type::Object:                       unpackHint = "Object";  break;
                case Vb6Type::Variant:                      unpackHint = "Variant"; break;
                default: break;
            }
        }
        // 账 #305 第294刀: 目标是**成员** (`Obj.Prop` / `Obj.Field`, Obj 为工程类实例) 时
        // 上面三轮都答不出: 第一轮只认裸标识符, 第二轮认 UDT 字段, 第三轮刻意不收成员目标。
        // 于是 RHS 的 COM 读一律落到默认档 BSTR —— 实测 ComCtlsDemo LvwColumnHeaders.Add:
        //   NewColumnHeader.Index = PropColumnHeader.Count
        //   -> vb6_ComGetStringProp(me->PropColumnHeader, L"Count")
        // BSTR 指针被截成 int32 存进 PropIndex => 每个列头的 Index 都是垃圾 =>
        // LVM_GET/SETCOLUMN 永远问错列 => 表头的 SortArrow(HDF_SORTDOWN) /
        // CheckBox(HDF_CHECKBOX) 一个都落不下 (ComCtlsDemo 页面 1 的列头缺箭头与复选框)。
        // 写方向的声明类型: 类**属性** = findClassMemberWriteParams 末参 (Property Let 的
        // 值槽); 类**数据字段** 不改抄一份档表, 交给 Fix 092m 那位既有主人
        // classFieldComUnpackHint (上面第三轮的注释就点名了它)。两个方向都只接能明确
        // 映射的那几档, Variant / 认不出维持原默认 (不猜)。
        if (unpackHint.empty() && node.target
            && node.target->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maTgt294 = static_cast<MemberAccessExpr&>(*node.target);
            const std::string tgtCls294 = inferClassTypeOfExpr(*maTgt294.object);
            if (!tgtCls294.empty() && Symbol::toLower(tgtCls294) != "object") {
                std::vector<ParameterInfo> wl294;
                if (findClassMemberWriteParams(tgtCls294, maTgt294.memberName,
                                               /*isSet=*/false, wl294)
                    && !wl294.empty()) {
                    switch (wl294.back().type) {
                        case Vb6Type::String:                       unpackHint = "BSTR";    break;
                        case Vb6Type::Long:
                        case Vb6Type::Byte:
                        case Vb6Type::Error:                        unpackHint = "Long";    break;
                        case Vb6Type::Integer:
                        case Vb6Type::Boolean:                      unpackHint = "Int";     break;
                        case Vb6Type::Single:                       unpackHint = "Single";  break;
                        case Vb6Type::Double:
                        case Vb6Type::Date:
                        case Vb6Type::Currency:                     unpackHint = "Double";  break;
                        case Vb6Type::LongPtr:                      unpackHint = "LongPtr"; break;
                        case Vb6Type::Object:                       unpackHint = "Object";  break;
                        default: break;   // Variant / Unknown: 落到下面那一位主人
                    }
                }
                if (unpackHint.empty()) {
                    unpackHint = classFieldComUnpackHint(tgtCls294, maTgt294.memberName);
                }
            }
        }
        resolveComValue(unpackHint);
    }
    std::string value = std::move(lastExpr_);

    // Fix 092w: 目标是否为已知 Byte 数组变量 (vb6_SafeArray1D*) — 赋值右侧为
    // StrConv(...)/字符串构造字节数组内容时需改写 helper.
    bool tgtIsByteArray092w = false;
    {
        std::string tname = target;
        if (tname.compare(0, 4, "me->") == 0) tname = tname.substr(4);
        if (tname.size() > 4 && tname[0] == '(' && tname[1] == '*'
            && tname.back() == ')') {
            tname = tname.substr(2, tname.size() - 3);
        }
        std::string tlower = tname;
        std::transform(tlower.begin(), tlower.end(), tlower.begin(), ::tolower);
        // Fix 140: 类成员 Byte() 数组 (me->m_Caption) 亦须走 Byte 数组改写路径 —
        // knownByteArrayVars_ 已在过程入口 copy classByteArrayMembers_, 此处再显式
        // 兜底判定一次 (防止类字段在非类过程上下文被 clear 后漏判).
        if (knownByteArrayVars_.count(tlower) || classByteArrayMembers_.count(tlower)) {
            tgtIsByteArray092w = true;
        }
    }

    // P6.12: COM方法调用返回值类型化解封
    // vb6_ComCall 返回 VARIANT* (void*), 赋值给typed变量时需用对应解封函数
    // vb6_ComCall(obj, L"Method", args, argc) → vb6_ComCallInt/Double/BSTR/Object(...)
    if (value.find("vb6_ComCall(") == 0) {
        std::string callArgs = value.substr(strlen("vb6_ComCall"));
        // 推断目标变量类型
        std::string comCallType;
        if (node.target->kind == ASTNodeKind::IdentifierExpr) {
            auto& idExpr = static_cast<IdentifierExpr&>(*node.target);
            std::string lower = idExpr.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (knownLongVars_.count(lower)) comCallType = "Int";
            // C30-11 后记: 目标是 Boolean 变量 —— 晚绑定结果解封后要保住 Boolean 档
            // (VarType=11 / CStr 答 True), 与前期绑定那一路 (vb6_ComCallBool) 同口径。
            else if (knownBoolVars_.count(lower)) comCallType = "Bool";
            else if (knownDoubleVars_.count(lower)) comCallType = "Double";
            else if (knownBstrVars_.count(lower)) comCallType = "BSTR";
            else if (knownObjectVars_.count(lower)) comCallType = "Object";
        }
        // Fix 110h: 目标是数组/UDT 字段元素 (VB6_SA_AT(<C类型>, ...)) 时, 从目标
        // 表达式文本推断元素 C 类型 —— 否则裸 vb6_ComCall (void*) 直接赋给
        // float/BSTR 元素 → C2440 (ucTreeMaps.ctl 415-418:
        //   .Values(i - 1) = cValues(i) → VB6_SA_AT(float, ...) = vb6_ComCall(...)).
        if (comCallType.empty() && target.compare(0, 10, "VB6_SA_AT(") == 0) {
            const size_t comma = target.find(',');
            if (comma != std::string::npos && comma > 10) {
                std::string elemC = target.substr(10, comma - 10);
                while (!elemC.empty() && elemC.back() == ' ') elemC.pop_back();
                if (elemC == "float" || elemC == "double") comCallType = "Double";
                else if (elemC == "BSTR") comCallType = "BSTR";
                else if (elemC == "int16_t" || elemC == "int32_t" || elemC == "uint8_t"
                         || elemC == "LONG" || elemC == "int64_t") comCallType = "Int";
            }
        }
        // Fix 140: 目标为 Byte() 数组 (类成员 m_Caption / me->m_Xxx) — COM 结果
        // 需解封为字节数组: BSTR → vb6_StringToByteArray, SAFEARRAY → parray.
        // 场景: LabelPlus.ctl ReadProperties 里
        //   m_Caption = .ReadProperty("Caption", Ambient.DisplayName)
        // PropertyBag 存的是字符串, 旧路径把裸 void* (VARIANT*) 直接赋给
        // vb6_SafeArray1D* 字段 → UBound/StrPtr 读不到 → 右侧 KPI 卡片空白.
        if (comCallType.empty() && tgtIsByteArray092w) {
            comCallType = "ByteArray";
        }
        if (!comCallType.empty()) {
            value = "vb6_ComCall" + comCallType + callArgs;
        }
    }

    // Fix 010r-15+010r-16 (Pattern A/C/D2/F): LHS 是非左值 COM 调用或 Property Get,
    // 改写为对应的 COM SetProp/SetPropArg 或 prop_let_/prop_set_ 调用.
    // 覆盖模式:
    //   A: vb6_ComCall(obj, L"Item", args, n) = value → vb6_ComSetPropArg(...)
    //   F: vb6_ComGetStringProp(obj, L"Prop") = value → vb6_ComSetProp(...)
    //   C/D2: vb6_X_prop_get_Y(args) = value → vb6_X_prop_let_Y(args, value)
    if (tryRewriteCOMLvalue(target, value, node.value.get(), /*isSet=*/false)) {
        return;
    }
