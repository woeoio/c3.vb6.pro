// cgen_assign_stmt_special.inc - visit(AssignmentStmt&) 函数体片段：语句特殊形态（Date$/Time$ / Mid$ / LSet-RSet / 控件属性 / 跨模块变量）
// 由 src/backend/stmt/cgen_assign.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 12~405 行，逐行未改。

    if (!node.target || !node.value) return;
    // 账 #305 (R4 收口): 新式视图上的**带下标属性写** —— `x.Item(3) = v`。
    // 目标形 = IndexOrCallExpr(callee = MemberAccessExpr(对象为裸标识符))。通用路把目标
    // 当表达式发 ⇒ ivSlotKeyForMember 先问裸名、再问 `get_`，于是写成
    // `x->vt->get_item(x, 3) = ...` = 把 getter 当左值 (k2947 实测 cl C2106)。
    // 这里只问写那一档 (put_/putref_) 且形参数恰好对上才改道，否则原样下传。
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& icWr = static_cast<IndexOrCallExpr&>(*node.target);
        if (icWr.callee && icWr.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maWr = static_cast<MemberAccessExpr&>(*icWr.callee);
            if (maWr.object && maWr.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& oidWr = static_cast<IdentifierExpr&>(*maWr.object);
                const std::string objWr = cIdent(oidWr.name);
                if (!slotIvrefViewName(Symbol::toLower(objWr)).empty()) {
                    bool argsOkWr = true;
                    std::vector<std::string> idxWr;
                    for (auto& aWr : icWr.positional) {
                        if (!aWr) { argsOkWr = false; break; }
                        emitExpr(*aWr);
                        idxWr.push_back(std::move(lastExpr_));
                    }
                    if (argsOkWr) {
                        emitExpr(*node.value);
                        std::string valWr = std::move(lastExpr_);
                        const std::string callWr = ivrefViewSetterCallExpr(
                            objWr, maWr.memberName, valWr, ProcKind::PropertyLet, idxWr,
                            node.value.get());
                        if (!callWr.empty()) {
                            c_.emitLine(callWr + ";  /* view property put (indexed) */");
                            return;
                        }
                    }
                }
            }
        }
    }
    // 账 #305 第三百三十三刀: 对象变量默认属性 Let (GUISample frmPropertyGrid:60
    // `Item = Item + 6`, Item 是 Dim As PropertyGridItem 的局部对象变量, 无 Set)。
    // VB6 语义: 两端都走 DISPID 0 默认属性 —— Item.<Def> = Item.<Def> + 6。
    // 此前裸发 C `Item = (Item + 6);` —— iface 指针只前向声明, 算术取 sizeof
    // → C2036 (未知大小)。窄匹配: 目标是带默认成员名的 typed COM 变量且 RHS 是
    // 二目 `+`; 两臂中"带默认成员的对象裸名"折 vb6_ComGetProp 默认读, 标量臂
    // vb6_VariantFromValue 包; 求和 vb6_VarAddV, 回写 vb6_ComSetProp。
    if (node.target->kind == ASTNodeKind::IdentifierExpr
        && node.value->kind == ASTNodeKind::BinaryExpr) {
        auto& tgtDef333 = static_cast<IdentifierExpr&>(*node.target);
        std::string tgtLower333 = Symbol::toLower(tgtDef333.name);
        bool isRetSlot333 = currentProc_
                            && Symbol::toLower(currentProc_->name) == tgtLower333;
        auto itDef333 = knownTypedComVars_.find(tgtLower333);
        auto& bin333 = static_cast<BinaryExpr&>(*node.value);
        if (!isRetSlot333 && !knownArrays_.count(tgtLower333)
            && itDef333 != knownTypedComVars_.end() && itDef333->second
            && !itDef333->second->comDefaultMemberRealName.empty()) {
            // 臂折叠: 裸名 typed COM 变量 (带默认成员) → 默认属性读; 返回空串 = 标量
            auto armFold333 = [&](ASTNode* opNode) -> std::string {
                if (!opNode) return "";
                if (opNode->kind != ASTNodeKind::IdentifierExpr) return "";
                auto& opId = static_cast<IdentifierExpr&>(*opNode);
                auto itOp = knownTypedComVars_.find(Symbol::toLower(opId.name));
                if (itOp == knownTypedComVars_.end() || !itOp->second
                    || itOp->second->comDefaultMemberRealName.empty()) return "";
                return "vb6_VariantFromComResult(vb6_ComGetProp((void*)" + cIdent(opId.name)
                     + ", L\"" + itOp->second->comDefaultMemberRealName + "\"))";
            };
            std::string a333 = armFold333(bin333.left.get());
            std::string b333 = armFold333(bin333.right.get());
            if (a333.empty()) {
                emitExpr(*bin333.left);
                a333 = "vb6_VariantFromValue(" + std::move(lastExpr_) + ")";
            }
            if (b333.empty()) {
                emitExpr(*bin333.right);
                b333 = "vb6_VariantFromValue(" + std::move(lastExpr_) + ")";
            }
            c_.emitLine("vb6_ComSetProp((void*)" + cIdent(tgtDef333.name) + ", L\""
                        + itDef333->second->comDefaultMemberRealName
                        + "\", vb6_ComPackVariant(vb6_VarAddV(" + a333 + ", " + b333 + ")));  /* default prop let (obj arith) */");
            return;
        }
    }
    // 账 #305 第M刀: typed COM 变量 + **标量 RHS** 的默认属性 Let。
    // 上面那格只接 `Item = Item + 6`(二目 +); GUISample frmPropertyGrid:72 的
    // `Item = "2.0.0"` 仍落普通赋值 ⇒ `Item = vb6_BSTR_FromStr(L"2.0.0")`
    // 把 `vb6_ComIface_IPropertyGridItem*` 指针覆盖成 BSTR 指针, 下游
    // `Item.Parent` / `Item.Tag` / `Item.Parent.Caption` 全部变成
    // kind=notdispatchable / null 的晚绑定 miss(实测 out_before: 4 发)。
    // VB6 语义: 无 Set 的对象变量赋值就是写 DISPID 0 默认成员
    // (PropertyGridItem 的默认成员 = Value)。RHS 若也是带默认成员的 typed COM
    // 裸名, 先折默认属性读, 否则按普通表达式发, 统一装箱回写。
    if (node.target->kind == ASTNodeKind::IdentifierExpr) {
        auto& tgtScalar = static_cast<IdentifierExpr&>(*node.target);
        std::string tgtLowerScalar = Symbol::toLower(tgtScalar.name);
        bool isRetSlotScalar = currentProc_
                               && Symbol::toLower(currentProc_->name) == tgtLowerScalar;
        auto itDefScalar = knownTypedComVars_.find(tgtLowerScalar);
        if (!isRetSlotScalar && !knownArrays_.count(tgtLowerScalar)
            && itDefScalar != knownTypedComVars_.end()
            && itDefScalar->second
            && !itDefScalar->second->comDefaultMemberRealName.empty()) {
            std::string rhsScalar;
            if (node.value->kind == ASTNodeKind::IdentifierExpr) {
                auto& rhsId = static_cast<IdentifierExpr&>(*node.value);
                auto itRhs = knownTypedComVars_.find(Symbol::toLower(rhsId.name));
                if (itRhs != knownTypedComVars_.end() && itRhs->second
                    && !itRhs->second->comDefaultMemberRealName.empty()) {
                    rhsScalar = "vb6_VariantFromComResult(vb6_ComGetProp((void*)"
                              + cIdent(rhsId.name) + ", L\""
                              + itRhs->second->comDefaultMemberRealName + "\"))";
                }
            }
            if (rhsScalar.empty()) {
                emitExpr(*node.value);
                rhsScalar = "vb6_VariantFromValue(" + std::move(lastExpr_) + ")";
            }
            c_.emitLine("vb6_ComSetProp((void*)" + cIdent(tgtScalar.name) + ", L\""
                        + itDefScalar->second->comDefaultMemberRealName
                        + "\", vb6_ComPackVariant(" + rhsScalar
                        + "));  /* default prop let (obj scalar) */");
            return;
        }
    }
    // 账 §42: 工程内 UserControl 设计期子控件的**默认成员 Let**（`tudWidth = newWidth`）。
    // 改前这条落到类模块变量那一格，发成 `me->tudWidth = …`（C2039：结构体没有这枚成员）。
    // 判据与读数走同一个出口 ctrlDefaultPropOf（isUcDefault 只在那条回落后置位）；
    // 写 = vb6_ComSetProp(句柄, L"<默认成员>", 打包(RHS))。
    if (node.target->kind == ASTNodeKind::IdentifierExpr) {
        auto& tgtUc = static_cast<IdentifierExpr&>(*node.target);
        const std::string tgtLowerUc = Symbol::toLower(tgtUc.name);
        const bool isRetSlotUc = currentProc_
                                 && Symbol::toLower(currentProc_->name) == tgtLowerUc;
        CtrlDefaultProp foldUc = ctrlDefaultPropOf(tgtLowerUc);
        if (!isRetSlotUc && !knownLocalVars_.count(tgtLowerUc)
            && foldUc.folds && foldUc.isUcDefault
            && emitUcDefaultPropLet(foldUc, makeCtrlHwndArg(tgtLowerUc, foldUc.ctrlType),
                                    *node.value)) {
            return;
        }
    }
    // 账 #305 第四百三刀: .ctl/.pag 里裸写宿主伪成员 MousePointer (VB6: 裸名 = UserControl.<成员>,
    // McListBox.ctl:1619/1621 `MousePointer = vbArrow/vbCustom` 在**非** MousePointer 属性的过程里)。
    // 此前裸写目标不是 MemberAccess → 不进 cgen_assign_host_pseudo 的限定分支 → 落通用标识符赋值 →
    // 发裸名 MousePointer → C2065。守卫: designer 模块 + 裸标识符 + 非当前函数 retSlot + 本模块**未**
    // 自带 MousePointer 属性 (ComCtls 那些定义了自己的 Property Get/Let MousePointer, 裸名归其属性,
    // 由 ownMember/retSlot 守卫排除, 不改其发码)。写走 vb6_UC_SetMousePointer (与限定写同一出口: 先写
    // 全局 vb6_UserControl_MousePointer + 落实例 + 应用光标), 配 host_pseudo 行的 HPF_BARE 让裸读往返。
    if (node.target->kind == ASTNodeKind::IdentifierExpr && isDesignerModule_) {
        auto& tgtMp = static_cast<IdentifierExpr&>(*node.target);
        const std::string tgtLowerMp = Symbol::toLower(tgtMp.name);
        const bool isRetSlotMp = currentProc_ && Symbol::toLower(currentProc_->name) == tgtLowerMp;
        bool ownMemberMp = false;
        if (symTab_.moduleScope()) {
            const std::string lowerMp = Symbol::toLower(tgtMp.name);
            for (const auto& kvMp : symTab_.moduleScope()->symbols()) {
                const Symbol* osMp = kvMp.second.get();
                if (!osMp || osMp->isExternal || osMp->lowerName != lowerMp) continue;
                if (osMp->kind == SymbolKind::PropertyGet
                    || osMp->kind == SymbolKind::PropertyLet) {
                    ownMemberMp = true;
                    break;
                }
            }
        }
        if (tgtLowerMp == "mousepointer" && !isRetSlotMp && !ownMemberMp
            && !knownLocalVars_.count(tgtLowerMp)) {
            emitExpr(*node.value);
            std::string valMp = std::move(lastExpr_);
            if (isVariantSlot(valMp, node.value.get())) valMp = "vb6_VariantToLong(" + valMp + ")";
            c_.emitLine("vb6_UC_SetMousePointer((int32_t)(intptr_t)" + valMp
                        + ");  /* UserControl.MousePointer = v (bare) */");
            return;
        }
    }
    // P22: Date$/Time$ statement interception (Date$ = "12-31-2025" / Time$ = "23:59:59")
    if (node.target->kind == ASTNodeKind::IdentifierExpr) {
        auto& _tgtId22 = static_cast<IdentifierExpr&>(*node.target);
        std::string _tgtLower22 = _tgtId22.name;
        std::transform(_tgtLower22.begin(), _tgtLower22.end(), _tgtLower22.begin(), ::tolower);
        if (_tgtLower22.size() > 1 && _tgtLower22.back() == '$') _tgtLower22.pop_back();
        if (_tgtLower22 == "date") {
            emitExpr(*node.value);
            c_.emitLine("vb6_DateSet(" + wrapToBSTR(lastExpr_, *node.value) + ");  /* Date$ = ... */");
            return;
        }
        if (_tgtLower22 == "time") {
            emitExpr(*node.value);
            c_.emitLine("vb6_TimeSet(" + wrapToBSTR(lastExpr_, *node.value) + ");  /* Time$ = ... */");
            return;
        }
        // b988: bare `Calendar = vbCalHijri` (VBA.Calendar property write) — same
        // RTL global as the qualified forms handled in member precheck.
        if (_tgtLower22 == "calendar" && !knownLocalVars_.count(_tgtLower22)) {
            emitExpr(*node.value);
            std::string calVal = std::move(lastExpr_);
            if (isVariantSlot(calVal, node.value.get())) {
                calVal = "vb6_VariantToLong(" + calVal + ")";
            }
            c_.emitLine("vb6_VBA_Calendar = (int32_t)(" + calVal + ");  /* VBA.Calendar = ... */");
            return;
        }
    }
    // Fix 010r-14 (Pattern B): Mid$ statement — `Mid$(var, start[, len]) = value`
    // 当 Mid$ 被词法器吃成单一 Identifier "Mid$" 时, 解析器无法走 TokenKind::Mid 分支,
    // 会落到 parseLabelOrAssignmentOrCall(), 把 LHS 当作普通函数调用 (IndexOrCallExpr).
    // 在 codegen 层面识别此模式并改写为 vb6_MidSet(&var, start, len, value); 调用
    // (与 visit(MidStmt) 等价, 仅适用于 AssignmentStmt fallback 路径).
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& call = static_cast<IndexOrCallExpr&>(*node.target);
        if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
            auto& calleeId = static_cast<IdentifierExpr&>(*call.callee);
            std::string calleeLower = calleeId.name;
            std::transform(calleeLower.begin(), calleeLower.end(), calleeLower.begin(), ::tolower);
            // 兼容 "mid$" 和 "mid" 两种写法
            if (calleeLower == "mid$" || calleeLower == "mid") {
                if (call.positional.size() >= 2 && call.positional.size() <= 3) {
                    // 1. 发出 target (字符串变量)
                    emitExpr(*call.positional[0]);
                    std::string midTarget = std::move(lastExpr_);
                    // 2. 发出 start
                    emitExpr(*call.positional[1]);
                    std::string midStart = std::move(lastExpr_);
                    // 3. 发出 length (可选, 缺省为 0 表示 "到字符串末尾")
                    std::string midLen = "0";
                    if (call.positional.size() >= 3) {
                        emitExpr(*call.positional[2]);
                        midLen = std::move(lastExpr_);
                    }
                    // 4. 发出 value (RHS)
                    emitExpr(*node.value);
                    std::string midValue = std::move(lastExpr_);
                    // Fix 086: 与 visit(MidStmt) 的 Fix 084b 一致 — Variant值
                    // (vb6_VariantArrayGet 等) 需转 BSTR, 否则 C2440
                    if (isVariantSlot(midValue, node.value.get())) {
                        // §11.231: Null 替换串必报 94（与 visit(MidStmt) 同一条严格站）。
                        midValue = "vb6_CStrStrict(" + midValue + ")";
                    } else {
                        // 数值/日期等标量替换串按 VB6 隐式转字符串 (CStr(Value) → "1")，
                        // 不能把整数当 BSTR 指针传给 vb6_MidSet (AV)。
                        midValue = wrapToBSTR(midValue, *node.value);
                    }
                    c_.emitLine("vb6_MidSet(&" + midTarget + ", " + midStart + ", " + midLen + ", " + (call.positional.size() >= 3 ? "1" : "0") + ", " + midValue + ");  /* Mid$ statement */");
                    return;
                }
            }
        }
    }
    // Fix 110b: 控件数组元素默认属性写入 — VB6 里 `TxtARGB(0) = v` 等价于
    // `TxtARGB(0).Text = v` (TextBox 控件数组元素的默认属性写入).
    // 不处理时 LHS 会被展开为 `vb6_GetControlText(vb6_hwnd_TxtARGB)(0)` →
    // C2064/C2106. 正确形态: vb6_SetControlText(vb6_CtrlArr_GetAt(&vb6_arr_X, i), v).
    // 账 §56.59（C2440 桶 A）: 同一段接上跨窗体 / Me 的 `Form.Ctrl(i)` ——
    // 旧发码落到普通赋值，`vb6_form_ctrl_<F>_<C>(i) = v`（double → void*）C2440。
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& caP = static_cast<IndexOrCallExpr&>(*node.target);
        if (caP.callee && !caP.positional.empty()) {
            std::string caLower;
            std::string atPrefix;       // 访问器前缀，调用点补 `idx)` 收口
            std::string scopeFormCA;    // 非空 = 跨窗体那一档
            FrmControlType caType = FrmControlType::Unknown;
            bool matchedCA = false;
            if (caP.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& caId = static_cast<IdentifierExpr&>(*caP.callee);
                caLower = Symbol::toLower(caId.name);
                if (knownControlArrays_.count(caLower)) {
                    auto itCtrl = knownFormControls_.find(caLower);
                    if (itCtrl != knownFormControls_.end()) {
                        caType = itCtrl->second;
                        std::string origName = knownFormControlOriginalNames_.count(caLower)
                            ? knownFormControlOriginalNames_[caLower] : caId.name;
                        atPrefix = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(origName) + ", ";
                        matchedCA = true;
                    }
                }
            } else if (caP.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& caMa = static_cast<MemberAccessExpr&>(*caP.callee);
                scopeFormCA = caMa.object ? formNameOfRefExpr(*caMa.object) : std::string();
                if (!scopeFormCA.empty()) {
                    CtrlDefaultProp probeCA = ctrlArrayElemDefaultProp(scopeFormCA, caMa.memberName);
                    if (probeCA.folds) {
                        caLower = Symbol::toLower(caMa.memberName);
                        caType = probeCA.ctrlType;
                        atPrefix = "vb6_form_ctrl_" + cIdent(scopeFormCA) + "_"
                                 + cIdent(caMa.memberName) + "(";
                        matchedCA = true;
                    }
                }
            }
            if (matchedCA) {
                const char* defProp = getDefaultPropertyName(caType);
                std::string writeFn = defProp
                    ? getControlPropWriteFn(caType, defProp) : std::string();
                if (!writeFn.empty()) {
                    // 账 #305 第381刀复用: 控件数组下标 Variant 才包 VariantToLong。
                    std::string idxArg = ctrlIndexIntArg(*caP.positional[0]);
                    emitExpr(*node.value);
                    std::string valExpr = std::move(lastExpr_);
                    // Fix 194: 统一入口 (原为手写 SetControlText/SetMenuCaption 判断)
                    valExpr = controlPropValueExpr(writeFn, valExpr, *node.value);
                    c_.emitLine(writeFn + "(" + atPrefix + idxArg + "), " + valExpr
                                + ");  /* ctrl array default prop write */");
                    return;
                }
                // 账 §42 续（F1）: 工程内 UC 的控件数组元素默认成员写 ——
                // `sltGamma(0) = 2.2` 旧落在普通数组元素赋值, 发出
                // `vb6_CtrlArr_GetAt(...) = 2.2`（C2440: double → void*）。
                // 接收者由调用点给, 写腿与裸名那档共用 emitUcDefaultPropLet。
                const std::string savedScopeCA = ctrlDefaultScopeForm_;
                if (!scopeFormCA.empty()) ctrlDefaultScopeForm_ = scopeFormCA;
                CtrlDefaultProp foldCA = ctrlDefaultPropOf(caLower);
                ctrlDefaultScopeForm_ = savedScopeCA;   // 只护判定这一问, 不污染索引/右值
                if (foldCA.folds && foldCA.isUcDefault) {
                    emitExpr(*caP.positional[0]);
                    std::string idxCA = std::move(lastExpr_);
                    if (emitUcDefaultPropLet(foldCA, atPrefix + idxCA + ")", *node.value)) return;
                }
            }
        }
    }

    // Fix 257: 控件**可索引属性**的写入 —— `ListVirtualDisabledInfos.Selected(i) = True`
    // (ComCtlsDemo PPListViewGeneral.pag:739)。LHS 是
    // IndexOrCallExpr{callee=MemberAccess(控件, Selected), args=[i]}。
    // 读方向有 P13.3b 的专门拦截 (cgen_expr_call_callee_withm.inc:215-222 ⇒
    // vb6_GetSelected(hwnd, i)), 写方向没有 ⇒ 通用路径把**读函数当左值**:
    //   vb6_GetSelected((void*)vb6_hwnd_ListVirtualDisabledInfos, i) = (-1);
    // ⇒ C2106 "左操作数必须为左值" ×2 (PPListViewGeneral.c 623/629)。
    // 正确形态 = RTL 里那对写函数 (getControlPropWriteFn 对 ListBox/ComboBox 已登记
    // Selected/List/ItemData 的 vb6_Set*), 首参 hwnd、中间的索引原样、末参值 ——
    // 与上面 Fix 110b 的控件数组默认属性写入同模板, 只多一层"属性名由 LHS 自己带"。
    // 账 #305 第382刀: 放宽到**空实参**那一形 —— VB6 里把标量控件属性写成带空括号的
    // 调用 `lstListCheckBox.MousePointer() = New_MousePointer` (CheckBoxCombo Property Let
    // MousePointer, 行 1146)。旧门 `!positional.empty()` 把它挡在外面 ⇒ 退回"读函数当左值"
    // 泛型路径发 `vb6_GetMousePointer(hwnd) = v` ⇒ C2106。去掉该门后: positional 为空时下面的
    // 循环不追加索引、末尾仍接 `, val` ⇒ 正得 `vb6_SetMousePointer((void*)hwnd, val)` (二元,
    // getControlPropWriteFn 已登记 mousepointer→vb6_SetMousePointer)。非属性方法 (`.Refresh()`)
    // writeFn 空、依旧跳过走原路; 索引写 (`.Selected(i)=`) positional 非空、行为逐字节不变。
    if (node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& ipP = static_cast<IndexOrCallExpr&>(*node.target);
        if (ipP.callee && ipP.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& ipMa = static_cast<MemberAccessExpr&>(*ipP.callee);
            if (ipMa.object && ipMa.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& ipId = static_cast<IdentifierExpr&>(*ipMa.object);
                const std::string ipLower = Symbol::toLower(ipId.name);
                auto itIp = knownFormControls_.find(ipLower);
                // 账 #305 第399刀 (方案A, 索引写面): 控件类型形参/变量的 `.ItemData(i)=`/`.Selected(i)=`/
                // `.List(i)=` —— 不接则落泛型 vb6_ComSetPropArg(裸 HWND,…) → OLEAUT32 把 HWND 当 IDispatch
                // → AV (demo Sort 的 lBx.ItemData(NewIndex)= 崩溃点)。认 ctrlVarTypeOf → 具体 setter, 操作数裸名。
                FrmControlType ipT = (itIp != knownFormControls_.end()) ? itIp->second : ctrlVarTypeOf(ipLower);
                const bool ipIsVar = (itIp == knownFormControls_.end()) && ipT != FrmControlType::Unknown;
                if (itIp != knownFormControls_.end() || ipIsVar) {
                    std::string writeFnIp = getControlPropWriteFn(ipT, ipMa.memberName);
                    if (!writeFnIp.empty()) {
                        std::string callIp;
                        if (ipIsVar) {
                            callIp = writeFnIp + "((void*)" + ipId.name;   // 形参/局部原大小写裸名 (就是 HWND)
                        } else {
                            const std::string origIp = knownFormControlOriginalNames_.count(ipLower)
                                ? knownFormControlOriginalNames_[ipLower] : ipId.name;
                            callIp = writeFnIp + "((void*)vb6_hwnd_" + cIdent(origIp);
                        }
                        for (auto& aIp : ipP.positional) {
                            callIp += ", " + ctrlIndexIntArg(*aIp);
                        }
                        emitExpr(*node.value);
                        std::string valIp = std::move(lastExpr_);
                        valIp = controlPropValueExpr(writeFnIp, valIp, *node.value);
                        c_.emitLine(callIp + ", " + valIp + ");  /* indexed ctrl prop write */");
                        return;
                    }
                }
            }
        }
    }

    // P22: LSet/RSet statement (LSet strVar = expr / RSet strVar = expr)
    if (node.isLSet || node.isRSet) {
        if (node.target->kind == ASTNodeKind::IdentifierExpr) {
            auto& tgtId = static_cast<IdentifierExpr&>(*node.target);
            std::string tgtC = cIdent(tgtId.name);
            // P22-10: UDT LSet — memory copy between UDTs
            std::string tgtLower = tgtId.name;
            std::transform(tgtLower.begin(), tgtLower.end(), tgtLower.begin(), ::tolower);
            // Fix 160-C: VB 里"给函数名赋值"就是给返回值赋值, 其 C 存储是本函数的局部
            // `vb6_ret_<Fn>`。LSet 目标手写 `cIdent(名)` 于是把**函数名**当成了 C 变量,
            // 且因 `knownUdtVars_` 按 `vb6_ret_<fn>` 的 lower 注册 (decl/cgen_decl_func.cpp:215)
            // 而查不到 → 连类型也判错, 掉进字符串分支:
            //   Private Function GetAppVersionInfo() As VS_FIXEDFILEINFO
            //     LSet GetAppVersionInfo = Value
            //   → vb6_BSTR_Assign(&GetAppVersionInfo, vb6_LSet(vb6_CStr(...)))  C2065
            //   正确: memcpy(&vb6_ret_GetAppVersionInfo, &Value, sizeof(vb6_type_...))
            // 与 160-A 同根: 目标名应由标识符发射器决定, 不能手写。
            bool tgtIsRetSlot160 = false;
            if (currentProc_ && !currentReturnVar_.empty()
                && tgtLower == Symbol::toLower(currentProc_->name)
                && knownUdtVars_.find(tgtLower) == knownUdtVars_.end()
                && !knownLocalVars_.count(tgtLower)) {
                tgtC = currentReturnVar_;
                tgtLower = Symbol::toLower(currentReturnVar_);
                tgtIsRetSlot160 = true;
            }
            auto udtIt = knownUdtVars_.find(tgtLower);
            // Fix 160-A: LSet/RSet 的目标是**手写** `cIdent(名)` 而非走 IdentifierExpr
            // 发射器, 因此漏掉了 cgen_expr_ident_symbol.inc:109-114 的类模块字段规则 —
            // 类私有模块级 UDT (存储于 vb6_cls_<T> 结构体内) 被写成裸名:
            //   LSet VBFlexGridComboBoxRect = RC
            //     → memcpy(&VBFlexGridComboBoxRect, ...)   C2065 (应为 me->...)
            // 源侧经 emitExpr 自带前缀, 所以只有目标侧报错。规则须与标识符侧逐条
            // 一致, 否则局部 Dim UDT 会被错误前缀。
            if (isClassModule_ && currentProc_) {
                Symbol* tgtSym = symTab_.lookup(tgtId.name);
                if (tgtSym && tgtSym->kind == SymbolKind::Variable && !tgtSym->isExternal
                    && !knownLocalVars_.count(tgtLower)) {
                    Symbol* paramSym = symTab_.lookupLocal(tgtId.name);
                    if (!paramSym || paramSym->kind != SymbolKind::Parameter) {
                        tgtC = "me->" + tgtC;
                    }
                }
            }
            if (udtIt != knownUdtVars_.end()) {
                // Target is a UDT: LSet/RSet copies raw memory (truncated to target size)
                emitExpr(*node.value);
                std::string srcExpr = lastExpr_;
                std::string udtCType = udtIt->second;
                // Fix 178: 含所有权成员 (String/动态数组/Variant) 的 UDT 不能按位拷 ——
                // VB6 的 LSet 走类型描述符深拷贝, 这里退化成 memcpy 会让两侧共享成员。
                std::string deep = udtDeepCopyAssign(*node.target, tgtC, node.value.get(), srcExpr);
                if (!deep.empty()) { c_.emitLine(deep); return; }
                c_.emitLine("memcpy(&" + tgtC + ", &" + srcExpr + ", sizeof(" + udtCType + "));  /* LSet UDT */");
                return;
            }
            // String LSet/RSet
            emitExpr(*node.value);
            std::string valExpr = wrapToBSTR(lastExpr_, *node.value);
            // 定长字符串使用固定长度而非SysStringLen
            std::string strLen;
            auto fsIt = knownFixedStringLen_.find(tgtLower);
            if (fsIt != knownFixedStringLen_.end()) {
                strLen = fsIt->second;
            } else {
                strLen = "SysStringLen(" + tgtC + ")";
            }
            if (node.isLSet) {
                c_.emitLine("vb6_BSTR_Assign(&" + tgtC + ", vb6_LSet(" + valExpr + ", " + strLen + "));  /* LSet */");
            } else {
                c_.emitLine("vb6_BSTR_Assign(&" + tgtC + ", vb6_RSet(" + valExpr + ", " + strLen + "));  /* RSet */");
            }
            return;
        }
    }
    // P7.5+P7.6: 控件属性写入
    // 情况1: ctrl.Property = value (非数组)
    // 情况2: ctrlArr(idx).Property = value (数组)
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maExpr = static_cast<MemberAccessExpr&>(*node.target);
        // P18-C: Printer.CurrentX / Printer.CurrentY 赋值
        if (maExpr.object && maExpr.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& objId = static_cast<IdentifierExpr&>(*maExpr.object);
            std::string objName = objId.name;
            std::transform(objName.begin(), objName.end(), objName.begin(), ::tolower);
            std::string memName = maExpr.memberName;
            std::transform(memName.begin(), memName.end(), memName.begin(), ::tolower);
            if (objName == "printer") {
                emitExpr(*node.value);
                if (memName == "currentx") { c_.emitLine("vb6_Printer_SetCurrentX((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "currenty") { c_.emitLine("vb6_Printer_SetCurrentY((int32_t)(" + lastExpr_ + "));"); return; }
                // C2224: Printer.Copies / .PrintQuality 是数据属性 (PhotoDemon
                // File_PrintXP.frm:196/197 写) —— 目标 emitExpr 会走读路径发
                // vb6_Printer_Object().Copies = ... (void* 取字段), 这里改成具名写入口。
                if (memName == "copies") { c_.emitLine("vb6_Printer_SetCopies((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "printquality") { c_.emitLine("vb6_Printer_SetPrintQuality((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "scalemode") { c_.emitLine("vb6_Printer_SetScaleMode((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "scaleleft") { c_.emitLine("vb6_Printer_SetScaleLeft((double)(" + lastExpr_ + "));"); return; }
                if (memName == "scaletop") { c_.emitLine("vb6_Printer_SetScaleTop((double)(" + lastExpr_ + "));"); return; }
                if (memName == "scalewidth") { c_.emitLine("vb6_Printer_SetScaleWidth((double)(" + lastExpr_ + "));"); return; }
                if (memName == "scaleheight") { c_.emitLine("vb6_Printer_SetScaleHeight((double)(" + lastExpr_ + "));"); return; }
                if (memName == "drawwidth") { c_.emitLine("vb6_Printer_DrawSetWidth((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "forecolor") { c_.emitLine("vb6_Printer_DrawSetForeColor((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "drawstyle") { c_.emitLine("vb6_Printer_DrawSetStyle((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fillstyle") { c_.emitLine("vb6_Printer_DrawSetFillStyle((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fillcolor") { c_.emitLine("vb6_Printer_DrawSetFillColor((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "drawmode") { c_.emitLine("vb6_Printer_DrawSetMode((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fontname") { std::string v = wrapToBSTR(lastExpr_, *node.value); c_.emitLine("vb6_Printer_SetFontName(" + v + ");"); return; }
                if (memName == "fontsize") { c_.emitLine("vb6_Printer_SetFontSize((double)(" + lastExpr_ + "));"); return; }
                if (memName == "fontbold") { c_.emitLine("vb6_Printer_SetFontBold((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fontitalic") { c_.emitLine("vb6_Printer_SetFontItalic((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fontstrikethru") { c_.emitLine("vb6_Printer_SetFontStrikethru((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fontunderline") { c_.emitLine("vb6_Printer_SetFontUnderline((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "fonttransparent") { c_.emitLine("vb6_Printer_SetFontTransparent((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "orientation") { c_.emitLine("vb6_Printer_SetOrientation((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "papersize") { c_.emitLine("vb6_Printer_SetPaperSize((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "zoom") { c_.emitLine("vb6_Printer_SetZoom((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "paperbin") { c_.emitLine("vb6_Printer_SetPaperBin((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "colormode") { c_.emitLine("vb6_Printer_SetColorMode((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "duplex") { c_.emitLine("vb6_Printer_SetDuplex((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "trackdefault") { c_.emitLine("vb6_Printer_SetTrackDefault((int32_t)(" + lastExpr_ + "));"); return; }
                if (memName == "righttoleft") { c_.emitLine("vb6_Printer_SetRightToLeft((int32_t)(" + lastExpr_ + "));"); return; }
            }
            // Fix 161f: Screen.MousePointer 全局写入 (CWaitCursor 等类里用)。
            // 早先目标 emitExpr 走读路径生成 vb6_Screen_MousePointer() = ... →
            // C2106 "=" 左操作数必须为左值 (extlist CWaitCursor.cls 实测)。
            if (objName == "screen") {
                if (memName == "mousepointer") {
                    emitExpr(*node.value);
                    c_.emitLine("vb6_Screen_SetMousePointer((int32_t)(" + lastExpr_ + "));");
                    return;
                }
            }
        }

        // M22: Me.Property = expr — 窗体模块中Me的属性赋值 (如 Me.Caption = myName)
        if (maExpr.object && (maExpr.object->kind == ASTNodeKind::MeExpr ||
                              (maExpr.object->kind == ASTNodeKind::IdentifierExpr &&
                               static_cast<IdentifierExpr&>(*maExpr.object).name.size() == 2 &&
                               (static_cast<IdentifierExpr&>(*maExpr.object).name[0] == 'M' || static_cast<IdentifierExpr&>(*maExpr.object).name[0] == 'm') &&
                               (static_cast<IdentifierExpr&>(*maExpr.object).name[1] == 'e' || static_cast<IdentifierExpr&>(*maExpr.object).name[1] == 'E')))) {
            if (isFormModule_ && !knownFormName_.empty()) {
                std::string memLower = maExpr.memberName;
                std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                std::string formHwnd = "vb6_hwnd_" + moduleName_;
                auto origIt = knownFormControlOriginalNames_.find(knownFormName_);
                if (origIt != knownFormControlOriginalNames_.end()) {
                    formHwnd = "vb6_hwnd_" + cIdent(origIt->second);
                }
                // Form properties: Caption, Text, Visible, etc.
                std::string writeFn = getControlPropWriteFn(FrmControlType::Form, maExpr.memberName);
                if (!writeFn.empty()) {
                    emitExpr(*node.value);
                    std::string valExpr = std::move(lastExpr_);
                    // M22: Text/Caption property writes need BSTR value (Fix 194: 收敛到统一入口)
                    valExpr = controlPropValueExpr(writeFn, valExpr, *node.value);
                    c_.emitLine(writeFn + "(" + formHwnd + ", " + valExpr + ");  /* Me." + maExpr.memberName + " */");
                    return;
                }
            }
        }
        // P7.6: 控件数组属性写入 ctrlArr(idx).Property = value
        // P7.6b 写侧 (C2106 刀): 默认实例名 / Me 限定 —— `Me.cmdFlyoutLock(0).Visible = False`
        // (PhotoDemon Toolpanel_Eraser.frm:546/547/564/565, Paintbrush/Pencil/Selections 共 13 处)。
        // 读侧 P7.6b (b705) 与形参表推断 (b714) 都已归一这三种形, 写侧此前只认裸名 callee
        // ⇒ 落普通赋值, 把读侧 getter 当左值:
        //   vb6_GetControlVisible(vb6_CtrlArr_GetAt(&vb6_arr_cmdFlyoutLock, 0)) = 0;
        // ⇒ cl C2106 '=': left operand must be l-value。VB6 里默认实例名与 Me 等价。
        if (maExpr.object && maExpr.object->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& idxExpr = static_cast<IndexOrCallExpr&>(*maExpr.object);
            std::string ctrlArrText;   // 控件数组名 (原大小写)
            if (idxExpr.callee && idxExpr.callee->kind == ASTNodeKind::IdentifierExpr) {
                ctrlArrText = static_cast<IdentifierExpr&>(*idxExpr.callee).name;
            } else if (idxExpr.callee && idxExpr.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& qa = static_cast<MemberAccessExpr&>(*idxExpr.callee);
                if (qa.object && knownControlArrays_.count(Symbol::toLower(qa.memberName))) {
                    // `Me.Arr(i)` 的 Me 在发码侧有两种 AST 形 (MeExpr / IdentifierExpr), 都认。
                    bool baseIsThisForm = (qa.object->kind == ASTNodeKind::MeExpr);
                    if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                        std::string baseLower = Symbol::toLower(static_cast<IdentifierExpr&>(*qa.object).name);
                        baseIsThisForm = (baseLower == "me" || baseLower == Symbol::toLower(moduleName_));
                    }
                    if (baseIsThisForm) ctrlArrText = qa.memberName;
                }
            }
            if (!ctrlArrText.empty()) {
                std::string arrLower = Symbol::toLower(ctrlArrText);
                if (knownControlArrays_.count(arrLower)) {
                    auto itCtrl = knownFormControls_.find(arrLower);
                    if (itCtrl != knownFormControls_.end()) {
                        std::string writeFn = getControlPropWriteFn(itCtrl->second, maExpr.memberName);
                        if (!writeFn.empty()) {
                            emitExpr(*node.value);
                            std::string valExpr = std::move(lastExpr_);
                            std::string idxArg;
                            if (!idxExpr.positional.empty()) {
                                // 账 #305 第381刀复用: Variant 下标才包 VariantToLong。
                                idxArg = ctrlIndexIntArg(*idxExpr.positional[0]);
                                // Re-emit value because we just clobbered lastExpr_
                                emitExpr(*node.value);
                                // Fix 142: RHS 是 COM 属性读 (OCX 控件数组元素属性,
                                // 如 Label1(c).Caption = NewTab1(c).Theme) — 必须展开
                                // marker, 否则 lastExpr_ 停在 vb6_CtrlArr_GetAt(...) 的
                                // HWND 上, .Theme 被静默丢弃 (Caption 拿到句柄数字).
                                if (isComMarker_) resolveComValue();
                                valExpr = std::move(lastExpr_);
                            } else {
                                idxArg = "0";
                                if (isComMarker_) resolveComValue();
                                valExpr = std::move(lastExpr_);
                            }
                            // Fix 194: 字符串型属性 (Caption/Text) 的值必须转 BSTR。
                            // `Label1(0).Caption = List1.ListCount` 原先直传 int32 →
                            // 非 0 时被当指针解引用 (0xC000041D), 为 0 时静默不生效。
                            valExpr = controlPropValueExpr(writeFn, valExpr, *node.value);
                            c_.emitLine(writeFn + "(" + ctrlArrWriteCalleeArgs(writeFn, ctrlArrText, idxArg) + ", " + valExpr + ");  /* Control Array Property */");
                            return;
                        }
                    }
                }
            }
        }
        // P7.6d 写侧: 限定单枚控件属性写 —— `Me.VScroll1.Enabled = False` /
        // `Me.Picture1.Height = n` / 默认实例名与 UserControl 限定。以前 maExpr.object
        // 是 MemberAccess(Me, Ctrl), 不命中下方 IdentifierExpr 分支 ⇒ 落 COM SetProp
        // 去问窗体 HWND "VScroll1"（438）。这里直接按 bare `Ctrl.Prop` 的 setter 出口。
        if (maExpr.object && maExpr.object->kind == ASTNodeKind::MemberAccessExpr) {
            auto& qa = static_cast<MemberAccessExpr&>(*maExpr.object);
            if (qa.object && qa.object->kind != ASTNodeKind::IndexOrCallExpr) {
                bool baseIsThisModule = (qa.object->kind == ASTNodeKind::MeExpr);
                if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                    std::string baseLower = Symbol::toLower(static_cast<IdentifierExpr&>(*qa.object).name);
                    baseIsThisModule = (baseLower == "me" || baseLower == "usercontrol"
                                        || baseLower == Symbol::toLower(moduleName_)
                                        || (!knownFormName_.empty() && baseLower == knownFormName_));
                }
                if (baseIsThisModule) {
                    std::string ctrlLower = Symbol::toLower(qa.memberName);
                    auto itCtrlQ = knownFormControls_.find(ctrlLower);
                    if (itCtrlQ != knownFormControls_.end()
                        && !knownControlArrays_.count(ctrlLower)) {
                        // 工程内 UserControl 的宿主属性 (Visible/Enabled 等) 也要走 setter;
                        // 仅当 .ctl 自己声明了同名可写成员时让回 UC 实例/COM 通道。
                        bool isUCQ = knownUserControlCtrlVars_.count(ctrlLower) != 0;
                        bool ucOwnsQ = false;
                        if (isUCQ) {
                            auto itUcQ = knownUserControlCtrlVars_.find(ctrlLower);
                            if (itUcQ != knownUserControlCtrlVars_.end()) {
                                std::vector<ParameterInfo> wpQ;
                                ucOwnsQ = findClassMemberWriteParams(itUcQ->second, maExpr.memberName, false, wpQ)
                                       || findClassMemberWriteParams(itUcQ->second, maExpr.memberName, true, wpQ);
                            }
                        }
                        std::string writeFnQ = (isUCQ && ucOwnsQ)
                            ? std::string()
                            : getControlPropWriteFn(itCtrlQ->second, maExpr.memberName);
                        if (!writeFnQ.empty()) {
                            emitExpr(*node.value);
                            if (isComMarker_) resolveComValue();
                            std::string valExprQ = std::move(lastExpr_);
                            valExprQ = controlPropValueExpr(writeFnQ, valExprQ, *node.value);
                            c_.emitLine(writeFnQ + "(" + makeCtrlHwndArg(ctrlLower, itCtrlQ->second)
                                        + ", " + valExprQ + ");  /* qualified Control Property */");
                            return;
                        }
                    }
                }
            }
        }
        // P7.5: 非数组控件属性写入 ctrl.Property = value
        if (maExpr.object && maExpr.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& objId = static_cast<IdentifierExpr&>(*maExpr.object);
            std::string objLower = objId.name;
            std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
            // P16: WithEvents控件属性写入
            {
                // 账 #305 第378刀 (A): 类模块对象绑定的 WithEvents 控件变量 (Controls.Add 回来的
                // IDispatch 对象) 不能走句柄访问器 (vb6_SetControlText 会把对象指针当 HWND, 运行期错)。
                // 此处跳过 → 落到下方 knownObjectVars_ 泛型 COM 写 (vb6_ComSetProp)。
                auto itWECtrl = knownWithEventsCtrlVars_.find(objLower);
                if (itWECtrl != knownWithEventsCtrlVars_.end() && !witheventsCtrlObjVars_.count(objLower)) {
                    std::string writeFn = getControlPropWriteFn(itWECtrl->second, maExpr.memberName);
                    if (!writeFn.empty()) {
                        auto itOrig = knownWithEventsCtrlOrigNames_.find(objLower);
                        std::string weVarName = (itOrig != knownWithEventsCtrlOrigNames_.end()) ? itOrig->second : objLower;
                        emitExpr(*node.value);
                        std::string valExpr = std::move(lastExpr_);
                        valExpr = controlPropValueExpr(writeFn, valExpr, *node.value);  // Fix 194
                        c_.emitLine(writeFn + "(" + weVarName + ", " + valExpr + ");  /* WithEvents ctrl prop write */");
                        return;
                    }
                }
            }
            // Fix 161f-extlist: `lv.View = 3` / `lv.Sorted = False` —— lv 是**形参/
            // 局部持有的 ListView** (`Sub RefillList(lv As ListView)`)。槽变量本身就是
            // HWND, 走控件属性写表 (与上方 knownFormControls_ 同一口径, 只是 hwnd 实参
            // 用裸槽名而非 vb6_hwnd_ 前缀)。不认就落到后续 COM 晚绑定
            // `vb6_ComSetProp(lv, L"View", …)` —— 拿 HWND 当 IDispatch, 静默无效。
            if (listViewSlotVars_.count(objLower)
                && !knownFormControls_.count(objLower)) {
                std::string writeFnLv = getControlPropWriteFn(FrmControlType::ListView, maExpr.memberName);
                if (!writeFnLv.empty()) {
                    emitExpr(*node.value);
                    std::string valExprLv = std::move(lastExpr_);
                    valExprLv = controlPropValueExpr(writeFnLv, valExprLv, *node.value);
                    c_.emitLine(writeFnLv + "((void*)" + objLower + ", " + valExprLv + ");  /* ListView slot prop write */");
                    return;
                }
            }
            // 账 #399 扩展: `As <标准控件类>` 形参/局部 (`target As PictureBox`) 的普通属性写。
            // 声明期登记 ctrlVarType_ 但不在 knownFormControls_；不接会落 vb6_ComSetProp(裸 HWND)。
            // 接收者用 emitExpr 交付 (ByRef 形参是 `(*target)`，与形参 C 类型一致)。
            if (!knownFormControls_.count(objLower)
                && !knownUserControlCtrlVars_.count(objLower)) {
                FrmControlType writeTv = ctrlVarTypeOf(objLower);
                if (writeTv != FrmControlType::Unknown) {
                    std::string writeFnTv = getControlPropWriteFn(writeTv, maExpr.memberName);
                    if (!writeFnTv.empty()) {
                        emitExpr(*maExpr.object);
                        std::string hwTv = std::move(lastExpr_);
                        emitExpr(*node.value);
                        if (isComMarker_) resolveComValue();
                        std::string valTv = std::move(lastExpr_);
                        valTv = controlPropValueExpr(writeFnTv, valTv, *node.value);
                        c_.emitLine(writeFnTv + "((void*)" + hwTv + ", " + valTv
                                    + ");  /* ctrl-typed var prop write */");
                        return;
                    }
                }
            }
            auto itCtrl = knownFormControls_.find(objLower);
            if (itCtrl != knownFormControls_.end()) {
                // Fix 292: 同 cgen_setlet.cpp —— 同名 UserControl 必须优先走 .ctl 实例,
                // 否则内置 shim (vb6forms_listview.c 的 lvFind) 对 VB6_UserControlHost
                // 返回 NULL, `ListView1.Sorted = True` 这类写入会静默丢失。
                const bool isUC292 = knownUserControlCtrlVars_.find(objLower)
                                     != knownUserControlCtrlVars_.end();
                /* ucTreeView: 原先把**所有** UC 承载控件的写入都置空 writeFn, 于是
                   `ucTreeViewPlus1.Height = ...` (UC 并未声明 Height 可写成员) 落到
                   后续晚绑定路径, LHS 被发成 vb6_GetControlHeight(hwnd) = v (C2106,
                   Form1.c:987 / Form2.c:249)。只有当 .ctl 类**自己**声明了同名可写
                   成员时才让位给实例路径; 否则仍用控件属性写表。 */
                bool ucOwnsMember292 = false;
                if (isUC292) {
                    auto itUc292 = knownUserControlCtrlVars_.find(objLower);
                    if (itUc292 != knownUserControlCtrlVars_.end()) {
                        std::vector<ParameterInfo> wpUc292;
                        ucOwnsMember292 =
                            findClassMemberWriteParams(itUc292->second, maExpr.memberName,
                                                       false, wpUc292)
                            || findClassMemberWriteParams(itUc292->second, maExpr.memberName,
                                                          true, wpUc292);
                    }
                }
                std::string writeFn = (isUC292 && ucOwnsMember292)
                    ? std::string()
                    : getControlPropWriteFn(itCtrl->second, maExpr.memberName);
                if (!writeFn.empty()) {
                    emitExpr(*node.value);
                    // ImageList Picture fix: resolve COM marker on RHS before using value
                    // e.g. Picture2.Picture = ImageList1.ListImages(i).Picture
                    // Bug #3 fix: also detect vb6_ComIface_Picture* function return (e.g. QRCodegenBarcode)
                    bool rhsIsComPicture = false;
                    if (isComMarker_) {
                        if (comMemberName_ == "Picture" || comMemberName_ == "picture") {
                            rhsIsComPicture = true;
                            resolveComValue("Object");
                        } else {
                            resolveComValue();
                        }
                    } else if (lastExprIsComPicture_) {
                        rhsIsComPicture = true;
                        lastExprIsComPicture_ = false;  // consume the flag
                    }
                    std::string valExpr = std::move(lastExpr_);
                    // M22: Text/Caption property writes need BSTR value (Fix 194: 收敛到统一入口)
                    valExpr = controlPropValueExpr(writeFn, valExpr, *node.value);
                    // ImageList Picture fix: use SetControlPictureFromCom for COM IPictureDisp
                    if (rhsIsComPicture && writeFn.find("SetControlPicture") != std::string::npos) {
                        writeFn = "vb6_SetControlPictureFromCom";
                    }
                    c_.emitLine(writeFn + "(" + makeCtrlHwndArg(objLower, itCtrl->second) + ", " + valExpr + ");  /* Control Property */");
                    return;
                }
                // Task #43: writeFn 为空时不再告警落穿 — 控件属性 (如 SSTabEx1.Font /
                // SSTabEx1.TabHeight 等 OCX 增强/自定义属性) 由后续 P6.2 COM 晚绑定
                // 路径接管: LHS emitExpr 经 Fix 023e/089d 留 isComMarker_ (comObjExpr_
                // = 控件 hwnd) → vb6_ComSetProp(hwnd, L"Prop", packed)。
                // 前提是 P6.7 (cgen_assign_prop_write.inc) 的控件守卫已把这些形态
                // 从类 PropertySet 误接路径上拦下 (Task #43, 2026-02)。
            }
        }
    }

    // M22: 跨模块变量赋值 Module1.myName = expr → vb6_BSTR_Assign(&vb6_Module1_myName, expr)
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maExpr = static_cast<MemberAccessExpr&>(*node.target);
        if (maExpr.object && maExpr.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& objIdent = static_cast<IdentifierExpr&>(*maExpr.object);
            std::string objLower = objIdent.name;
            std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
            // Check if object is NOT a known variable → assume module name
            auto* objSym = symTab_.lookup(objIdent.name);
            if (!objSym) objSym = symTab_.lookupModule(objIdent.name);
            // 跨模块窗体**内建属性写** (`frmEditEvent.BorderStyle = 3`, frmInbox:1170):
            // 读侧 (form_builtin external-form) 交 vb6_GetBorderStyle(hwnd), 写侧
            // 必须走配对的 vb6_SetBorderStyle(hwnd, v) —— 此前落 Module.var 回退发
            // `vb6_GetBorderStyle(hwnd) = 3` (C2106 非左值)。
            if (objLower != Symbol::toLower(moduleName_)
                && knownFormModuleNames_.count(objLower)) {
                // 跨窗体控件的默认属性赋值：`frmJCDA.cmdQuery = True` 在 VB6 里是
                // CommandButton.Value 写（触发 _Click），不是写给窗体自身的属性/模块变量。
                if (const FrmControl* extDefCtrl = findExternalFormControl(objIdent.name, maExpr.memberName)) {
                    const char* extDefProp = getDefaultPropertyName(extDefCtrl->controlType);
                    std::string extDefWrite = extDefProp
                        ? getControlPropWriteFn(extDefCtrl->controlType, extDefProp) : std::string();
                    if (!extDefWrite.empty()) {
                        std::string extDefHwnd = "vb6_form_ctrl_" + cIdent(objIdent.name)
                            + "_" + cIdent(extDefCtrl->controlName) + "()";
                        emitExpr(*node.value);
                        std::string valExtDef = std::move(lastExpr_);
                        valExtDef = controlPropValueExpr(extDefWrite, valExtDef, *node.value);
                        c_.emitLine(extDefWrite + "(" + extDefHwnd + ", " + valExtDef
                                    + ");  /* external form ctrl default prop write: ."
                                    + std::string(extDefProp) + " */");
                        return;
                    }
                }
                std::string wfEf = getControlPropWriteFn(FrmControlType::Form, maExpr.memberName);
                if (!wfEf.empty()) {
                    std::string hwndEf = "vb6_form_hwnd_" + cIdent(objIdent.name) + "()";
                    emitExpr(*node.value);
                    std::string valEf = std::move(lastExpr_);
                    valEf = controlPropValueExpr(wfEf, valEf, *node.value);
                    c_.emitLine(wfEf + "(" + hwndEf + ", " + valEf + ");  /* external form prop write */");
                    return;
                }
                // 账 §54: 跨窗体**用户自定义 Property Let** (`dialog_ToneMapping.fi_HandleCopy
                // = fi_Handle`, DialogManager.bas:356) —— 它不在窗体内建属性表里, 以前落
                // Module.var 回退发裸 `fi_HandleCopy = …;` (整编 C2065, Dialogs.c:625)。
                // 唯一出口与同窗体里的写法同一枚: `vb6_<窗体>_prop_let_<属性>(值)`。
                // 归属判定抄 findModuleQualifiedFunction 那套 (isExternal + sourceModule),
                // 不能只按裸名查模块表 —— 同名属性在别的窗体上也是合法名字。
                if (wfEf.empty() && symTab_.moduleScope()) {
                    const std::string memEf = Symbol::toLower(maExpr.memberName);
                    const Symbol* letEf = nullptr;
                    for (const auto& [keyEf, sEf] : symTab_.moduleScope()->symbols()) {
                        if (!sEf || sEf->lowerName != memEf) continue;
                        if (sEf->kind != SymbolKind::PropertyLet) continue;
                        if (sEf->isExternal
                            && Symbol::toLower(sEf->sourceModule) == objLower) {
                            letEf = sEf.get();
                            break;
                        }
                    }
                    if (letEf) {
                        emitExpr(*node.value);
                        std::string valEf = std::move(lastExpr_);
                        c_.emitLine("vb6_" + cIdent(objIdent.name) + "_prop_let_"
                                    + cIdent(maExpr.memberName) + "(" + valEf
                                    + ");  /* external form prop let */");
                        return;
                    }
                }
            }

            bool isVarName = (objSym && (objSym->kind == SymbolKind::Variable || objSym->kind == SymbolKind::Parameter));
            // M22-fix: 补充检查cgen层跟踪集合，防止过程级UDT/类变量被误判为模块名
            if (!isVarName && knownUdtVars_.count(objLower)) isVarName = true;
            // Fix 086: Variant局部变量 (For Each Ctl In o) 也是合法的赋值目标对象 —
            // 成员写入走COM后期绑定 (vb6_ComSetProp), 而非 Module.X 回退 (C2065)
            if (!isVarName && knownVariantVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownClassVars_.find(objLower) != knownClassVars_.end()) isVarName = true;
            if (!isVarName && knownNewVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownObjectVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownTypedComVars_.count(objLower)) isVarName = true;
            if (!isVarName && knownIfaceVars_.count(objLower)) isVarName = true;
            // 账 #305 (R4 收口): 新式接口视图 (vb6_ivref_<I>*) 与 legacy 视图是同一句
            // 「这枚裸名是对象、不是模块名」。此前只认 legacy 那张名册 ⇒ `x.Label = v`
            // 落 Module.var 回退发 `vb6_x_Label` (k489 实测 C2065 ×2)。
            if (!isVarName && knownIvrefVars_.count(objLower)) isVarName = true;
            // 自类型过程作赋值目标 (`RibbonBar.Minimized = ...` / `RibbonBar.FontHeight = n`,
            // frmMain:426/434/1042 — `Public Function RibbonBar() As RibbonBar` 过程名=
            // 返回的 typelib 类名)。先调过程得 IDispatch, 属性按 COM SetProp 写。
            // 此前这里 objSym(Function) 只认"objLower==当前过程名"的 FnRet 形状,
            // 其余落 Module.var 回退/FnRetObj 发 vb6_ComSetProp((void*), ...) 空接收者。
            if (!isVarName) {
                // 模块作用域查找 (认 $pg 键) —— 全表 lookup 先命中同名 typelib ComClass。
                Symbol* stSymAs0 = symTab_.lookupModuleByKind(objIdent.name, SymbolKind::Function);
                if (!stSymAs0) stSymAs0 = symTab_.lookupModuleByKind(objIdent.name, SymbolKind::PropertyGet);
                objSym = stSymAs0;
            }
            if (!isVarName && objSym
                && (objSym->kind == SymbolKind::Function || objSym->kind == SymbolKind::PropertyGet)
                && !objSym->variableTypeName.empty()
                && Symbol::toLower(objSym->variableTypeName) == objLower
                && !knownLocalVars_.count(objLower)
                && !(currentProc_ && Symbol::toLower(currentProc_->name) == objLower)) {
                std::string stModAs0 = objSym->isExternal ? objSym->sourceModule : moduleName_;
                std::string stNameAs0 = objSym->name;
                if (objSym->kind == SymbolKind::PropertyGet)
                    stNameAs0 = "prop_get_" + stNameAs0;
                std::string stCallAs0 = cProcName(stNameAs0, objSym->access, stModAs0)
                                      + (isClassModule_ ? "((void*)me)" : "()");
                emitExpr(*node.value);
                std::string valAs0 = std::move(lastExpr_);
                std::string packAs0 = comPackExpr(*node.value);
                valAs0 = comUnpackForPack(packAs0, valAs0);
                c_.emitLine("vb6_ComSetProp(" + stCallAs0 + ", L\"" + maExpr.memberName
                            + "\", " + packAs0 + "(" + valAs0 + "));  /* self-typed proc SetProp */");
                return;
            }
            // Fix <vbeclipse>: 本模块自己的 Property Get 也是合法"对象表达式"
            // (ucSplitBar.ctl:161 `Folder.Relationship` / :176
            //   `Folder.Ratio = NewRatio` — Folder 是 Property Get 返回 Folder 类)。
            // 原状 objSym=PropertyGet 不被当变量 → "Module.var" 回退 → 接收者丢:
            //   `Ratio = NewRatio` 裸名 C2065 (ucSplitBar.c:204)。属性目标后交给
            //   prop_write/com_prop 路径按类属性写 vb6_Folder_prop_let_Ratio(...)。
            //   与 m22 的 PropertyGet 变量化 (cgen_expr_member_m22_module.inc:27-31) 对齐。
            if (!isVarName && objSym && objSym->kind == SymbolKind::PropertyGet
                && !objSym->isExternal) isVarName = true;

            // tB Inherits (ai/022 B09): `MyBase.X = v` 走基类面上的 Property Let / 数据字段。
            // 落到下面的 Module.var 回退就是 `vb6_MyBase_X = v` (C2065 未声明)。
            if (objLower == "mybase") {
                emitExpr(*node.value);
                std::string valMyBase09 = std::move(lastExpr_);
                if (tryEmitMyBaseAssign(maExpr, valMyBase09)) return;
            }

            // Fix 084o-4: 函数名引用返回 UDT 的字段赋值 ("FuncName.Field = expr").
            // VB6 函数体内可用函数名访问返回 UDT 的字段 (如 pvVfsOpen.FileName = STR_BUFFER).
            // 目标展开为 vb6_ret_FuncName.Field (与读取侧 cgen_expr.cpp:203 一致),
            // 而非误当 Module 变量展开为 vb6_FuncName_Field (未声明 + 类型错误).
            if (!isVarName && objSym && objSym->kind == SymbolKind::Function && !objSym->isExternal) {
                std::string curLower084o = currentProc_ ? currentProc_->name : std::string();
                std::transform(curLower084o.begin(), curLower084o.end(), curLower084o.begin(), ::tolower);
                // Fix 084o-5: 函数返回类实例时的字段赋值 ("FuncName.Field = expr",
                // 如 Set ConnInst.Conn = Me.Conn) → vb6_ret_FuncName->Field = expr,
                // 而非误当 Module 变量生成 vb6_FuncName_Field (C2065 未声明).
                bool isUdtRet084o = (currentReturnCType_.rfind("vb6_type_", 0) == 0);
                bool isClsRet084o = !isUdtRet084o
                    && currentReturnCType_.find("vb6_cls_") != std::string::npos;
                if (!curLower084o.empty() && objLower == curLower084o
                    && currentReturnVar_.size() > 8
                    && (isUdtRet084o || isClsRet084o)) {
                    // Fix <vbeclipse>: 函数返回**类实例**时, 其成员若是 Property Let
                    // (Perspective.cls `Public Property Let PerspectiveId`), 不是结构体
                    // 字段 → 走类属性写 vb6_<Cls>_prop_let_<M>((void*)ret, val), 否则
                    // `ret->PerspectiveId` 对 vb6_cls_Perspective 无此成员 → C2039
                    // (ucPerspective.c:1391 `p.PerspectiveId = PerspectiveId`).
                    if (isClsRet084o) {
                        std::string ct084o = currentReturnCType_;
                        while (!ct084o.empty()
                               && (ct084o.back() == '*' || ct084o.back() == ' ' || ct084o.back() == '\t'))
                            ct084o.pop_back();
                        std::string cls084o;
                        if (ct084o.size() > 8 && ct084o.compare(0, 8, "vb6_cls_") == 0)
                            cls084o = ct084o.substr(8);
                        if (!cls084o.empty()) {
                            std::string fn084o = resolveClassMemberCall(cls084o, maExpr.memberName);
                            // Fix <vbeclipse>: resolveClassMemberCall 按读方向优先返回
                            // vb6_Perspective_prop_get_PerspectiveId (Perspective.cls Get/Let
                            // 双方向), 写方向须改写为 _prop_let_ — 否则 "_prop_let_" 检查
                            // 不过 → 落到 FnRetUdt 字段写 `ret->PerspectiveId` C2039.
                            if (!fn084o.empty()
                                && fn084o.find("_prop_") != std::string::npos) {
                                std::string let084o = fn084o;
                                std::size_t pg084o = let084o.find("_prop_get_");
                                if (pg084o != std::string::npos)
                                    let084o = let084o.substr(0, pg084o) + "_prop_let_"
                                            + let084o.substr(pg084o + 10);
                                emitExpr(*node.value);
                                std::string val084o = std::move(lastExpr_);
                                Vb6Type valT084o = inferExprType(*node.value);
                                if ((valT084o == Vb6Type::Variant) || isVariantSlot(val084o, node.value.get()))
                                    val084o = "vb6_VariantToString(" + val084o + ")";
                                c_.emitLine(let084o + "((void*)" + currentReturnVar_ + ", "
                                            + val084o + ");  /* FnRetCls prop_let." + maExpr.memberName + " */");
                                return;
                            }
                        }
                    }
                    // 查返回 UDT 的字段类型 (与 inferUdtFieldVb6Type 相同的 udtMembers 查询)
                    std::string udtName084o = isUdtRet084o ? currentReturnCType_.substr(9) : std::string();
                    Symbol* udtSym084o = isUdtRet084o ? symTab_.lookupModule(udtName084o) : nullptr;
                    Vb6Type fldType084o = Vb6Type::Unknown;
                    if (udtSym084o && udtSym084o->kind == SymbolKind::UserDefinedType) {
                        std::string memLower084o = maExpr.memberName;
                        std::transform(memLower084o.begin(), memLower084o.end(), memLower084o.begin(), ::tolower);
                        for (auto& mi : udtSym084o->udtMembers) {
                            if (Symbol::toLower(mi.name) == memLower084o) { fldType084o = mi.type; break; }
                        }
                    }
                    std::string fieldAccess084o = currentReturnVar_
                        + (isUdtRet084o ? "." : "->") + cIdent(maExpr.memberName);
                    emitExpr(*node.value);
                    std::string valExpr084o = std::move(lastExpr_);
                    Vb6Type valType084o = inferExprType(*node.value);
                    bool valIsVariant084o = (valType084o == Vb6Type::Variant) || isVariantSlot(valExpr084o, node.value.get());
                    switch (fldType084o) {
                        case Vb6Type::String:
                            if (valIsVariant084o) valExpr084o = "vb6_VariantToString(" + valExpr084o + ")";
                            c_.emitLine("vb6_BSTR_Assign(&" + fieldAccess084o + ", " + valExpr084o + ");  /* FnRetUdt." + maExpr.memberName + " */");
                            return;
                        case Vb6Type::Long: case Vb6Type::Integer: case Vb6Type::Byte:
                        case Vb6Type::Boolean: case Vb6Type::ULong: case Vb6Type::LongPtr:
                            if (valIsVariant084o) valExpr084o = "vb6_VariantToLong(" + valExpr084o + ")";
                            c_.emitLine(fieldAccess084o + " = " + valExpr084o + ";  /* FnRetUdt." + maExpr.memberName + " */");
                            return;
                        case Vb6Type::Double: case Vb6Type::Single:
                        case Vb6Type::Currency: case Vb6Type::Date:
                            if (valIsVariant084o) valExpr084o = "vb6_VariantToDouble(" + valExpr084o + ")";
                            c_.emitLine(fieldAccess084o + " = " + valExpr084o + ";  /* FnRetUdt." + maExpr.memberName + " */");
                            return;
                        case Vb6Type::Variant:
                            // §B164 站⑥: UDT 的 Variant 成员也是一枚槽, 这两行与普通赋值那一站是
                            // 同一个决定 —— 抄在这里就少一位主人。发码逐字节沿用「清 + 搬」(flag=true)；
                            // 「这里的右值是不是借来的」按 Fix 232 那一问还没拍(台账 §B164 形⑥)。
                            emitVariantSlotStore(fieldAccess084o, "vb6_VariantFromValue(" + valExpr084o + ")", true);
                            return;
                        default:
                            c_.emitLine(fieldAccess084o + " = " + valExpr084o + ";  /* FnRetUdt." + maExpr.memberName + " */");
                            return;
                    }
                }
                // Fix 086: 函数名持有对象时的成员赋值 (json_ParseObject.CompareMode = 1,
                // json_ParseObject 是返回 Dictionary 的 Function). 此前误判为
                // Module.X → 生成未声明的 vb6_<fn>_<member> (C2065).
                // 此处处于 FnRetUdt 条件块内: objLower==当前过程名 且 kind 是
                // Function/PropertyGet, 仅需按返回C类型分流.
                if (currentReturnCType_.rfind("vb6_cls_", 0) == 0) {
                    emitExpr(*node.value);
                    std::string valExpr = std::move(lastExpr_);
                    c_.emitLine(currentReturnVar_ + "->" + cIdent(maExpr.memberName)
                                + " = " + valExpr + ";  /* FnRetObj." + maExpr.memberName + " */");
                    return;
                }
                // COM对象/void* 函数返回值 → COM后期绑定属性赋值
                emitExpr(*node.value);
                std::string valExpr = std::move(lastExpr_);
                std::string packFn = comPackExpr(*node.value);
                // Fix <vbeclipse> 2026-10-12: 右值整枚是 COM 调用结果时先拆堆 VARIANT*
                // (见 comUnpackForPack) —— 不拆则 vb6_ComPackValue(void*) 会把堆
                // VARIANT 当 IDispatch 去 AddRef ⇒ AV。
                valExpr = comUnpackForPack(packFn, valExpr);
                c_.emitLine("vb6_ComSetProp((void*)" + currentReturnVar_ + ", L\""
                            + maExpr.memberName + "\", " + packFn + "(" + valExpr
                            + "));  /* FnRetObj COM SetProp */");
                return;
            }

            // Fix 086: UDT返回属性的字段赋值 (CurLang.Index = 0) — VB6语义是修改
            // 属性返回的临时副本 (赋值被丢弃). 生成 属性调用.字段 的void表达式,
            // 而非 Module.X 回退 (C2065: vb6_CurLang_Index).
            if (!isVarName) {
                Symbol* propSym86 = symTab_.lookupModule(objIdent.name);
                if (propSym86 && propSym86->kind == SymbolKind::PropertyGet
                    && !propSym86->variableTypeName.empty()) {
                    Symbol* udtSym86 = lookupDotted(propSym86->variableTypeName);
                    if (udtSym86 && udtSym86->kind == SymbolKind::UserDefinedType) {
                        emitExpr(*node.value);  // RHS 副作用保留
                        std::string propFn86 = cProcName("prop_get_" + objIdent.name,
                            propSym86->access,
                            propSym86->isExternal ? propSym86->sourceModule : "");
                        std::string propCall86 = propFn86 + "("
                            + (isClassModule_ ? "(void*)me" : "") + ")";
                        c_.emitLine("(void)(" + propCall86 + "." + cIdent(maExpr.memberName)
                                    + ");  /* UDT prop copy assign (VB6 discards) */");
                        return;
                    }
                }
            }

            if (!isVarName && !knownFormControls_.count(objLower)) {
                if (std::getenv("C3_DBG_ST")) {
                std::cerr << "[ST-M22] obj=" << objIdent.name << " mem=" << maExpr.memberName
                          << " isVar=" << isVarName << " forms=" << knownFormModuleNames_.count(objLower)
                          << " wf=" << getControlPropWriteFn(FrmControlType::Form, maExpr.memberName) << std::endl;
            }
            // typelib appobject 全局单例的属性写 (`CommandBarsGlobalSettings.App = App`):
                // 与读取侧 (cgen_expr_member_form_builtin) 同一判定, 走 COM SetProp。
                // 此前落 Module.var 回退发成 vb6_X_GlobalSettings_App (C2065, frmMain:793)。
                {
                    Symbol* aoSymAs = symTab_.lookup(objIdent.name);
                    if (aoSymAs && aoSymAs->kind == SymbolKind::ComClass && aoSymAs->comIsAppObject
                        && !knownObjectVars_.count(objLower) && !knownTypedComVars_.count(objLower)) {
                        // `GlobalSettings.App = App` 特形: RHS 是 VB6 App 伪对象 — 编译版
                        // 没有 App 的 COM 对象 (ident_dispatch 发 (void*)0 哨兵)。NULL 塞进
                        // Codejock 的 put_App ⇒ 对方答类型不匹配 (Run-time error 13, 启动即弹)。
                        // 整句跳过 (对方内部有默认 App 解析)。
                        if (node.value->kind == ASTNodeKind::IdentifierExpr
                            && Symbol::toLower(static_cast<IdentifierExpr&>(*node.value).name) == "app"
                            && !knownLocalVars_.count("app") && !knownObjectVars_.count("app")) {
                            c_.emitLine("/* appobject .App = App skipped (no App COM object in compiled exe) */");
                            return;
                        }
                        std::string instAs = std::string("vb6_ComGlobalInstance(L\"") + aoSymAs->comProgId + "\")";
                        emitExpr(*node.value);
                        std::string valAs = std::move(lastExpr_);
                        Vb6Type valTAs = inferExprType(*node.value);
                        std::string packAs = "vb6_ComPackValue";
                        if (valTAs == Vb6Type::Object || valTAs == Vb6Type::Variant) {
                            packAs = "vb6_ComPackValue";
                        } else if (valTAs == Vb6Type::String) {
                            packAs = "vb6_ComPackBSTR";
                        } else if (valTAs == Vb6Type::Long || valTAs == Vb6Type::Integer
                                || valTAs == Vb6Type::Boolean) {
                            packAs = "vb6_ComPackInt";
                        } else if (valTAs == Vb6Type::Double || valTAs == Vb6Type::Single
                                || valTAs == Vb6Type::Date) {
                            packAs = "vb6_ComPackDouble";
                        }
                        valAs = comUnpackForPack(packAs, valAs);
                        c_.emitLine("vb6_ComSetProp(" + instAs + ", L\"" + maExpr.memberName
                                    + "\", " + packAs + "(" + valAs + "));  /* appobject SetProp */");
                        return;
                    }
                }
                // 账 #305 第M刀: MDIForm 的裸 `ActiveForm.Caption = v` 写侧。
                // 读侧 (cgen_expr_member_form_builtin / cgen_expr_ident_symbol) 已按
                // Me.ActiveForm 发 COM 读, 写侧这里此前落到 Module.var 回退,
                // 发出 `vb6_ActiveForm_Caption = ...` (C2065 未声明标识符, 实测
                // tests\ctlident 编译失败)。与读侧同一判定 (currentFormIsMDI_ +
                // 局部变量遮蔽闸), 接收者取当前窗体 HWND, 成员走 COM SetProp。
                if (currentFormIsMDI_ && objLower == "activeform"
                    && !knownLocalVars_.count(objLower)) {
                    std::string formHwndLhs = "vb6_hwnd_" + moduleName_;
                    auto itOrigLhs = knownFormControlOriginalNames_.find(knownFormName_);
                    if (itOrigLhs != knownFormControlOriginalNames_.end())
                        formHwndLhs = "vb6_hwnd_" + cIdent(itOrigLhs->second);
                    emitExpr(*node.value);
                    std::string valLhs = std::move(lastExpr_);
                    Vb6Type valTLhs = inferExprType(*node.value);
                    std::string packLhs = "vb6_ComPackValue";
                    if (valTLhs == Vb6Type::String) {
                        packLhs = "vb6_ComPackBSTR";
                    } else if (valTLhs == Vb6Type::Long || valTLhs == Vb6Type::Integer
                            || valTLhs == Vb6Type::Boolean) {
                        packLhs = "vb6_ComPackInt";
                    } else if (valTLhs == Vb6Type::Double || valTLhs == Vb6Type::Single
                            || valTLhs == Vb6Type::Date) {
                        packLhs = "vb6_ComPackDouble";
                    }
                    valLhs = comUnpackForPack(packLhs, valLhs);
                    c_.emitLine("vb6_ComSetProp((void*)vb6_ComGetObjectProp(" + formHwndLhs
                                + ", L\"ActiveForm\"), L\"" + maExpr.memberName + "\", "
                                + packLhs + "(" + valLhs + "));  /* MDIForm.ActiveForm SetProp */");
                    return;
                }
                // Module.varName = expr
                // When module is #included, use unprefixed name
                std::string modName = objIdent.name;
                std::string varName = cIdent(maExpr.memberName);
                std::string modLower = modName;
                std::transform(modLower.begin(), modLower.end(), modLower.begin(), ::tolower);
                // 标准模块 Public Property Let: `modSortCallback.SortColumn = Column`
                // 等带模块前缀的赋值原来落进 Module.varName 通用分支 →
                // `SortColumn = Column;` 未声明 (C2065)。命中外部模块 Property Let
                // 时直接调 vb6_<Mod>_prop_let_<Member>(value)。
                {
                    Symbol* modPropLet = symTab_.lookupModuleByKind(
                        maExpr.memberName, SymbolKind::PropertyLet);
                    if (!modPropLet) modPropLet = symTab_.lookupModuleByKind(
                        maExpr.memberName, SymbolKind::PropertySet);
                    if (modPropLet) {
                        std::string propMod = modPropLet->sourceModule;
                        if (propMod.empty()) propMod = modName;
                        if (Symbol::toLower(propMod) == modLower) {
                            emitExpr(*node.value);
                            std::string propVal = std::move(lastExpr_);
                            std::string propFn = cProcName(
                                "prop_let_" + modPropLet->name,
                                modPropLet->access, propMod);
                            c_.emitLine(propFn + "(" + propVal + ");");
                            return;
                        }
                    }
                }
                bool isIncluded = false;
                for (const auto& extMod : externalModules_) {
                    std::string extLower = extMod;
                    std::transform(extLower.begin(), extLower.end(), extLower.begin(), ::tolower);
                    if (extLower == modLower) { isIncluded = true; break; }
                }
                std::string memberAccess = isIncluded ? varName : ("vb6_" + cIdent(modName) + "_" + varName);
                emitExpr(*node.value);
                std::string valExpr = std::move(lastExpr_);
                std::string memLower = maExpr.memberName;
                std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                // M22: Check if cross-module variable is BSTR type
                // knownBstrVars_ only has current module's BSTR vars, so also check symbol table
                // 账 #305 第64刀 (blade-463): memSym 上提 —— 目标声明档既用于判 BSTR, 也用于
                //   下面的「跨模块全局 ← Variant」按目标档折算 (此前裸发 `x = <vb6_VARIANT>` → C2440)。
                Symbol* memSym = symTab_.lookupModule(maExpr.memberName);
                if (!memSym) memSym = symTab_.lookup(maExpr.memberName);
                bool isBstrVar = knownBstrVars_.count(memLower) > 0;
                if (!isBstrVar && memSym && memSym->kind == SymbolKind::Variable
                    && memSym->type == Vb6Type::String) {
                    isBstrVar = true;
                }
                // 账 #305 第64刀 (blade-463): 跨模块全局 `Mod.x = <Variant>` 补按目标声明档折算,
                //   逐族对齐局部/字段那条主人 (cgen_assign_value_sem.inc:640~667 / 836~901 / 908~931)
                //   的同款出口: String/Boolean/Double → `vb6_*_AssignFromVariant(&tgt, v)`;
                //   Single/Currency/Date/LongPtr/Object/整型族 → `tgt = <VariantToX(v)>` (整型再过
                //   narrowCheckAssign)。闸口 `isVariantSlot(valExpr, value)` 只认「已经发出来确是整只
                //   Variant」那一段 (信文本∪AST, 与 §11.137 同纪律), 且目标非 Variant/未知/数组才动
                //   ⇒ 存量「右值已是具体档 / 目标是 Variant」的写法逐字节不变。
                const std::string cmt463 = ";  /* Module." + maExpr.memberName + " */";
                // 安全谓词与 cgen_assign_value_sem.inc:356~361 同一口径: isVariantSlot 问文本为主
                //   (读口已交回具体标量那段答 false), 裸标识符再补问 knownVariantVars_; 末了反钉
                //   isScalarComReadText —— 声明是 Variant 但已发成具体标量读 (`vb6_ComCallInt(...)`)
                //   时不折, 否则套 VariantToLong(int) 又 C2440 (§11.139 同纪律: 信已经发出来的文本)。
                bool rhsVar463 = false;
                if (node.value) {
                    if (isVariantSlot(valExpr, node.value.get())) {
                        rhsVar463 = true;
                    } else if (node.value->kind == ASTNodeKind::IdentifierExpr) {
                        std::string idl463 = static_cast<IdentifierExpr&>(*node.value).name;
                        std::transform(idl463.begin(), idl463.end(), idl463.begin(), ::tolower);
                        if (knownVariantVars_.count(idl463)) rhsVar463 = true;
                    }
                    if (rhsVar463 && isScalarComReadText(valExpr)) rhsVar463 = false;
                }
                const Vb6Type tgtT463 = (memSym && memSym->kind == SymbolKind::Variable)
                                         ? memSym->type : Vb6Type::Unknown;
                const bool tgtArr463 = (static_cast<uint16_t>(tgtT463)
                                         & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                if (isBstrVar || tgtT463 == Vb6Type::String) {
                    if (rhsVar463)
                        c_.emitLine("vb6_BSTR_AssignFromVariant(&" + memberAccess + ", " + valExpr + ")" + cmt463);
                    else
                        c_.emitLine("vb6_BSTR_Assign(&" + memberAccess + ", " + valExpr + ")" + cmt463);
                    return;
                }
                if (rhsVar463 && !isBstrVar && tgtT463 != Vb6Type::Unknown
                    && tgtT463 != Vb6Type::Variant && !tgtArr463) {
                    switch (tgtT463) {
                    case Vb6Type::Boolean:
                        c_.emitLine("vb6_Bool_AssignFromVariant(&" + memberAccess + ", " + valExpr + ")" + cmt463); break;
                    case Vb6Type::Double:
                        c_.emitLine("vb6_Dbl_AssignFromVariant(&" + memberAccess + ", " + valExpr + ")" + cmt463); break;
                    case Vb6Type::Single:
                        emitGuardedStore(memberAccess + " = vb6_VariantToDouble(" + valExpr + ")" + cmt463); break;
                    case Vb6Type::Currency:
                        emitGuardedStore(memberAccess + " = vb6_CCur(vb6_VariantToDouble(" + valExpr + "))" + cmt463); break;
                    case Vb6Type::Date:
                        emitGuardedStore(memberAccess + " = vb6_CDate(" + valExpr + ")" + cmt463); break;
                    case Vb6Type::LongPtr: case Vb6Type::LongLong: case Vb6Type::ULongLong:
                        emitGuardedStore(memberAccess + " = vb6_VariantToLongPtr(" + valExpr + ")" + cmt463); break;
                    case Vb6Type::Object:
                        emitGuardedStore(memberAccess + " = vb6_VariantToObjectVal(" + valExpr + ")" + cmt463); break;
                    case Vb6Type::Long: case Vb6Type::ULong: case Vb6Type::Integer:
                    case Vb6Type::UInteger: case Vb6Type::Byte: case Vb6Type::SByte:
                        emitGuardedStore(memberAccess + " = " + narrowCheckAssign(
                            node.target.get(), node.value.get(),
                            "vb6_VariantToLong(" + valExpr + ")") + cmt463); break;
                    default:
                        c_.emitLine(memberAccess + " = " + valExpr + cmt463); break;
                    }
                    return;
                }
                c_.emitLine(memberAccess + " = " + valExpr + cmt463);
                return;
            }
        }
    }
