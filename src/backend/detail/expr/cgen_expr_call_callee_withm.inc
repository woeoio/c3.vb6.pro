// cgen_expr_call_callee_withm.inc - visit(IndexOrCallExpr&) 函数体片段：Fix 060 WithMemberExpr callee、callee 发射与控件方法拦截
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1010~1167 行，逐行未改。

    // ---- 账 #305 第399刀 (方案A 方法面): 控件类型形参/变量的 AddItem/RemoveItem/Clear。
    // 泛型 vb6_ComCall(裸HWND,"AddItem",…) 在原生列表窗口上 → OLEAUT32 当 IDispatch → 崩 (同 ItemData
    // 写那一族)。在 visit(IndexOrCallExpr) 入口就地发具体访问器 (复用设计期控件那一套 vb6_AddItemAt/
    // vb6_RemoveItem/vb6_Clear*), 接收者=emitExpr 取到的裸 C 变量名 (形参本就是 HWND)。
    if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maCv = static_cast<MemberAccessExpr&>(*node.callee);
        if (maCv.object && maCv.object->kind == ASTNodeKind::IdentifierExpr) {
            std::string cvLower = Symbol::toLower(static_cast<IdentifierExpr&>(*maCv.object).name);
            if (!knownFormControls_.count(cvLower) && !knownClassVars_.count(cvLower)) {
                FrmControlType cvT = ctrlVarTypeOf(cvLower);
                std::string memCv = Symbol::toLower(maCv.memberName);
                const bool isLB399 = (cvT == FrmControlType::ListBox || cvT == FrmControlType::ComboBox);
                const bool isM399 = (memCv == "additem" || memCv == "removeitem" || memCv == "clear");
                if (isLB399 && isM399) {
                    emitExpr(*maCv.object);
                    std::string hwCv = "(void*)" + std::move(lastExpr_);
                    if (memCv == "additem") {
                        std::string itemArg = "0";
                        if (!node.positional.empty()) {
                            emitExpr(*node.positional[0]);
                            if (isComMarker_) {
                                isComMarker_ = false; isEarlyBoundCom_ = false; earlyBoundSym_ = nullptr;
                                std::string om = std::move(comObjExpr_), mm = std::move(comMemberName_);
                                comObjExpr_.clear(); comMemberName_.clear();
                                itemArg = "vb6_ComGetStringProp(" + om + ", L\"" + mm + "\")";
                            } else {
                                itemArg = std::move(lastExpr_);
                            }
                        }
                        std::string idxArg = "-1";
                        if (node.positional.size() > 1) idxArg = ctrlIndexIntArg(*node.positional[1]);
                        std::string itemBs = node.positional.empty() ? itemArg
                            : wrapToBSTR(itemArg, *node.positional[0]);
                        c_.emitLine("vb6_AddItemAt(" + hwCv + ", " + itemBs + ", " + idxArg
                                  + ");  /* ctrl-var .AddItem (b399) */");
                        lastExpr_ = "0"; return;
                    } else if (memCv == "removeitem") {
                        std::string idxArg = "0";
                        if (!node.positional.empty()) idxArg = ctrlIndexIntArg(*node.positional[0]);
                        c_.emitLine("vb6_RemoveItem(" + hwCv + ", " + idxArg
                                  + ");  /* ctrl-var .RemoveItem (b399) */");
                        lastExpr_ = "0"; return;
                    } else {
                        std::string fnClr = controlZeroArgMethod(cvT, "clear");
                        c_.emitLine(fnClr + "(" + hwCv + ");  /* ctrl-var .Clear (b399) */");
                        lastExpr_ = "0"; return;
                    }
                }
            }
        }
    }

    // ---- 账 (prjNewAniGif): `With <工程内 UserControl 实例> : .Move l,t,w,h` ——
    // .ctl 类自己没有 Move ⇒ 它是**容器 Extender** 方法。此处直接拼成一次完整调用
    // (四个位置参数自己发, 不走 callee/pendingChainObj 协议 —— 那条路会把首参
    // 当成 this 拼进去)。缺省参数按 0 处理。
    if (node.callee && node.callee->kind == ASTNodeKind::WithMemberExpr
        && Symbol::toLower(static_cast<WithMemberExpr&>(*node.callee).memberName) == "move"
        && node.named.empty() && !node.positional.empty() && node.positional.size() <= 4
        && !withObjectVars_.empty() && !withObjectInfoStack_.empty()) {
        const auto& infoMw = withObjectInfoStack_.back();
        if (infoMw.kind == WithObjKind::ClassInstance && !infoMw.designerCtrlName.empty()) {
            std::string amw[4] = { "0", "0", "0", "0" };
            for (size_t i = 0; i < node.positional.size(); i++) {
                emitExpr(*node.positional[i]);
                if (isComMarker_) lastExpr_ = resolveComValue("Double");
                amw[i] = std::move(lastExpr_);
            }
            lastExpr_ = "{ vb6_UCInstMove(vb6_hwnd_" + infoMw.designerCtrlName + ", "
                      + amw[0] + ", " + amw[1] + ", " + amw[2] + ", " + amw[3]
                      + "); (void)0; }";
            return;
        }
    }

    // ---- Fix 158c: WithMemberExpr callee 带 **空括号** — With 块 UDT 动态/固定
    // 数组成员整体引用 .member() → 裸数组表达式 tempVar->member (不带调用括号).
    // 与下方 Fix 060 Pattern B 相同判定, 但不消费 positional (空).
    // 否则 fallback 把 .member() 当函数调用 emit 成 tempVar->member() → C2064
    // (VBFlexGrid.ctl ClearGrid: With VBFlexGridCells.Rows(iRow):
    //     .Cols() = VBFlexGridDefaultCols.Cols() — LHS/RHS 都是整体数组引用).
    if (node.callee && node.callee->kind == ASTNodeKind::WithMemberExpr
        && node.positional.empty() && node.named.empty()
        && !withObjectVars_.empty() && !withObjectInfoStack_.empty()) {
        auto& wmExpr158 = static_cast<WithMemberExpr&>(*node.callee);
        const auto& info158 = withObjectInfoStack_.back();
        if (info158.kind == WithObjKind::Unknown) {
            const std::string& tempVar158 = withObjectVars_.back();
            std::string tempLower158 = Symbol::toLower(tempVar158);
            auto it158 = knownUdtVars_.find(tempLower158);
            if (it158 != knownUdtVars_.end()) {
                const std::string prefix158c = "vb6_type_";
                const std::string& udtCType158 = it158->second;
                if (udtCType158.size() > prefix158c.size()
                    && udtCType158.compare(0, prefix158c.size(), prefix158c) == 0) {
                    std::string udtName158 = udtCType158.substr(prefix158c.size());
                    Symbol* udtSym158 = symTab_.lookupModule(udtName158);
                    if (udtSym158 && udtSym158->kind == SymbolKind::UserDefinedType) {
                        std::string memLower158 = Symbol::toLower(wmExpr158.memberName);
                        for (auto& mi158 : udtSym158->udtMembers) {
                            if (Symbol::toLower(mi158.name) == memLower158) {
                                if (mi158.isArrayDynamic || mi158.arraySize > 0) {
                                    lastExpr_ = tempVar158 + "->" + cIdent(mi158.name);
                                    return;
                                }
                                break;
                            }
                        }
                    }
                }
            }
        }
    }

    // ---- Fix 060: WithMemberExpr callee with positional args — With block UDT array field ----
    // 处理 With 块内 .Data(index) 模式, 其中 .Data 是 UDT 动态数组字段
    // WithMemberExpr 不同于 MemberAccessExpr, 需要单独处理
    if (node.callee && node.callee->kind == ASTNodeKind::WithMemberExpr
        && !node.positional.empty() && node.named.empty()
        && !withObjectVars_.empty() && !withObjectInfoStack_.empty()) {
        auto& wmExpr = static_cast<WithMemberExpr&>(*node.callee);
        const auto& info = withObjectInfoStack_.back();
        // 账 #476 §B190: 这一支从"只认 Unknown"扩成 Unknown ∪ ClassInstance ——
        // `With o` (o 是工程类实例) 的 info.kind 实测就是 **Unknown** (类实例没被分类),
        // 所以类臂必须落在**同一支内部** (放在 UDT 那一支没接住之后), 不能另起 else if。
        if (info.kind == WithObjKind::Unknown
            || info.kind == WithObjKind::ClassInstance) {
            // UDT With block — 查找 UDT 类型
            const std::string& tempVar = withObjectVars_.back();
            std::string tempLower = Symbol::toLower(tempVar);
            auto it = knownUdtVars_.find(tempLower);
            if (it != knownUdtVars_.end()) {
                const std::string prefix = "vb6_type_";
                const std::string& udtCType = it->second;
                if (udtCType.size() > prefix.size()
                    && udtCType.compare(0, prefix.size(), prefix) == 0) {
                    std::string udtName = udtCType.substr(prefix.size());
                    Symbol* udtSym = symTab_.lookupModule(udtName);
                    if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                        std::string memLower = Symbol::toLower(wmExpr.memberName);
                        // 账 #476 §B190 (拍板: 路由只消费出口): 档位只问那一枚出口。
                        MemberArrayDecl madW;
                        const bool wIsDynArr =
                            resolveMemberArrayDecl(udtCType, std::string(),
                                                   wmExpr.memberName, madW);
                        for (auto& mi : udtSym->udtMembers) {
                            if (Symbol::toLower(mi.name) == memLower) {
                                bool isHandled = false;
                                if (mi.arraySize > 0) {
                                    // Pattern A: 固定大小数组字段 → tempVar->member[idx]
                                    // Fix 081j-2: With 块临时变量是指针，用 -> 访问成员
                                    // 账 #262: 括号层数与 obj.member(i, j) 那一形同一条出口
                                    // (udtFixedMemberIndex)，两形必须答同一串下标。
                                    lastExpr_ = udtFixedMemberIndex(
                                        tempVar + "->" + cIdent(mi.name),
                                        node.positional, mi.arrayRank);
                                    isHandled = true;
                                } else if (wIsDynArr && !node.positional.empty()) {
                                    // Pattern B: 动态数组字段 → VB6_SA_AT / VB6_SA_ND_AT2|3|N
                                    // Fix 081j-2: With 块临时变量是指针，用 -> 访问成员
                                    // Fix 092s: 同 3626 — UDT 元素类型成员数组 (档位由出口答)
                                    // §38: 秩数由实参个数决定，出口与 member 站共用
                                    // udtDynMemberIndex (秩 2 以前落空 ⇒ `.pixelData(0,0)` ⇒ C2064)。
                                    lastExpr_ = udtDynMemberIndex(
                                        madW.elemCType, tempVar + "->" + cIdent(mi.name),
                                        node.positional);
                                    isHandled = true;
                                }
                                if (isHandled) return;
                                break;
                            }
                        }
                    }
                }
            }
            // 账 #476 §B190 (拍板: 路由只消费出口): 上面 UDT 那一支没接住 ⇒ 再问**类成员**。
            // `With o: .Field(i)` 里的 Field 是类成员的动态数组 —— 这一臂以前整条落空, 于是
            // 发成 `tempVar->Field(i)`: 在调用 `vb6_SafeArray1D*` 指针 (cl C2064)。
            // 类名两个来源: info.className (ClassInstance 时有) 或 knownClassVars_ 里的
            // 临时变量 (Unknown 时走这条) —— 与 `obj.Field(i)` 那一臂问同一个出口。
            {
                const std::string& tempVar2 = withObjectVars_.back();
                std::string wCls = info.className;
                if (wCls.empty()) {
                    auto cIt = knownClassVars_.find(Symbol::toLower(tempVar2));
                    if (cIt != knownClassVars_.end()) wCls = cIt->second;
                }
                if (!wCls.empty()) {
                    MemberArrayDecl madWc;
                    const bool wClsIsDynArr =
                        resolveMemberArrayDecl(std::string(), wCls, wmExpr.memberName, madWc);
                    if (wClsIsDynArr && !node.positional.empty()) {
                        // §38: 与 UDT 那一支同一个出口 (秩数由实参个数决定)
                        lastExpr_ = udtDynMemberIndex(
                            madWc.elemCType, tempVar2 + "->" + cIdent(wmExpr.memberName),
                            node.positional);
                        return;
                    }
                }
            }
        } else if (info.kind == WithObjKind::FormControl
                   && (info.ctrlType == FrmControlType::ListBox
                       || info.ctrlType == FrmControlType::ComboBox)) {
            // Fix 152e: With 块内 ListBox/ComboBox 的**可索引属性读取** —
            // `.ItemData(i)` / `.List(i)` / `.Selected(i)` (callee 是
            // WithMemberExpr 且带索引实参)。不拦截时走通用路径: 先 visit
            // (WithMemberExpr) 发 `vb6_GetItemData(tempVar)` (cgen_expr_with.cpp
            // 的 FormControl 读只喂 hwnd 单参, RTL 需 (void* hwnd, int idx) 两参)
            // → C2198 "太少实参", 再把索引当函数调用拼 `(i)` → C2064.
            // 与 P13.3b (MemberAccessExpr 同位) 一致: 直接生成 fn(hwnd, idx).
            const std::string& tempVar = withObjectVars_.back();
            std::string memLower152 = Symbol::toLower(wmExpr.memberName);
            const char* fn152 = nullptr;
            if (memLower152 == "list") fn152 = "vb6_GetListItem";
            else if (memLower152 == "selected") fn152 = "vb6_GetSelected";
            else if (memLower152 == "itemdata") fn152 = "vb6_GetItemData";
            if (fn152) {
                std::string idx152 = ctrlIndexIntArg(*node.positional[0]);
                lastExpr_ = std::string(fn152) + "((void*)" + tempVar + ", " + idx152
                          + ")  /* With indexed ctrl prop */";
                return;
            }
            // Fix 152f: With 块内 ListBox/ComboBox 的**方法调用** —
            // `.AddItem(item[, index])` / `.RemoveItem(index)`. 这两者既不在
            // getControlPropReadFn (非属性) 也不在通用路径里映射, 原会退化成
            // `tempVar.AddItem` → HWND__.AddItem → C2039 "不是 HWND__ 的成员"
            // (VBFlexGrid demo 里 219 处, 全部 .AddItem)。直接映射到 RTL。
            if (memLower152 == "additem") {
                emitExpr(*node.positional[0]);
                std::string item152 = std::move(lastExpr_);
                /* 2026-11-15: 第二枚实参是插入位置 (VB6 `AddItem item[, index]`)。
                 * 旧口径只收 item ⇒ `AddItem "所有帧", 0` 被当成追加, 列表顺序反了。 */
                std::string idx152 = "-1";
                if (node.positional.size() > 1) {
                    idx152 = ctrlIndexIntArg(*node.positional[1]);
                }
                lastExpr_ = "vb6_AddItemAt((void*)" + tempVar + ", "
                          + wrapToBSTR(item152, *node.positional[0]) + ", " + idx152
                          + ")  /* With ctrl .AddItem */";
                return;
            }
            if (memLower152 == "removeitem") {
                std::string idx152r = ctrlIndexIntArg(*node.positional[0]);
                lastExpr_ = "vb6_RemoveItem((void*)" + tempVar + ", " + idx152r
                          + ")  /* With ctrl .RemoveItem */";
                return;
            }
        }
    }

    // Fix 110b: 控件数组元素默认属性读取 — VB6 里 `TxtARGB(0)` 等价于
    // `TxtARGB(0).Text` (TextBox 控件数组元素的默认属性).
    // 不处理时 callee 的 IdentifierExpr 会先展开成默认属性读取
    // `vb6_GetControlText(vb6_hwnd_TxtARGB)`, 再被拼上 `(0)` →
    // `vb6_GetControlText(vb6_hwnd_TxtARGB)(0)` (C2064 / C2106).
    // P7.6e: 同形 Me 限定 `Me.cmdList(i)` / 默认实例名 / UserControl 限定 ——
    // 此前 callee 是 MemberAccessExpr 直接落 COM 调窗体 HWND "cmdList"（438，
    // SnowCalcBox `Load Me.cmdList(i)` 实测）。
    if (!node.positional.empty()) {
        std::string caName110;
        if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr) {
            caName110 = static_cast<IdentifierExpr&>(*node.callee).name;
        } else if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maCa110 = static_cast<MemberAccessExpr&>(*node.callee);
            if (maCa110.object && maCa110.object->kind != ASTNodeKind::IndexOrCallExpr) {
                bool baseIsThisModule = (maCa110.object->kind == ASTNodeKind::MeExpr);
                if (maCa110.object->kind == ASTNodeKind::IdentifierExpr) {
                    std::string baseLower = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*maCa110.object).name);
                    baseIsThisModule = (baseLower == "me" || baseLower == "usercontrol"
                                        || baseLower == Symbol::toLower(moduleName_)
                                        || (!knownFormName_.empty() && baseLower == knownFormName_));
                }
                if (baseIsThisModule) caName110 = maCa110.memberName;
            }
        }
        if (!caName110.empty()) {
            std::string caLower110 = Symbol::toLower(caName110);
            if (knownControlArrays_.count(caLower110)) {
                auto itCtrl110 = knownFormControls_.find(caLower110);
                if (itCtrl110 != knownFormControls_.end()) {
                    const char* defProp110 = getDefaultPropertyName(itCtrl110->second);
                    std::string readFn110 = defProp110
                        ? getControlPropReadFn(itCtrl110->second, defProp110) : std::string();
                    std::string orig110 = knownFormControlOriginalNames_.count(caLower110)
                        ? knownFormControlOriginalNames_[caLower110] : caName110;
                    if (suppressDefaultProp_) {
                        // Fix <c3-menu3d>: 控件数组元素作 **With 目标** (With ImgMenu(ImgNum)):
                        // VB6 绑定控件对象而非其默认属性 Picture. 此处分流交付元素 HWND 访问器,
                        // 让 cgen_with 生成 `HWND _vb6_with_N = (HWND)vb6_CtrlArr_GetAt(...)`,
                        // 块内 .Picture/.AutoRedraw/.Visible 等经 With 控件属性表写回控件本身.
                        std::string idxArg110w = ctrlIndexIntArg(*node.positional[0]);
                        lastExpr_ = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(orig110)
                                  + ", " + idxArg110w + ")  /* ctrl array elem hwnd (With base) */";
                        return;
                    }
                    if (!readFn110.empty()) {
                        std::string idxArg110 = ctrlIndexIntArg(*node.positional[0]);
                        lastExpr_ = readFn110 + "(vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(orig110)
                                  + ", " + idxArg110 + "))  /* ctrl array default prop */";
                        return;
                    }
                    // 无默认属性读函数的控件数组元素 (如工程内 UserControl) 作值/实参时
                    // 直接交付元素句柄，不走窗体 COM GetProp。
                    std::string idxArg110h = ctrlIndexIntArg(*node.positional[0]);
                    lastExpr_ = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(orig110)
                              + ", " + idxArg110h + ")  /* ctrl array elem hwnd */";
                    return;
                }
            }
        }
    }

    // P13.3b: 控件可索引属性读取 — cmbBalloonTooltip.List(0) / .Selected(0) / .ItemData(0).
    // callee 是 MemberAccessExpr(控件, 属性) 且带索引实参时, RTL 读函数需要 hwnd + idx
    // 两个实参; 若走通用路径, 先发 vb6_GetListItem(vb6_hwnd_X) 再拼 (0) →
    // vb6_GetListItem(hwnd)(0) (C2064 把索引当函数调用). 与 Fix 110b 控件数组
    // 默认属性读取同位拦截: 直接生成 vb6_GetListItem((void*)vb6_hwnd_X, idx).
    if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr
        && !node.positional.empty()) {
        auto& maC131 = static_cast<MemberAccessExpr&>(*node.callee);
        if (maC131.object) {
            // 支持裸控件 `List1.List(i)` 与本窗体限定 `Me.List1.List(i)` /
            // `frmMain.List1.List(i)`（后者内层是 MemberAccess(Me/frm, List1)）。
            std::string mcCtrlName131;
            bool mcIsLocalCtrlVar131 = false;
            if (maC131.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& mcId131 = static_cast<IdentifierExpr&>(*maC131.object);
                mcCtrlName131 = mcId131.name;
                mcIsLocalCtrlVar131 = true;
            } else if (maC131.object->kind == ASTNodeKind::MemberAccessExpr) {
                auto& qa131 = static_cast<MemberAccessExpr&>(*maC131.object);
                if (qa131.object && qa131.object->kind != ASTNodeKind::IndexOrCallExpr) {
                    bool baseIsThisForm131 = (qa131.object->kind == ASTNodeKind::MeExpr);
                    if (qa131.object->kind == ASTNodeKind::IdentifierExpr) {
                        std::string baseLower131 = Symbol::toLower(
                            static_cast<IdentifierExpr&>(*qa131.object).name);
                        baseIsThisForm131 = (baseLower131 == "me" || baseLower131 == "usercontrol"
                            || baseLower131 == Symbol::toLower(moduleName_)
                            || (!knownFormName_.empty() && baseLower131 == knownFormName_));
                    }
                    if (baseIsThisForm131) mcCtrlName131 = qa131.memberName;
                }
            }
            std::string mcLower131 = Symbol::toLower(mcCtrlName131);
            auto itCtrl131 = knownFormControls_.find(mcLower131);
            // 账 #305 第399刀 (方案A, 索引读面): 控件类型形参/变量的 `.List(i)`/`.ItemData(i)`/`.Selected(i)`
            // —— 不在 knownFormControls_, 但 ctrlVarTypeOf 认它 → 用裸变量 (形参就是 HWND) 当 hwnd。
            // 仅读语境 (LHS 写交写面, 否则 getter 赋值 → C2106)。
            FrmControlType cvT131 = (itCtrl131 != knownFormControls_.end())
                ? itCtrl131->second : ctrlVarTypeOf(mcLower131);
            const bool cvVar131 = mcIsLocalCtrlVar131 && !suppressVirtDispatch_
                && (itCtrl131 == knownFormControls_.end())
                && cvT131 != FrmControlType::Unknown;
            // C29-1b: 文件系统三控件的原生窗口就是 LISTBOX / COMBOBOX, 可索引属性
            // 与 ListBox 完全同一批 RTL 读函数, 所以拦截面必须一起放宽 —— 否则
            // dirList.List(0) 落到成员读函数那条单参路径, 发成 vb6_GetListItem(hwnd)(0)。
            if (!mcLower131.empty()
                && (itCtrl131 != knownFormControls_.end() || cvVar131)
                && (cvT131 == FrmControlType::ListBox
                    || cvT131 == FrmControlType::ComboBox
                    || cvT131 == FrmControlType::DirListBox
                    || cvT131 == FrmControlType::FileListBox
                    || cvT131 == FrmControlType::DriveListBox)) {
                std::string prop131 = maC131.memberName;
                std::transform(prop131.begin(), prop131.end(), prop131.begin(), ::tolower);
                const char* fn131 = nullptr;
                if (prop131 == "list") fn131 = "vb6_GetListItem";
                else if (prop131 == "selected") fn131 = "vb6_GetSelected";
                else if (prop131 == "itemdata") fn131 = "vb6_GetItemData";
                if (fn131) {
                    std::string hwnd131;
                    if (cvVar131) {
                        hwnd131 = "(void*)" + mcCtrlName131;   // 形参原大小写裸名 (就是 HWND)
                    } else {
                        std::string orig131 = knownFormControlOriginalNames_.count(mcLower131)
                            ? knownFormControlOriginalNames_[mcLower131] : mcCtrlName131;
                        if (knownControlArrays_.count(mcLower131)) {
                            // `Me.Arr(i).List(...)` isn't this shape (member is List on array
                            // object itself only in invalid VB6); keep single-handle path.
                            hwnd131 = "(void*)vb6_hwnd_" + cIdent(orig131);
                        } else {
                            hwnd131 = "(void*)vb6_hwnd_" + cIdent(orig131);
                        }
                    }
                    std::string idx131 = ctrlIndexIntArg(*node.positional[0]);
                    lastExpr_ = std::string(fn131) + "(" + hwnd131
                              + ", " + idx131 + ")  /* indexed ctrl prop */";
                    return;
                }
            }
        }
    }

    // M22: 设置asCallCallee_标志, 让IdentifierExpr知道当前是函数调用callee上下文
    // 这确保递归调用时(如 Factorial(n-1))返回函数名而非返回值变量
    // Fix 015: 加 save/restore. 原代码硬编码 `asCallCallee_=false` 会丢失嵌套 callee
    // 上下文 (如 CallStmt→MemberAccessExpr.Fix015→IndexOrCallExpr 链中, 内层 IndexOrCallExpr
    // 反复重置成 false, 外层 Fix 015 看到的是 false 而非 CallStmt 设置的 true).
    // 同时清空 pendingChainObj_ 防止跨调用泄漏 (Fix 015 在 callee emission 时设置).
    pendingChainObj_.clear();
    bool savedAsCallCallee = asCallCallee_;
    asCallCallee_ = true;
    emitExpr(*node.callee);
    asCallCallee_ = savedAsCallCallee;
    std::string callee = std::move(lastExpr_);
    // 第三百七十三刀: `With Me`（窗体模块）体内的 `.Proc` —— 本窗体自有的 Sub/Function。
    // 上面那一发把接收者当宿主 COM 成员解（comObjExpr_ = _vb6_with_N, memberName = Proc），
    // 宿主表里没有用户过程 ⇒ 438（探针 `.temp/probe_subarg2` 的 b3）。
    // 这里换回与 `Me.Proc` 同一枚名字出口（cgen_expr_member_form_builtin.inc 那一段同源），
    // 实参由下游按函数形参表打包。
    if (isComMarker_ && node.callee && node.callee->kind == ASTNodeKind::WithMemberExpr
        && !withObjectInfoStack_.empty() && withObjectInfoStack_.back().selfFormSubject) {
        Symbol* p373 = symTab_.lookupModule(comMemberName_);
        if (p373 && !p373->isExternal
            && (p373->sourceModule.empty()
                || Symbol::toLower(p373->sourceModule) == Symbol::toLower(moduleName_))
            && (p373->kind == SymbolKind::Sub || p373->kind == SymbolKind::Function)) {
            callee = cProcName(p373->name, p373->access);
            isComMarker_ = false;
            comObjExpr_.clear();
            comMemberName_.clear();
        }
    }

    // Bug #3 fix: 清除COM Picture标志 — 每次新的IndexOrCallExpr重置
    // 后续根据被调用函数的返回类型重新设置
    lastExprIsComPicture_ = false;

    // Fix 032: args (positional + named + early-COM 早期路径) 是 值上下文, 不可能是
    // callee 上下文. 外层 CallStmt(2159-2162) 或嵌套 IndexOrCallExpr 可能把
    // asCallCallee_ 留在 true 状态. 若不强制 false, 后续所有 emitExpr(子表达式)
    // 作为参数发联时, 会被 IdentifierExpr 的自引用检查 (line ~199-213) 误判为
    // callee 上下文, 导致 Property Get / Function 返回值变量名引用错误地返回
    // 过程名 (如 vb6_cTlsReMaster_LocalHostName 而非 vb6_ret_LocalHostName).
    // RAII: 函数退出时 (任何 return 或自然走到末尾) 自动恢复为 savedAsCallCallee.
    struct CallCalleeValueScope {
        bool& ref;
        bool saved;
        CallCalleeValueScope(bool& r, bool s) : ref(r), saved(s) { ref = false; }
        ~CallCalleeValueScope() { ref = saved; }
    } _argsValueScope{asCallCallee_, savedAsCallCallee};
    (void)_argsValueScope;  // suppress unused-warning

    // --- P7.9: WebBrowser控件方法调用 ---
    // Navigate/GoBack/GoForward/Refresh via isComMarker_ flag set by MemberAccessExpr
    if (isComMarker_) {
        auto itCtrl = knownFormControls_.find(comObjExpr_);
        if (itCtrl != knownFormControls_.end() && itCtrl->second == FrmControlType::WebBrowser) {
            isComMarker_ = false;
            std::string method = std::move(comMemberName_);
            std::string ctrlName = cIdent(knownFormControlOriginalNames_.count(comObjExpr_) ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
            comObjExpr_.clear();
            comMemberName_.clear();
            if (method == "navigate") {
                std::string urlArg = "0";
                if (!node.positional.empty()) {
                    emitExpr(*node.positional[0]);
                    urlArg = std::move(lastExpr_);
                }
                lastExpr_ = "(void)vb6_WebViewNavigate((void*)vb6_hwnd_" + ctrlName + ", " + urlArg + ")";
                return;
            } else if (method == "goback" || method == "goforward" || method == "refresh") {
                // Simplified: not yet implemented
                lastExpr_ = "(void)0";
                return;
            }
        }
    }

    // C30-5: Adodc / DataGrid 的方法面。这两枚都是 C3 自己实现的控件，方法不走 COM，
    // 也不走 vb6_Data_Self 那条已撤的透传路 —— 直接发 RTL 函数。
    // Refresh 在 VB6 里是“真重新开”：Adodc 那条会重建连接+游标（翻译连接串），
    // DataGrid 那条只重读行列数并重绘。
    if (isComMarker_) {
        auto itCtrl = knownFormControls_.find(comObjExpr_);
        if (itCtrl != knownFormControls_.end() &&
            (itCtrl->second == FrmControlType::Adodc || itCtrl->second == FrmControlType::DataGrid
             || itCtrl->second == FrmControlType::MshFlexGrid)) {
            isComMarker_ = false;
            std::string method = std::move(comMemberName_);
            std::string ctrlName = cIdent(knownFormControlOriginalNames_.count(comObjExpr_) ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
            FrmControlType ct = itCtrl->second;
            comObjExpr_.clear();
            comMemberName_.clear();
            // C30-6: MSHFlexGrid —— 字符串矩阵的方法面（AddItem/RemoveItem/Clear/ClearStructure/Refresh）。
            // 与 ListBox 那组同一个道理：不拦就发成 vb6_ComCall(hwnd, …)，静默无效。
            if (ct == FrmControlType::MshFlexGrid) {
                std::string hw = "vb6_hwnd_" + ctrlName;
                if (method == "refresh") {
                    lastExpr_ = "vb6_MshFlexGrid_Refresh((void*)" + hw + ")";
                    return;
                }
                if (method == "clear") {
                    c_.emitLine("vb6_MshFlexGrid_Clear((void*)" + hw + ");  /* MSHFlexGrid.Clear */");
                    lastExpr_ = "0";
                    return;
                }
                if (method == "clearstructure") {
                    c_.emitLine("vb6_MshFlexGrid_ClearStructure((void*)" + hw + ");  /* MSHFlexGrid.ClearStructure */");
                    lastExpr_ = "0";
                    return;
                }
                if (method == "additem") {
                    std::string itemArg = "0";
                    if (!node.positional.empty()) {
                        emitExpr(*node.positional[0]);
                        if (isComMarker_) {   // 实参是 COM 属性读 ⇒ 直接取字符串属性
                            isComMarker_ = false;
                            isEarlyBoundCom_ = false;
                            earlyBoundSym_ = nullptr;
                            std::string objM = std::move(comObjExpr_);
                            std::string memM = std::move(comMemberName_);
                            comObjExpr_.clear();
                            comMemberName_.clear();
                            itemArg = "vb6_ComGetStringProp(" + objM + ", L\"" + memM + "\")";
                        } else {
                            itemArg = std::move(lastExpr_);
                        }
                    }
                    c_.emitLine("vb6_MshFlexGrid_AddItem((void*)" + hw + ", " + itemArg + ");  /* MSHFlexGrid.AddItem */");
                    lastExpr_ = "0";
                    return;
                }
                if (method == "removeitem") {
                    std::string idxArg = "0";
                    if (!node.positional.empty()) {
                        emitExpr(*node.positional[0]);
                        idxArg = std::move(lastExpr_);
                    }
                    c_.emitLine("vb6_MshFlexGrid_RemoveItem((void*)" + hw + ", " + idxArg + ");  /* MSHFlexGrid.RemoveItem */");
                    lastExpr_ = "0";
                    return;
                }
            }
            if (ct == FrmControlType::Adodc && method == "refresh") {
                lastExpr_ = "(void)vb6_Adodc_Refresh((void*)vb6_hwnd_" + ctrlName + ")";
                return;
            }
            if (ct == FrmControlType::DataGrid) {
                if (method == "refresh") {
                    lastExpr_ = "vb6_DataGrid_Refresh((void*)vb6_hwnd_" + ctrlName + ")";
                    return;
                }
                if (method == "rebind") {
                    lastExpr_ = "vb6_DataGrid_ReBind((void*)vb6_hwnd_" + ctrlName + ")";
                    return;
                }
                if (method == "clearselrows") {
                    lastExpr_ = "vb6_DataGrid_ClearSelRows((void*)vb6_hwnd_" + ctrlName + ")";
                    return;
                }
            }
        }
    }

    // 账 #278 §B124: 这里原来有一格 `vb6_Data_Self(` 透传形态的直译 (Refresh/Move*/Fields)，
    // 与 cgen_expr_call_com_bind.inc / cgen_util_com.cpp / cgen_call.cpp 里那三格同属一代：
    // 那个前缀今天没有任何发射者 ⇒ 恒假，已随九形探针量过并撤掉。recordset 一律走
    // memberobj 的真 IDispatch (`vb6_Data_RecordsetObj` + vb6_Com*)。

    // P13.3: ListBox/ComboBox methods (AddItem/RemoveItem/Clear/List) via isComMarker_ flag
    if (isComMarker_) {
        std::string comKey399 = Symbol::toLower(comObjExpr_);
        auto itCtrl = knownFormControls_.find(comKey399);
        FrmControlType mT399 = (itCtrl != knownFormControls_.end())
            ? itCtrl->second : ctrlVarTypeOf(comKey399);
        const bool varM399 = (itCtrl == knownFormControls_.end())
            && (mT399 == FrmControlType::ListBox || mT399 == FrmControlType::ComboBox);
        if ((itCtrl != knownFormControls_.end() || varM399) &&
            (mT399 == FrmControlType::ListBox || mT399 == FrmControlType::ComboBox)) {
            isComMarker_ = false;
            std::string method = std::move(comMemberName_);
            std::string hwArg399;   // 设计期控件 = "(void*)vb6_hwnd_X"; 控件变量 = "(void*)裸名"
            if (varM399) {
                hwArg399 = "(void*)" + comObjExpr_;
            } else {
                std::string ctrlName = cIdent(knownFormControlOriginalNames_.count(comKey399) ? knownFormControlOriginalNames_[comKey399] : comObjExpr_);
                hwArg399 = "(void*)vb6_hwnd_" + ctrlName;
            }
            comObjExpr_.clear();
            comMemberName_.clear();
            if (method == "additem") {
                std::string itemArg = "0";
                /* 2026-11-15: `AddItem item[, index]` —— 第二枚实参是插入位置。
                 * 旧口径丢掉它, `AddItem "所有帧", 0` 落到列表末尾, 而随后的
                 * `ListIndex = 0` 选中的是第一条帧 —— 默认显示值跟着错。 */
                std::string idxArg = "-1";
                if (!node.positional.empty()) {
                    emitExpr(*node.positional[0]);
                    // Fix 143: 实参是 COM 属性读 (cboThemes.AddItem iTheme.Name) —
                    // 必须在此消费 COM marker, 否则 lastExpr_ 停在对象表达式上
                    // (vb6_AddItem(hwnd, iTheme) 把 IDispatch 指针当字符串塞进列表,
                    // 条目显示成 "???" 乱码), 且残留 marker 会被上层当成独立语句
                    // 发射 (vb6_ComVarFree(ComCall(iTheme,"Name"))) → 结果丢弃.
                    if (isComMarker_) {
                        // 直接生成字符串属性读 (AddItem 形参是字符串);
                        // resolveComValue 会按属性类型给出 BSTR/vb6_VARIANT 两种形态,
                        // 这里要的是 BSTR, 故显式用 vb6_ComGetStringProp.
                        isComMarker_ = false;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        std::string objM = std::move(comObjExpr_);
                        std::string memM = std::move(comMemberName_);
                        comObjExpr_.clear();
                        comMemberName_.clear();
                        itemArg = "vb6_ComGetStringProp(" + objM + ", L\"" + memM + "\")";
                    } else {
                        itemArg = std::move(lastExpr_);
                    }
                }
                /* 求值顺序与 VB 一致: 先 item 后 index (两者都可能带副作用,
                 * 如 `AddItem "帧 " & fNr, nPos`)。 */
                if (node.positional.size() > 1) {
                    idxArg = ctrlIndexIntArg(*node.positional[1]);
                }
                std::string itemBs = itemArg;
                if (!node.positional.empty()) itemBs = wrapToBSTR(itemArg, *node.positional[0]);
                c_.emitLine("vb6_AddItemAt(" + hwArg399 + ", "
                          + itemBs + ", " + idxArg + ");  /* ListBox.AddItem */");
                lastExpr_ = "0";
                return;
            } else if (method == "removeitem") {
                std::string idxArg = "0";
                if (!node.positional.empty()) {
                    idxArg = ctrlIndexIntArg(*node.positional[0]);
                }
                c_.emitLine("vb6_RemoveItem(" + hwArg399 + ", " + idxArg + ");  /* ListBox.RemoveItem */");
                lastExpr_ = "0";
                return;
            } else if (method == "clear") {
                // 账 #278 §B72: 名字交回零实参那张表（上面的类型判据与表里 clear 那一行是同一件事，
                // 所以这里必然有答；注释原样留着，产物逐字节不变）。
                std::string fnClr = controlZeroArgMethod(mT399, "clear");
                c_.emitLine(fnClr + "(" + hwArg399 + ");  /* ListBox.Clear */");
                lastExpr_ = "0";
                return;
            } else if (method == "list") {
                // List(idx) property read - List1.List(0)
                std::string idxArg = "0";
                if (!node.positional.empty()) {
                    idxArg = ctrlIndexIntArg(*node.positional[0]);
                }
                lastExpr_ = "vb6_GetListItem(" + hwArg399 + ", " + idxArg + ")";
                return;
            }
        }
    }

    // D6 / C29-9: CommonDialog.Show* → 原生 comdlg32 入口（成员侧打的是小写控件名）。
    // 必须在这里消费掉标记，否则下面的通用 COM 绑定会编成运行期 no-op 的 vb6_ComCall。
    // Fix <vbeclipse>: With <CommonDialog> 块内 .ShowOpen —— 成员侧打的是 With
    // 临时变量 (_vb6_with_N，值就是 CD 属性袋 HWND)，不在 knownFormControls_ 里；
    // 直接以该临时变量为 hwnd 实参收口。
    if (isComMarker_) {
        bool withTempCd = comObjExpr_.rfind("_vb6_with_", 0) == 0;
        auto itCtrlCd = knownFormControls_.find(comObjExpr_);
        if (withTempCd
            || (itCtrlCd != knownFormControls_.end() &&
                itCtrlCd->second == FrmControlType::CommonDialog)) {
            std::string mCd = Symbol::toLower(comMemberName_);
            // 账 #278 §B72 第十四刀: 与语句码头问同一张表（名单与拼法都不在这里了）
            std::string fnCdW = controlZeroArgMethod(FrmControlType::CommonDialog, mCd);
            if (!fnCdW.empty()) {
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                std::string hwndCd = withTempCd
                    ? comObjExpr_
                    : cIdent(knownFormControlOriginalNames_.count(comObjExpr_)
                        ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
                comObjExpr_.clear();
                comMemberName_.clear();
                c_.emitLine("{" + fnCdW + "((void*)" + hwndCd + ");}"
                            "  /* CommonDialog." + mCd + " (原生 comdlg32) */");
                lastExpr_ = "0";
                return;
            }
        }
    }

    // --- C29-WS-a/b: Winsock 的 Bind / SendData / GetData / PeekData / Close / Listen / Connect / Accept ---
    // 同一族"标记必须在这里消费掉"的形状（不消费就落到 vb6_ComCall —— 本线踩过三次的那声不响）。
    // GetData / PeekData 的**出参**是这里唯一的新形状：VB6 那两第一条实参是被写回来的变量，
    // 所以发 `&<变量名>`；实参不是光秃秃的标识符时（属性、数组元素、常量…）发 NULL 让 RTL 安全返回 0
    // —— VB6 在那里同样编不过，只是我们给不出那条编译期诊断（记进 029 §九 本格）。
    if (isComMarker_) {
        // C29-WS-arr: Winsock 控件数组元素 `<Me|self>.wskSocket(idx).Close/Connect/...`
        // 成员访问预检会把接收者落成 `vb6_CtrlArr_GetAt(&vb6_arr_wskSocket, idx)` 的
        // hwnd 表达式并打上 isComMarker_；这里按数组名回认 Winsock 类型，直接发 RTL
        if (comObjExpr_.rfind("vb6_CtrlArr_GetAt(&vb6_arr_", 0) == 0) {
            static const std::string kWsArrPrefix = "vb6_CtrlArr_GetAt(&vb6_arr_";
            size_t p0 = kWsArrPrefix.size();
            size_t p1 = comObjExpr_.find(',', p0);
            if (p1 != std::string::npos && p1 > p0) {
                std::string arrNameC = comObjExpr_.substr(p0, p1 - p0);
                auto itArr = knownFormControls_.find(Symbol::toLower(arrNameC));
                if (itArr != knownFormControls_.end()
                    && itArr->second == FrmControlType::Winsock) {
                    std::string mWs = Symbol::toLower(comMemberName_);
                    std::string fnWs = controlWinsockMethod(mWs);
                    if (!fnWs.empty()) {
                        std::string preWs = "(void*)" + comObjExpr_;
                        isComMarker_ = false;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        comObjExpr_.clear();
                        comMemberName_.clear();
                        std::vector<std::string> argWs;
                        std::vector<bool> argHas;
                        for (size_t i = 0; i < node.positional.size(); i++) {
                            if (node.omittedArgs.count(i)) {
                                argWs.push_back("0");
                                argHas.push_back(false);
                                continue;
                            }
                            emitExpr(*node.positional[i]);
                            argWs.push_back(lastExpr_);
                            argHas.push_back(true);
                        }
                        if (mWs == "close" || mWs == "listen") {
                            lastExpr_ = fnWs + "(" + preWs + ")";
                        } else if (mWs == "connect") {
                            bool hasHost = !argHas.empty() && argHas[0];
                            bool hasPort = argHas.size() > 1 && argHas[1];
                            if (hasHost || hasPort) {
                                std::string host = hasHost ? argWs[0] : std::string("NULL");
                                std::string port = hasPort
                                    ? ("(int32_t)(" + argWs[1] + ")") : std::string("0");
                                lastExpr_ = "vb6_Ws_ConnectEx(" + preWs + ", " + host + ", "
                                          + port + ", " + (hasHost ? "1" : "0") + ", "
                                          + (hasPort ? "1" : "0") + ")";
                            } else {
                                lastExpr_ = fnWs + "(" + preWs + ")";
                            }
                        } else if (mWs == "accept") {
                            lastExpr_ = fnWs + "(" + preWs + ", "
                                      + (argHas.size() > 0 && argHas[0]
                                            ? ("(int32_t)" + argWs[0]) : std::string("0")) + ")";
                        } else if (mWs == "bind") {
                            std::string port = argHas.size() > 0 && argHas[0]
                                ? ("(int32_t)" + argWs[0]) : std::string("0");
                            std::string ip = argHas.size() > 1 && argHas[1]
                                ? argWs[1] : std::string("L\"\"");
                            lastExpr_ = fnWs + "(" + preWs + ", " + port + ", " + ip + ")";
                        } else if (mWs == "senddata") {
                            lastExpr_ = fnWs + "(" + preWs + ", "
                                      + (argHas.size() > 0 && argHas[0]
                                            ? argWs[0] : std::string("L\"\"")) + ")";
                        } else {
                            auto isBareIdent = [](const std::string& t) {
                                if (t.empty() || !(std::isalpha((unsigned char)t[0]) || t[0] == '_')) return false;
                                for (char ch : t)
                                    if (!(std::isalnum((unsigned char)ch) || ch == '_')) return false;
                                return true;
                            };
                            std::string out = (!argWs.empty() && isBareIdent(argWs[0]))
                                            ? ("&" + argWs[0]) : std::string("((void*)0)");
                            std::string ty = argHas.size() > 1 && argHas[1]
                                ? ("(int32_t)" + argWs[1]) : std::string("0");
                            std::string mx = argHas.size() > 2 && argHas[2]
                                ? ("(int32_t)" + argWs[2]) : std::string("(-1)");
                            lastExpr_ = fnWs + "(" + preWs + ", " + out + ", " + ty + ", " + mx + ")";
                        }
                        return;
                    }
                }
            }
        }
        auto itWs = knownFormControls_.find(comObjExpr_);
        if (itWs != knownFormControls_.end() &&
            itWs->second == FrmControlType::Winsock) {
            std::string mWs = comMemberName_;
            // 账 #278 §B72 第十三刀: 「这一族有哪些成员」与「各自叫什么」从前分抄两处 ——
            // 这张 kWsKnown 名单只管认不认，出口名住在下面八条分支里。现在一起问那张表:
            // 表的键就是名单，表的值就是出口，两边再也不会一方长了档另一方没跟。
            // 实参形状（出参取址 / (int32_t) 强制 / L"" 兜底）照旧由这条码头拼。
            std::string fnWs = controlWinsockMethod(mWs);
            if (!fnWs.empty()) {
                std::string hwndWs = cIdent(knownFormControlOriginalNames_.count(comObjExpr_)
                    ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                comObjExpr_.clear();
                comMemberName_.clear();
                std::vector<std::string> argWs;
                for (size_t i = 0; i < node.positional.size(); i++) {
                    emitExpr(*node.positional[i]);
                    argWs.push_back(lastExpr_);
                }
                auto isBareIdent = [](const std::string& t) {
                    if (t.empty() || !(std::isalpha((unsigned char)t[0]) || t[0] == '_')) return false;
                    for (char ch : t)
                        if (!(std::isalnum((unsigned char)ch) || ch == '_')) return false;
                    return true;
                };
                std::string preWs = "(void*)vb6_hwnd_" + hwndWs;
                if (mWs == "close") {
                    lastExpr_ = fnWs + "(" + preWs + ")";
                } else if (mWs == "listen") {
                    lastExpr_ = fnWs + "(" + preWs + ")";
                } else if (mWs == "connect") {
                    lastExpr_ = fnWs + "(" + preWs + ")";
                } else if (mWs == "accept") {
                    lastExpr_ = fnWs + "(" + preWs + ", "
                              + (argWs.size() > 0 ? ("(int32_t)" + argWs[0]) : std::string("0")) + ")";
                } else if (mWs == "bind") {
                    std::string port = argWs.size() > 0 ? ("(int32_t)" + argWs[0]) : std::string("0");
                    std::string ip = argWs.size() > 1 ? argWs[1] : std::string("L\"\"");
                    lastExpr_ = fnWs + "(" + preWs + ", " + port + ", " + ip + ")";
                } else if (mWs == "senddata") {
                    lastExpr_ = fnWs + "(" + preWs + ", "
                              + (argWs.size() > 0 ? argWs[0] : std::string("L\"\"")) + ")";
                } else {
                    std::string out = (!argWs.empty() && isBareIdent(argWs[0]))
                                    ? ("&" + argWs[0]) : std::string("((void*)0)");
                    std::string ty = argWs.size() > 1 ? ("(int32_t)" + argWs[1]) : std::string("0");
                    std::string mx = argWs.size() > 2 ? ("(int32_t)" + argWs[2]) : std::string("(-1)");
                    lastExpr_ = fnWs + "(" + preWs + ", " + out + ", " + ty + ", " + mx + ")";
                }
                return;
            }
        }
    }

    // --- C29-RT-c: RichTextBox 的 LoadFile / SaveFile / Find ---
    // 三条都是 VB6 真方法（不是判据专用），走的仍是原生消息 + RTL 出口（D6：不碰 OCX）。
    // 与 CommonDialog / Data 两族同一个坑：语句路不进 com_bind，标记必须在这里消费掉，
    // 否则落回通用兜底 = vb6_ComCall(vb6_hwnd_rt1, L"Find") —— 把 HWND 当 IDispatch 用，
    // 编得过、链接过、运行期一声不响（本线踩过三次）。
    // 可选实参按 VB6 的缺省填：fileType 缺省 0 = rtfRTF；Find 的 start/end 缺省 -1
    // （原生 CHARRANGE 里 -1 = "用当前选区起点" / "到文末"），flags 缺省 0。
    if (isComMarker_) {
        auto itRtb = knownFormControls_.find(comObjExpr_);
        if (itRtb != knownFormControls_.end() &&
            itRtb->second == FrmControlType::RichTextBox) {
            std::string mRtb = comMemberName_;
            for (auto& chR : mRtb) chR = (char)::tolower((unsigned char)chR);
            if (mRtb == "loadfile" || mRtb == "savefile" || mRtb == "find"
                || mRtb == "simnotify") {
                std::string hwndRtb = cIdent(knownFormControlOriginalNames_.count(comObjExpr_)
                    ? knownFormControlOriginalNames_[comObjExpr_] : comObjExpr_);
                // 标记必须**先清掉再发实参**：留着的话实参里任何一个字面量都会被上面那套
                // "COM 属性读"的形状捡走 —— 实测 `rt4.Find("alph", 0, -1, 1)` 的第三个实参
                // 被发成 `(-vb6_ComGetIntProp(rt4, L"find"))`（裸控制名 ⇒ C2065）。PictureBox.Print
                // 那刀的注释（Fix 143）就是同一个坑，它是在发完之后再补消费，这里直接先把状态清空。
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                comObjExpr_.clear();
                comMemberName_.clear();
                std::vector<std::string> argRtb;
                for (size_t i = 0; i < node.positional.size(); i++) {
                    emitExpr(*node.positional[i]);
                    argRtb.push_back(lastExpr_);
                }
                std::string aTxt = argRtb.size() > 0 ? argRtb[0] : std::string("L\"\"");
                if (mRtb == "simnotify") {
                    // 判据专用的一条（RT-d，与 DT-c 的 SimChange / MV-c 的 SimDateClick 同先例）：
                    // 造一条**真**通知发给父窗，把"认来源 + 分流 + 调用"三段派发都喂一遍。
                    // 这里非 VB6 语义，不进手册的方法表。
                    c_.emitLine("{ vb6_RTB_SimNotify((void*)vb6_hwnd_" + hwndRtb + ", (int32_t)"
                                + (argRtb.size() > 0 ? argRtb[0] : std::string("1794")) + "); }"
                                "  /* RichTextBox.SimNotify (判据专用, 非 VB6) */");
                    lastExpr_ = "0";
                    return;
                }
                if (mRtb == "find") {
                    lastExpr_ = "vb6_RTB_Find((void*)vb6_hwnd_" + hwndRtb + ", " + aTxt
                              + ", " + (argRtb.size() > 1 ? argRtb[1] : std::string("-1"))
                              + ", " + (argRtb.size() > 2 ? argRtb[2] : std::string("-1"))
                              + ", " + (argRtb.size() > 3 ? argRtb[3] : std::string("0")) + ")";
                } else {
                    lastExpr_ = std::string(mRtb == "loadfile" ? "vb6_RTB_LoadFile("
                                                               : "vb6_RTB_SaveFile(")
                              + "(void*)vb6_hwnd_" + hwndRtb + ", " + aTxt + ", "
                              + (argRtb.size() > 1 ? argRtb[1] : std::string("0")) + ")";
                }
                return;
            }
        }
    }

    // Fix 185 / 账 #232②: 画布家族的**表达式码头**（带实参或带括号那一形）。
    // 接收者问 `formCtrlSlot`（裸小写名、`vb6_hwnd_X` 两种形态都认，窗体自己那枚也认），
    // 名字与出口问 `controlCanvasMethod`（cls / print / line 三档）—— 两处以前各自
    // 硬编码 `PictureBox` + `== "print" || == "cls"`，所以 `Me.Print "AB"` 没人接。
    // 成员侧 (cgen_expr_member_form_builtin.inc) 把 comObjExpr_ 存成小写控件名，
    // 而 `Me.` 那一路存的是 HWND 表达式，两种形态都由同一处折开。本片段 include 在
    // cgen_expr_call_com_bind.inc **之前**，必须在此消费掉标记，否则通用 COM 绑定会把它
    // 编成运行期 no-op 的 vb6_ComCall。
    if (isComMarker_) {
        FrmControlType cvType = FrmControlType::Unknown;
        std::string cvHwnd;
        std::string cvMem = Symbol::toLower(comMemberName_);
        std::string cvFn = (cvMem == "cls" || cvMem == "print")
            && formCtrlSlot(comObjExpr_, cvType, cvHwnd)
            ? controlCanvasMethod(cvType, cvMem) : std::string();
        if (!cvFn.empty()) {
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            std::string cvLabel = cvType == FrmControlType::Form ? "Form" : "PictureBox";
            comObjExpr_.clear();
            comMemberName_.clear();
            std::string textArg = "0";  // 裸 Print = 空行
            if (cvMem == "print" && !node.positional.empty()) {
                emitExpr(*node.positional[0]);
                // 同 Fix 143: 实参自身是 COM 属性读时必须就地消费，
                // 否则把对象指针当字符串画、残留标记还会被上层当独立语句发射。
                if (isComMarker_) {
                    isComMarker_ = false;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    std::string objM = std::move(comObjExpr_);
                    std::string memM = std::move(comMemberName_);
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    textArg = "vb6_ComGetStringProp(" + objM + ", L\"" + memM + "\")";
                } else {
                    textArg = std::move(lastExpr_);
                }
            }
            c_.emitLine(cvMem == "cls"
                ? (cvFn + "((void*)" + cvHwnd + ");  /* " + cvLabel + ".Cls */")
                : (cvFn + "((void*)" + cvHwnd + ", " + textArg + ");  /* "
                   + cvLabel + ".Print */"));
            lastExpr_ = "0";
            return;
        }
    }

    // 账 #221 = C29-PL-a: PictureBox/Form 的 `Line (x1,y1)-(x2,y2)[, color][, B|C|F]` 从通用
    // COM 兜底里接出来 —— 与上面 Fix 185 的 Print/Cls 同族，两条码头共用 controlCanvasMethod
    // 这一张表（只接一头就是"编得过、跑了、什么都没画"，本线踩过三次的那一条）。
    // 缺的两格按 VB6 的默认交: color 缺席交 -1（RTL 那一头落到控件自己的 ForeColor）、
    // style 缺席交 0（线段）；坐标四格 parser 的 Fix 102 一定交满。
    // 旗标 B/C/F 不在这里出现: parser 已在同一处把它们折成位数值，到这一步是 Integer 字面量。
    if (isComMarker_) {
        FrmControlType cvTypeLine = FrmControlType::Unknown;
        std::string cvHwndLine;
        if (formCtrlSlot(comObjExpr_, cvTypeLine, cvHwndLine)
            && !controlCanvasMethod(cvTypeLine, comMemberName_).empty()) {
            std::string fnLine = controlCanvasMethod(cvTypeLine, comMemberName_);
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            comObjExpr_.clear();
            comMemberName_.clear();
            std::vector<std::string> la;
            for (size_t i = 0; i < node.positional.size(); i++) {
                emitExpr(*node.positional[i]);
                // 同 Fix 143/185: 实参自身是 COM 成员读时必须就地消费标记，否则交出去的是对象
                // 指针，而残留标记还会被上层当独立语句再发一遍。
                if (isComMarker_) {
                    isComMarker_ = false;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    std::string objM2 = std::move(comObjExpr_);
                    std::string memM2 = std::move(comMemberName_);
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    la.push_back("vb6_ComGetIntProp(" + objM2 + ", L\"" + memM2 + "\")");
                } else {
                    la.push_back(std::move(lastExpr_));
                }
            }
            // 账 #232⑤ = PictureBox.Line 起点省略: 与 Form/Printer 那条码头 (下方 block 622
            // 的 Line 分支) 同形 —— 读 parser 记在 node.canvasStartOmitted 上的语法事实定
            // has1, 不再按实参个数猜 (2 格坐标 + color + style = 4, 与起点终点都给撞车)。
            // RTL 侧 vb6_ControlLine 已随账 #239 转发 vb6_Form_Line, has1=0 ⇒ 从 CurrentX/
            // CurrentY 起笔, 画完笔位落终点。Step 关键字 parser 未吞 (开口格 ②), step1=step2=0。
            // B/C/F 已由 parser 折成位值 (BF=5), 这里照旧不按名归一。
            const bool hasStart = !node.canvasStartOmitted;
            size_t nCoord = hasStart ? 4 : 2;
            if (la.size() < nCoord) nCoord = la.size();
            const size_t i2 = hasStart ? 2 : 0;
            std::string x1 = hasStart && la.size() > 0 ? la[0] : "0";
            std::string y1 = hasStart && la.size() > 1 ? la[1] : "0";
            std::string x2 = la.size() > i2 ? la[i2] : "0";
            std::string y2 = la.size() > i2 + 1 ? la[i2 + 1] : "0";
            std::string hasColor = "0", col = "0", style = "0";
            for (size_t i = nCoord; i < la.size(); i++) {
                if (i == nCoord) {
                    if (!node.omittedArgs.count(i)) { hasColor = "1"; col = la[i]; }
                } else if (i == nCoord + 1) {
                    if (!node.omittedArgs.count(i)) style = la[i];
                }
            }
            // 账 #232⑥: 两个 Step 前缀各一格（VB6 `Line [Step] (x1,y1) [Step] -(x2,y2)`），
            // 由 parser 记在 AST 上。起点省略那一形（has1=0）不交 step1 —— RTL 见 step1 就把
            // 当前笔位再加一次，等于把起点从 (cx,cy) 挪到 (2cx,2cy)。
            const std::string h1 = hasStart ? "1" : "0";
            const std::string s1 = (node.canvasStep1 && hasStart) ? "1" : "0";
            const std::string s2 = node.canvasStep2 ? "1" : "0";
            c_.emitLine(fnLine + "((void*)" + cvHwndLine + ", "
                        + "(int32_t)" + s1 + ", (int32_t)" + h1 + ", "
                        + "(double)" + x1 + ", (double)" + y1 + ", "
                        + "(int32_t)" + s2 + ", (int32_t)1, "
                        + "(double)" + x2 + ", (double)" + y2 + ", "
                        + "(int32_t)" + hasColor + ", (int32_t)" + col + ", "
                        + "(int32_t)" + style + ");  /* PictureBox.Line */");
            // ⚠ 合并 rev38 时这段的收尾曾被丢掉 (与下面的 Form/Printer 段撞在同一
            // 位置, git 把它判成冲突)。两个 if 各自闭合, 别再省。
            lastExpr_ = "0";
            return;
        }
    }

    // 2026-10-06: Form / Printer 的绘图方法 (PSet/Line/Circle/Point/Cls)。
    // 与上面 PictureBox.Print 同构 —— 成员侧 (form_builtin / Printer 那支) 把
    // comObjExpr_ 存成 Form 的 hwnd 表达式 (vb6_hwnd_<Form>) 或 Printer 哨兵,
    // 这里按方法名翻译成 RTL 调用。
    //
    // 为什么必须有这一段: Form 的未知成员此前**一律**落进下方通用 COM 绑定,
    // 编出 `vb6_ComCall(hwnd, L"PSet", ...)` —— 窗体句柄不是 IDispatch, 运行期
    // 静默 no-op。于是 `Me.PSet / Me.Line / Me.Circle / Me.Point` 在 Form_Paint
    // 里既不画也不报错, 正是"Form 绘图方法缺失"的症状。
    //
    // ⚠ 形参要按 VB6 语义打平: Step 关键字、坐标省略、颜色省略、Box/Fill/BF
    // 都要各自成为**独立实参** (RTL 侧签名见 vb6forms_draw.h), 不能像
    // Print 那样只取第 0 个 —— `Line -(x1,y1)-(x2,y2), c, B` 的信息全在后几个。
    if (isComMarker_) {
        std::string mDraw = Symbol::toLower(comMemberName_);
        // Printer 那支的 obj 是 (void*)vb6_Printer_Object(); Form 那支是 vb6_hwnd_X
        bool looksLikePrinter = (comObjExpr_.find("Printer") != std::string::npos);
        // 账 #232①-c: 这一族的**名字与"这一档有没有出口"都问画布表** (kCanvasVerbRows 里
        // owner=DRAW 的那一族) —— 以前这里硬编码一份动词名单 (pset/line/circle/point + cls@printer)，
        // 表加一档它不会知道。分工现在写在数据里而不是注释里：`cls` 在窗体上归 METHOD 那一族
        // (vb6_ControlCls，上面两条码头先接走)，只有 Printer.Cls 才是"结束文档"，所以表里那一行
        // 挂 PRINTER + DRAW，这里问 FORM 得到空串 —— 与改前逐字同形。
        const uint32_t cvRecvDraw = looksLikePrinter ? CR_CANVAS_PRINTER : CR_CANVAS_FORM;
        const std::string cvDrawFn = canvasDrawEntry(mDraw, cvRecvDraw);
        bool isPrinterDraw = !cvDrawFn.empty();
        // 账 #399 扩展: 控件类型形参/局部 (`target As PictureBox / Form`) 的画布接收者。
        // 它们未命中上面的 Print/Cls 与 PictureBox.Line 码头 (Circle/PSet/Point 只登记在
        // DRAW 族), 但在非窗体模块里也应当走同一套 vb6_Form_* 直连，而不是落回晚绑定 COM。
        bool cvTypedDraw = false;
        if (isPrinterDraw && !looksLikePrinter) {
            FrmControlType cvTd = FrmControlType::Unknown;
            std::string cvHd;
            if (formCtrlSlot(comObjExpr_, cvTd, cvHd)
                && (cvTd == FrmControlType::Form || cvTd == FrmControlType::PictureBox))
                cvTypedDraw = true;
        }
        if (isPrinterDraw && (isFormModule_ || isDesignerModule_ || looksLikePrinter || cvTypedDraw)) {
            isComMarker_ = false;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            std::string method = std::move(comMemberName_);
            std::string obj = std::move(comObjExpr_);
            comObjExpr_.clear();
            comMemberName_.clear();
            // ⚠ 必须小写化后比较: memberName_ 是**原样大小写** (用户写 `Me.PSet`
            // 就是 "PSet"), 拿它跟小写字面量比会全部落空 ⇒ 一律走 else 分支
            // (实测 PSet/Point/Line 全被发成 vb6_Form_Circle)。
            std::string m = Symbol::toLower(method);

            // 逐个求值位置实参, 顺带把 named 形参 (VB6 允许 Line x1,y1, To x2,y2)
            // 归位。命名实参不在本轮支持范围 (VB6 里 PSet/Line/Circle 的 named
            // 形参只有 color/box/fill/aspect, 已按位置覆盖)。
            std::vector<std::string> a;
            a.reserve(node.positional.size());
            for (size_t ai = 0; ai < node.positional.size(); ai++) {
                emitExpr(*node.positional[ai]);
                if (isComMarker_) {   // 实参自身是 COM 读, 就地消费
                    isComMarker_ = false;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    std::string o2 = std::move(comObjExpr_);
                    std::string m2 = std::move(comMemberName_);
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    a.push_back("vb6_ComGetProp((void*)" + o2 + ", L\"" + m2 + "\")");
                } else {
                    a.push_back(std::move(lastExpr_));
                }
            }
            // 形状判定: parser 把 `Step` / 起点省略这些**语法事实**记在 node 上, 这里只读旗标,
            // 不再按"实参个数 + 首参是不是坐标对"去猜 (那是账 #232④ 以前的办法, 猜错过一次:
            // 起点省略 + color + style 恰好也是 4 格, 颜色与样式被读成第二点的两格)。
            //   PSet(x,y) / PSet(x,y,c) / PSet Step(x,y) / PSet(x,y),c
            //   Line (x1,y1)-(x2,y2) [,c] [,B] [,F] / Line -(x2,y2) / Line [Step]...(...)
            //   Circle (x,y),r [,c] [,start] [,end] [,aspect] / Circle Step(x,y),r
            //   Point(x,y)  ← 本仓 RTL 那一枚没有 step 位 (vb6_Form_Point(hwnd,x,y)),
            //                所以 parser 不收 `Point Step`（名单问 canvas_drawing.hpp 那一处）
            std::string call;
            const std::string st1 = node.canvasStep1 ? "1" : "0";
            if (m == "pset") {
                // PSet(x,y) / PSet(x,y),color / PSet Step(x,y) —— 3 参时末参是颜色。
                bool hasColor = (a.size() >= 3);
                std::string x = a.size() > 0 ? a[0] : "0";
                std::string y = a.size() > 1 ? a[1] : "0";
                std::string col = hasColor ? a[a.size() - 1] : "0";
                call = looksLikePrinter
                    ? (cvDrawFn + "(" + st1 + ", 1, " + x + ", " + y + ", "
                       + (hasColor ? "1" : "0") + ", " + col + ")")
                    : (cvDrawFn + "((void*)" + obj + ", " + st1 + ", 1, " + x + ", " + y
                       + ", " + (hasColor ? "1" : "0") + ", " + col + ")");
            } else if (m == "point") {
                std::string x = a.size() > 0 ? a[0] : "0";
                std::string y = a.size() > 1 ? a[1] : "0";
                lastExpr_ = looksLikePrinter
                    ? (cvDrawFn + "(" + x + ", " + y + ")")
                    : (cvDrawFn + "((void*)" + obj + ", " + x + ", " + y + ")");
                return;
            } else if (m == "cls") {
                // 只有 Printer 那一形能走到这里（上面的 isPrinterDraw 已经把画布的 cls 交给了
                // controlCanvasMethod 那两条码头，账 #232②）。Printer.Cls = 结束文档。
                call = cvDrawFn + "()";
            } else if (m == "line") {
                // Line 的两种形状 (VB6), 按 parser 记下的**语法事实**分派:
                //   Line (x1, y1)-(x2, y2)  4 格 = 起点与终点都给
                //   Line -(x2, y2)         2 格 = **起点省略**, 从 CurrentX/CurrentY 起笔
                // (`Step` 那一族今天 parser 压根没吞, 到不了这里 —— 见台账 §B223 还开着的那三格)
                // 后面的可选实参: color / box / fill, 按 VB6 文档的实参顺序。
                // 账 #232④: 起点给没给由 parser 记在 canvasStartOmitted 上 (旗标, 不是猜) ——
                // 以前按"坐标实参 >= 4 就当起点也给"分派, 于是 `Line -(340, 80), vbRed, BF`
                // (2 格坐标 + color + style = 4 格) 被读成起点 (340,80) → 终点 (255,5),
                // 颜色与样式直接落进坐标格。4 格坐标那一支逐字不变 (FD25 那条针是护栏)。
                size_t nCoord = (node.canvasStartOmitted ? 2 : 4);
                const bool hasStart = !node.canvasStartOmitted;
                if (a.size() < nCoord) nCoord = a.size();   // 收不满就按给的那些算 (下面各有默认值)
                const size_t i2 = hasStart ? 2 : 0;      // 第二点实参从哪一格起算
                std::string x1 = hasStart && a.size() > 0 ? a[0] : "0";
                std::string y1 = hasStart && a.size() > 1 ? a[1] : "0";
                std::string x2 = a.size() > i2 ? a[i2] : "0";
                std::string y2 = a.size() > i2 + 1 ? a[i2 + 1] : "0";
                std::string hasColor = "0", col = "0", style = "0";
                for (size_t i = nCoord; i < a.size(); i++) {
                    // ⚠ B / BF / F **已由 parser 折成位值** (账 #220, B=1 C=2 F=4,
                    // 按字母逐个置位, BF=5) —— 见 parser_expr_postfix.cpp 的
                    // isLineCall 那一段。所以这里**不要再按名字归一**:
                    // 那会把用户自己的变量 `B` 误当成旗标 (parser 特意只在
                    // style 位置折, 正是为了避开这个)。
                    if (i == nCoord) {
                        if (!node.omittedArgs.count(i)) { hasColor = "1"; col = a[i]; }
                    } else if (i == nCoord + 1) {
                        if (!node.omittedArgs.count(i)) style = a[i];
                    }
                }
                const std::string pfx = cvDrawFn;
                const std::string h1 = hasStart ? "1" : "0";
                // 账 #232⑥: 两个点各有一格 Step 前缀 (VB6 语法两个都可选), 由 parser 记下;
                // 起点省略那一形不交 step1 (RTL 见 step1 会把当前笔位再加一次 = (2cx,2cy))。
                const std::string s1 = (node.canvasStep1 && hasStart) ? "1" : "0";
                const std::string s2 = node.canvasStep2 ? "1" : "0";
                if (looksLikePrinter) {
                    call = pfx + "(" + s1 + ", " + h1 + ", " + x1 + ", " + y1
                         + ", " + s2 + ", 1, " + x2 + ", " + y2
                         + ", " + hasColor + ", " + col + ", " + style + ")";
                } else {
                    call = pfx + "((void*)" + obj + ", " + s1 + ", " + h1 + ", " + x1 + ", " + y1
                         + ", " + s2 + ", 1, " + x2 + ", " + y2
                         + ", " + hasColor + ", " + col + ", " + style + ")";
                }
            } else if (m == "scale") {
                // VB6: `Scale (x1, y1)-(x2, y2)` = 设自定义坐标系; `Scale` (不带坐标) = 复位回默认。
                // 出口名**只从表里来** (cvDrawFn) —— backend 任何一处再拼一次 vb6_Form_Scale
                // 就是第二份答案 (S9.1)。
                // 两形的区分靠**语法事实**: parser 已把 `-(x2, y2)` 收成第 2/3 格实参, 所以
                // "带坐标" 恒是 4 格、"不带" 恒是 0 格 —— Scale 没有 Line 那种"起点省略"
                // 会与"两格 + color + style"撞车的形状, 按格数判是稳的 (不猜)。
                std::string hx = "0", sx1 = "0", sy1 = "0", sx2 = "0", sy2 = "0";
                if (node.canvasCallStmt) {
                    // 账 b737: 真 VB6 收 `Call Me.Scale(a, b, c, d)`，但把四个参数**丢掉**
                    // (一手实测: 挂好坐标系再 Call ⇒ 读回默认 ⇒ 等价于**复位**)。
                    // 本仓以前照参数**设** ⇒ 与 VB6 **方向相反**。⇒ 照 VB6 复位 (hasXY=0),
                    // 参数一律不取。
                } else if (a.size() >= 4) {
                    hx = "1";
                    sx1 = a[0]; sy1 = a[1]; sx2 = a[2]; sy2 = a[3];
                }
                if (looksLikePrinter) {
                    call = cvDrawFn + "(" + hx + ", "
                         + sx1 + ", " + sy1 + ", " + sx2 + ", " + sy2 + ")";
                } else {
                    call = cvDrawFn + "((void*)" + obj + ", " + hx + ", "
                         + sx1 + ", " + sy1 + ", " + sx2 + ", " + sy2 + ")";
                }
            } else { // circle
                // Circle (x,y),r [,color] [,start] [,end] [,aspect] / Circle Step(x,y),r
                // ⚠ 下面那个 hasStart 是「起始角给没给」，与 Line 分支里的 hasStart（起点给没给）
                // 不是一个东西 —— 同名两义正是本仓吃过的那味，Circle 这格的名字别再复用。
                std::string x = a.size() > 0 ? a[0] : "0";
                std::string y = a.size() > 1 ? a[1] : "0";
                std::string r = a.size() > 2 ? a[2] : "0";
                std::string hasColor = "0", col = "0";
                std::string hasStart = "0", sA = "0", hasEnd = "0", eA = "0", hasAsp = "0", asp = "0";
                if (a.size() > 3) { hasColor = "1"; col = a[3]; }
                if (a.size() > 4) { hasStart = "1"; sA = a[4]; }
                if (a.size() > 5) { hasEnd = "1"; eA = a[5]; }
                if (a.size() > 6) { hasAsp = "1"; asp = a[6]; }
                if (looksLikePrinter) {
                    call = cvDrawFn + "(" + st1 + ", 1, " + x + ", " + y + ", " + r
                         + ", " + hasColor + ", " + col + ", " + hasStart + ", " + sA
                         + ", " + hasEnd + ", " + eA + ", " + hasAsp + ", " + asp + ")";
                } else {
                    call = cvDrawFn + "((void*)" + obj + ", " + st1 + ", 1, " + x + ", " + y + ", " + r
                         + ", " + hasColor + ", " + col + ", " + hasStart + ", " + sA
                         + ", " + hasEnd + ", " + eA + ", " + hasAsp + ", " + asp + ")";
                }
            }
            c_.emitLine(call + ";  /* Form." + method + " */");
            lastExpr_ = "0";
            return;
        }
    }