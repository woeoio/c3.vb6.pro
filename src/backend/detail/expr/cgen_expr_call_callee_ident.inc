// cgen_expr_call_callee_ident.inc - visit(IndexOrCallExpr&) 函数体片段：Fix 037 IdentifierExpr callee（Pattern F / F2 / G）
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 621~805 行，逐行未改。

    // ---- Fix 037: IdentifierExpr callee — implicit Me.field / ByRef Object param / local Object var ----
    // 处理 name(idx) 模式 (无显式 obj. 前缀), name 可能是:
    //   Pattern G: 类模块隐式 Me.field (void*/Variant) — VB6 在类模块内省略 Me. 时
    //              codegen 会 emit me->field, 但 field 是数据字段不是函数 → C2064
    //              → vb6_ComCall(me->field, L"Item", ...) / vb6_VariantArrayGet(&me->field, idx)
    //   Pattern F: ByRef Object 参数 (*name)(idx) — VB6 Items(idx) 其中 Items 是 ByRef Object
    //              参数, C 中是 void** → (*Items) 是 void*, 不可调用 → C2064
    //              → vb6_ComCall((*name), L"Item", args, argc)
    //   Pattern F2: 局部 Object 变量 (Dim x As Object) — knownObjectVars_ 后期绑定
    //              → vb6_ComCall(name, L"Item", args, argc)
    // 检查顺序: Pattern F (参数优先, 遮蔽类字段) > Pattern G (类字段) > Pattern F2 (局部 Object)
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && !node.positional.empty() && node.named.empty()) {
        auto& idExpr = static_cast<IdentifierExpr&>(*node.callee);
        std::string nameLower = Symbol::toLower(idExpr.name);
        std::string nameMLower = "m_" + nameLower;
        bool handled = false;

        // ---- Pattern F: Object 参数 (ByRef 或 ByVal) ----
        // currentProc_->params 中查找同名参数, 非数组, 非ParamArray, 类型为 Object/Variant.
        // ByRef Object 在 C 中是 void** → emitExpr emit "(*name)"; ByVal Object 是 void* → emit "name".
        if (!handled && currentProc_) {
            for (auto& p : currentProc_->P().params) {
                if (Symbol::toLower(p.name) == nameLower) {
                    bool isArray = (static_cast<uint16_t>(p.type) & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                    if (!isArray && !p.isParamArray
                        && (p.type == Vb6Type::Object || p.type == Vb6Type::Variant)) {
                        emitExpr(*node.callee);  // emits "(*name)" for ByRef or "name" for ByVal
                        std::string objExpr = std::move(lastExpr_);
                        std::vector<std::string> packedArgs;
                        for (size_t i = 0; i < node.positional.size(); i++) {
                            std::string packFn = comPackExpr(*node.positional[i]);
                            emitExpr(*node.positional[i]);
                            { std::string resolved = resolveComMarkerForPack(packFn);
                              if (!resolved.empty()) lastExpr_ = resolved; }
                            packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
                        }
                        int32_t argc = (int32_t)packedArgs.size();
                        std::string argsArray = "(void*[]){";
                        for (int i = 0; i < argc; i++) {
                            if (i > 0) argsArray += ", ";
                            argsArray += packedArgs[i];
                        }
                        argsArray += "}";
                        lastExpr_ = "vb6_ComCall(" + objExpr + ", L\"Item\", "
                                  + argsArray + ", " + std::to_string(argc) + ")";
                        handled = true;
                    }
                    break;  // 参数匹配即终止 (无论是否 handled)
                }
            }
        }

        // ---- Pattern G: 隐式 Me.field (类模块上下文) ----
        // isClassModule_ && name 不是局部变量 && 不是参数 → 类数据字段.
        // emitExpr(*node.callee) 会 emit "me->field" (+ Dim As New 自动实例化守卫).
        // Fix <VBFlexGridDemo/GA 36766856082>: 带实参调用时**内置函数优先于同名类成员属性**。
        // Task #40 (40960eb) 给 parseIdentifierOrCall 加了"使用点剥类型后缀",
        // `Left$(Value, 1)` 到 cgen 时 name 已是 `left` (无 $)。本段 Pattern G 的判据
        // 是"类模块内 + 非局部变量", 不看符号 kind ⇒ 控件自己的 `Public Property Get
        // Left() As Single` 把内置 Left 劫走, 走属性索引路径 ⇒ 实参被当索引吃掉,
        // 生成 `vb6_Left()` (C2198 参数太少 / C2440 BSTR→double)。
        // VB6 语义: 属性 Left 无参数, `Left(x, y)` 带实参 ⇒ 只能是内置函数。
        // 剥后缀前 (BASE) 名字是 `left$`, Pattern G 查不到, 天然走内置; 这里把那条
        // 隐式约定写成显式判据。无实参的形态 (`Left` 裸引用) 仍走属性, 不受影响。
        if (!handled && isClassModule_ && currentProc_
            && !knownLocalVars_.count(nameLower)
            && !(kBuiltinFuncNames.count(nameLower) && !node.positional.empty())) {
            // 确认 name 不是当前过程的参数 (Pattern F 已处理)
            bool isParam = false;
            for (auto& p : currentProc_->P().params) {
                if (Symbol::toLower(p.name) == nameLower) { isParam = true; break; }
            }
            if (!isParam) {
                // Variant 字段 → vb6_VariantArrayGet(&me->field, idx)
                if (classVariantMembers_.count(nameLower) || classVariantMembers_.count(nameMLower)) {
                    emitExpr(*node.callee);  // emits "me->field"
                    std::string fieldExpr = std::move(lastExpr_);
                                        // 账 #305 §B150: 秩数 = 实参个数, 这一问只在 variantSlotElemRead 一处答。
                    lastExpr_ = variantSlotElemRead("&" + fieldExpr, node.positional);
                    handled = true;
                } else {
                    // void* COM 字段 → vb6_ComCall(me->field, L"Item", args, argc)
                    bool isVoidPtr = false;
                    if (classVoidFieldMap_) {
                        auto itV = classVoidFieldMap_->find(moduleName_);
                        if (itV != classVoidFieldMap_->end()) {
                            if (itV->second.count(nameLower) || itV->second.count(nameMLower)) {
                                isVoidPtr = true;
                            }
                        }
                    }
                    if (isVoidPtr) {
                        emitExpr(*node.callee);  // emits "me->field" (+ auto-instantiate guard)
                        std::string objExpr = std::move(lastExpr_);
                        std::vector<std::string> packedArgs;
                        for (size_t i = 0; i < node.positional.size(); i++) {
                            std::string packFn = comPackExpr(*node.positional[i]);
                            emitExpr(*node.positional[i]);
                            { std::string resolved = resolveComMarkerForPack(packFn);
                              if (!resolved.empty()) lastExpr_ = resolved; }
                            packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
                        }
                        int32_t argc = (int32_t)packedArgs.size();
                        std::string argsArray = "(void*[]){";
                        for (int i = 0; i < argc; i++) {
                            if (i > 0) argsArray += ", ";
                            argsArray += packedArgs[i];
                        }
                        argsArray += "}";
                        lastExpr_ = "vb6_ComCall(" + objExpr + ", L\"Item\", "
                                  + argsArray + ", " + std::to_string(argc) + ")";
                        handled = true;
                    } else if (classTypedFieldMap_) {
                        // Fix 037b: typed (非 void*) 对象字段 — 项目类或 COM 接口
                        auto itT = classTypedFieldMap_->find(moduleName_);
                        if (itT != classTypedFieldMap_->end()) {
                            auto itF = itT->second.find(nameLower);
                            if (itF == itT->second.end()) itF = itT->second.find(nameMLower);
                            if (itF != itT->second.end()) {
                                const std::string& fieldType = itF->second;
                                if (fieldType.compare(0, 4, "COM:") == 0) {
                                    // Pattern K: COM 接口字段 (如 Header As Dictionary)
                                    // → vb6_ComCall((void*)me->field, L"Item", args, argc)
                                    emitExpr(*node.callee);
                                    std::string objExpr = std::move(lastExpr_);
                                    std::vector<std::string> packedArgs;
                                    for (size_t i = 0; i < node.positional.size(); i++) {
                                        std::string packFn = comPackExpr(*node.positional[i]);
                                        emitExpr(*node.positional[i]);
                                        { std::string resolved = resolveComMarkerForPack(packFn);
                                          if (!resolved.empty()) lastExpr_ = resolved; }
                                        packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
                                    }
                                    int32_t argc = (int32_t)packedArgs.size();
                                    std::string argsArray = "(void*[]){";
                                    for (int i = 0; i < argc; i++) {
                                        if (i > 0) argsArray += ", ";
                                        argsArray += packedArgs[i];
                                    }
                                    argsArray += "}";
                                    lastExpr_ = "vb6_ComCall((void*)" + objExpr + ", L\"Item\", "
                                              + argsArray + ", " + std::to_string(argc) + ")";
                                    handled = true;
                                } else if (node.positional.size() == 1) {
                                    // Pattern L: 项目类字段 (如 Rows As cCollection)
                                    // → vb6_<Type>_prop_get_Item(me->field, vb6_VariantFromValue(arg))
                                    std::string itemFn = resolveClassMemberCall(fieldType, "Item");
                                    if (!itemFn.empty()) {
                                        emitExpr(*node.callee);
                                        std::string objExpr = std::move(lastExpr_);
                                        emitExpr(*node.positional[0]);
                                        std::string arg = std::move(lastExpr_);
                                    // 类虚表 (tB, ai/022 B08e-5 第⑥站): 默认属性调用 `m_up(4)` 此前静默发
                                    // `vb6_<Base>_prop_get_Item(接收者, ...)`, 接收者声明成基类而实际持派生实例时会切片回
                                    // 基类的 Item; 显式写 `m_up.Item(4)` 走的是 ①/B08d 那条早已派发的路, 两种写法必须一致。
                                    // 口径同 ①⑤⑪: 派发串与实参里的接收者是同一个 objExpr, 不纯时由 mustDispatch 出诊断,
                                    // 左值求值 (suppressVirtDispatch_) 不改派。
                                    if (!suppressVirtDispatch_) {
                                        const std::string dispatchFnL = virtDispatchCallee(
                                            fieldType, "Item", objExpr, /*mustDispatch=*/true, node.loc);
                                        if (!dispatchFnL.empty()) itemFn = dispatchFnL;
                                    }
                                        lastExpr_ = itemFn + "(" + objExpr + ", vb6_VariantFromValue(" + arg + "))";
                                        lastExprNeedsObjectUnpack_ = true;  // Set 语句需转 void*
                                        handled = true;
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

        // ---- Pattern F2: 局部 Object 变量 (后期绑定) ----
        // knownObjectVars_: Dim x As Object → C 中 x 是 void*, x(idx) 应为
        // DISPID_VALUE 默认成员调用。正常已被 prelude.inc 的 P24-10 后期绑定分支
        // 消费 (emit vb6_ComCallByDispid), 此处保留为等价的兜底, 口径一致。
        if (!handled && knownObjectVars_.count(nameLower)) {
            emitExpr(*node.callee);  // emits "name"
            std::string objExpr = std::move(lastExpr_);
            std::vector<std::string> packedArgs;
            for (size_t i = 0; i < node.positional.size(); i++) {
                std::string packFn = comPackExpr(*node.positional[i]);
                emitExpr(*node.positional[i]);
                { std::string resolved = resolveComMarkerForPack(packFn);
                  if (!resolved.empty()) lastExpr_ = resolved; }
                packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
            }
            int32_t argc = (int32_t)packedArgs.size();
            std::string argsArray = "(void*[]){";
            for (int i = 0; i < argc; i++) {
                if (i > 0) argsArray += ", ";
                argsArray += packedArgs[i];
            }
            argsArray += "}";
            lastExpr_ = "vb6_ComCallByDispid(" + objExpr + ", 0, "
                      + argsArray + ", " + std::to_string(argc) + ")";
            handled = true;
        }

        // ---- Pattern M: VB6 内置 Forms 集合索引 ----
        // Forms(i) = Forms.Item(i) (VB6 Forms 集合默认 Item 属性). Common.bas
        // IsFormLoaded 用 Forms(i).Name 遍历已加载窗体. Forms 在 C 作用域无符号
        // (RTL 全局伪对象, 同 form_builtin 的 forms/count/item 分支), 此前 Bare
        // 索引落通用数组路径原样发射 `Forms(i)` → C 隐式 int → 外层 .Name 拼
        // void* 字段 → C2224. 生成 vb6_Forms_Item(i) (RTL: 0-based, 返回窗体
        // HWND void*); 其上的 .Name 由 generic_access (Fix 158e) 转 RTL 读.
        if (!handled && nameLower == "forms" && node.positional.size() == 1
            && currentProc_ && !knownLocalVars_.count(nameLower)) {
            bool isFormsParam = false;
            for (auto& p : currentProc_->P().params) {
                if (Symbol::toLower(p.name) == nameLower) { isFormsParam = true; break; }
            }
            if (!isFormsParam) {
                emitExpr(*node.positional[0]);
                std::string idxForms = toLongIfVariant(std::move(lastExpr_), node.positional[0].get());
                lastExpr_ = "vb6_Forms_Item((int32_t)(" + idxForms + "))";
                handled = true;
            }
        }

        // ---- Pattern M3 (b990): VB6 内置 Licenses 集合索引 ----
        // Licenses(i) = Licenses.Item(i) (vb6.olb VBGlobal.Licenses; 默认成员 Item).
        // 不拦会落通用路径发成 `vb6_Licenses_Object(1)` (0 参函数塞 1 实参).
        if (!handled && nameLower == "licenses" && node.positional.size() == 1
            && !knownLocalVars_.count(nameLower) && !knownObjectVars_.count(nameLower)) {
            emitExpr(*node.positional[0]);
            std::string idxLic = toLongIfVariant(std::move(lastExpr_), node.positional[0].get());
            lastExpr_ = "vb6_ComCallObject(vb6_Licenses_Object(), L\"Item\", (void*[]){vb6_ComPackInt("
                      + idxLic + ")}, 1)";
            handled = true;
        }

        // ---- Pattern M2: VB6 内置 Printers 集合索引 ----
        // Printers(i) = Printers.Item(i)。元素按 vb6_PrinterInfo **结构体值**返回
        // (DeviceName/Port/Copies/PrintQuality), 外层的 .DeviceName 就是普通字段读。
        // 此前落通用索引路径原样发 `vb6_Printers_Collection(i)` —— 0 参函数被塞 1 个
        // 实参, 且返回值是 void* ⇒ 外层取字段 = C2224 (Printing.bas:159/160、
        // File_PrintXP.frm:240 实测)。
        if (!handled && nameLower == "printers" && node.positional.size() == 1
            && currentProc_ && !knownLocalVars_.count(nameLower)) {
            bool isPrintersParam = false;
            for (auto& p : currentProc_->P().params) {
                if (Symbol::toLower(p.name) == nameLower) { isPrintersParam = true; break; }
            }
            if (!isPrintersParam) {
                emitExpr(*node.positional[0]);
                std::string idxPrn = toLongIfVariant(std::move(lastExpr_), node.positional[0].get());
                lastExpr_ = "vb6_Printers_Item((int32_t)(" + idxPrn + "))";
                handled = true;
            }
        }

        // ---- Pattern F4 (账 #305 第三百三十二刀): 窗体**单控件**带索引 ----
        // `DockingPaneManager(i).Closed` (GUISample frmMain:586) —— DockingPaneManager
        // 是窗体上的单个 OCX 控件 (非控件数组), `(i)` 是取它 DISPID 0 默认属性 Item 的
        // 索引调用 (返回 IPane 对象)。此前控件名不在 knownObjectVars_/knownArrays_ 的
        // 任何一支里 → 裸 C 函数调用 `DockingPaneManager(i)` (隐式 int) → 外层 .Closed
        // 拼 void* 成员 → C2224 ×6。控件槽 (vb6_hwnd_<名>) 是 IDispatch*, 发
        // vb6_ComCallByDispid(槽, 0, args, argc); 外层成员由 generic_access 的
        // vb6_ComCallByDispid( 白名单解封续链 (Closed/Hidden 读, Hide 调用)。
        // 控件数组走自己的路 (P7.6), 窗体本体 (FrmControlType::Form) 不在此列。
        if (!handled && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr) {
            auto itCtrlF4 = knownFormControls_.find(nameLower);
            if (itCtrlF4 != knownFormControls_.end() && itCtrlF4->second != FrmControlType::Form
                && !knownControlArrays_.count(nameLower)
                && !knownLocalVars_.count(nameLower)) {
                std::string objExprF4 = makeCtrlHwndArg(nameLower, itCtrlF4->second);
                std::vector<std::string> packedArgsF4;
                for (size_t i = 0; i < node.positional.size(); i++) {
                    std::string packFnF4 = comPackExpr(*node.positional[i]);
                    emitExpr(*node.positional[i]);
                    { std::string resolvedF4 = resolveComMarkerForPack(packFnF4);
                      if (!resolvedF4.empty()) lastExpr_ = resolvedF4; }
                    packedArgsF4.push_back(packArgValue(packFnF4, lastExpr_, node.positional[i].get()));
                }
                int32_t argcF4 = (int32_t)packedArgsF4.size();
                std::string argsArrayF4 = "(void*[]){";
                for (int32_t i = 0; i < argcF4; i++) {
                    if (i > 0) argsArrayF4 += ", ";
                    argsArrayF4 += packedArgsF4[i];
                }
                argsArrayF4 += "}";
                lastExpr_ = "vb6_ComCallByDispid(" + objExprF4 + ", 0, "
                          + argsArrayF4 + ", " + std::to_string(argcF4) + ")";
                handled = true;
            }
        }

        if (handled) return;
    }
