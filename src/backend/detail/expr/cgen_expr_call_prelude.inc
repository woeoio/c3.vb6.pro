// cgen_expr_call_prelude.inc - visit(IndexOrCallExpr&) 函数体片段：头部局部变量、ParamArray 识别与 Variant 数组索引识别
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 13~299 行，逐行未改。

    // 检测数组访问: arr(i) — callee 是 IdentifierExpr 且在已知数组集合中
    // VB6 不区分数组索引和函数调用, 统一为 IndexOrCallExpr
    bool isArrayAccess = false;
    std::string arrName;
    std::string arrNameLower;  // Fix 056: 小写名称用于查找 arrayUdtElemTypes_ / arrayDimCounts_
    Vb6Type arrElemType = Vb6Type::Variant;



    // P14.1.5: Check if identifier is a ParamArray parameter of current procedure

    bool isParamArrayAccess = false;

    std::string paName;

    // Fix <vbeclipse> rev37: ParamArray 元素的**声明元素类型** (剥掉 Vb6Type::Array 位
    // 后的族)。VB6 规定 ParamArray 只能是 Variant 数组, 但同一过程里不同 ParamArray
    // 形参的元素仍要按各自声明取 —— 更重要的是**不能一律按 Long 取**。
    Vb6Type paElemType = Vb6Type::Variant;

    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty() && currentProc_) {

        auto& ident = static_cast<IdentifierExpr&>(*node.callee);

        for (auto& p : currentProc_->P().params) {

            if (p.isParamArray) {

                std::string pLower = p.name;

                std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);

                std::string iLower = ident.name;

                std::transform(iLower.begin(), iLower.end(), iLower.begin(), ::tolower);

                if (pLower == iLower) {

                    isParamArrayAccess = true;

                    paName = cIdent(p.name);

                    // ParamArray 的 asType 被 parser 包成 ArrayTypeRef(SimpleTypeRef(元素)),
                    // 语义层 resolveTypeRef 再把元素类型折进低 16 位、高位打 Array
                    // (semantic_analyzer_typeref.cpp:139)。这里剥掉 Array 位取元素族。
                    paElemType = static_cast<Vb6Type>(static_cast<uint16_t>(p.type)
                                          & ~static_cast<uint16_t>(Vb6Type::Array));

                    break;

                }

            }

        }

    }



    if (isParamArrayAccess) {

        // Fix <vbeclipse> rev37: **按声明的元素类型**选解包函数, 不再一律 GetLong。
        //   背景: 调用端把实参按自己的类型装进 SAFEARRAY (`vb6_PA_SetBSTR` 等),
        //   而这里硬编码 `vb6_PA_GetLong` —— 而 vb6_PA_GetLong 只认 VT_I4/VT_I2/VT_R8
        //   (vb6rtl_paramarray.c), 遇 VT_BSTR/VT_DISPATCH **静默返回 0**。
        //   ⇒ `ParamArray PropFont() As Variant` 收到 3 个字符串实参,
        //   UBound 正确(=2, 长度对) 但每个元素读成 Long 0。
        //   实测 Charts 2020 的 ClsResizer.AddControlFont 11 项 `PropFont` 全空 ⇒
        //   SaveControlsPositions 里 `CallByName(oCtrl, FBuf(j).PropFont, VbGet)`
        //   传的是空属性名 ⇒ 字体/标题设置全部失效 (控件标题画不出来)。
        //   判据落在**解包函数与实参装箱类型是否同族**, 不是"默认最通用"。
        //   GetVariant 返回整只 VARIANT, 交由下游 vb6_VariantFromValue /
        //   vb6_VariantToString 按目标类型收敛 (与 Fix 110w CallByName 同口径)。

        if (node.positional.size() == 1) {

            emitExpr(*node.positional[0]);

            std::string index = std::move(lastExpr_);

            // 解包函数必须与**调用端装箱用的那个**同族 (cgen_expr_call_named_args.inc
            // 的 isLongArg/isDoubleArg/looksLikeBSTR 四档)。对不上的读法会静默
            // 归 0 —— 不报错, 只是值没了, 这正是本条缺陷当初难查的原因。
            std::string paGetFn37 = "vb6_PA_GetVariant";   // Variant/Object/未声明 → 原样取整只 VARIANT
            if (paElemType == Vb6Type::String) {
                paGetFn37 = "vb6_PA_GetBSTR";
            } else if (paElemType == Vb6Type::Double || paElemType == Vb6Type::Single
                       || paElemType == Vb6Type::Currency) {
                paGetFn37 = "vb6_PA_GetDouble";
            } else if (paElemType == Vb6Type::Long || paElemType == Vb6Type::Integer
                       || paElemType == Vb6Type::Byte || paElemType == Vb6Type::Boolean
                       || paElemType == Vb6Type::LongLong) {
                paGetFn37 = "vb6_PA_GetLong";
            }

            lastExpr_ = paGetFn37 + "(" + paName + ", " + index + ")";

        } else {

            lastExpr_ = paName;  // bare reference to the SAFEARRAY*

        }

        return;

    }

    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty()) {
        auto& ident = static_cast<IdentifierExpr&>(*node.callee);
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);

        // 先查已知数组集合 (cgen过程中维护)
        if (knownArrays_.count(lower)) {
            isArrayAccess = true;
            arrName = cIdent(ident.name);
            arrNameLower = lower;  // Fix 056: 保存小写名
            arrElemType = arrayElemTypes_[lower];
            // Fix 010o: 类模块成员数组需要 me-> 前缀 (除非是局部变量)
            if (isClassModule_ && currentProc_ && !knownLocalVars_.count(lower)) {
                arrName = "me->" + arrName;
            }
            // Fix 010r-6 rev2: ByRef array param needs dereference (*name) since it's now **
            if (currentProc_) {
                for (auto& param : currentProc_->P().params) {
                    if (Symbol::toLower(param.name) == lower && !param.isByVal
                        && (static_cast<uint16_t>(param.type) & static_cast<uint16_t>(Vb6Type::Array))) {
                        arrName = "(*" + arrName + ")";
                        break;
                    }
                }
            }
        } else {
            // 再查符号表 (模块级数组)
            Symbol* sym = symTab_.lookupModule(ident.name);
            if (sym && sym->kind == SymbolKind::Variable && sym->isArray) {
                isArrayAccess = true;
                arrName = cIdent(ident.name);
                arrNameLower = lower;  // Fix 056: 保存小写名
                arrElemType = sym->type;
                // Fix 010o: 类模块成员数组需要 me-> 前缀
                if (isClassModule_ && currentProc_ && !sym->isExternal && !knownLocalVars_.count(lower)) {
                    arrName = "me->" + arrName;
                }
                // Fix 010r-6 rev2: ByRef array param needs dereference (*name) since it's now **
                if (currentProc_) {
                    for (auto& param : currentProc_->P().params) {
                        if (Symbol::toLower(param.name) == lower && !param.isByVal
                            && (static_cast<uint16_t>(param.type) & static_cast<uint16_t>(Vb6Type::Array))) {
                            arrName = "(*" + arrName + ")";
                            break;
                        }
                    }
                }
            }
        }
    }
    // Variant数组索引: a(i) 其中a是Variant变量(可能持有SafeArray)
    // VB6: a = Array(1,2,3); MsgBox a(0) → vb6_VariantArrayGet(&a, 0)
    if (!isArrayAccess && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty() && !node.positional.empty()) {
        auto& vIdent = static_cast<IdentifierExpr&>(*node.callee);
        std::string vLower = vIdent.name;
        std::transform(vLower.begin(), vLower.end(), vLower.begin(), ::tolower);
        if (knownVariantVars_.count(vLower)) {
            // 账 #305 §B150: 索引交给 variantSlotElemRead 发 (秩数 = 实参个数), 这里只算槽表达式。
            // Fix 091k: ByRef Variant 参数在 C 侧已是 vb6_VARIANT* (cgen_util 参数映射
            // ByRef→指针), 再取址会传 vb6_VARIANT** → C4047/C4024 warning 且语义错
            // (cToolsArray prop_let_Extend/DeArray 的 Vars(i)/Arr(i)).
            std::string vArg = "&" + cIdent(vIdent.name);
            if (currentProc_) {
                for (auto& p091k : currentProc_->P().params) {
                    if (Symbol::toLower(p091k.name) != vLower) continue;
                    bool paArr091k = (static_cast<uint16_t>(p091k.type)
                                      & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                    if (!p091k.isByVal && !paArr091k && !p091k.isParamArray) {
                        vArg = cIdent(vIdent.name);
                    }
                    break;
                }
            }
            lastExpr_ = variantSlotElemRead(vArg, node.positional);
            return;
        }
    // P24-10: COM默认属性调用 — obj(args) 其中obj是COM变量, 等价于 obj.DefaultMember(args)
    // VB6: dict(0) → dict.Item(0), collection(1) → collection._Item(1)
    // DISPID_VALUE=0标识默认成员, 在TypeLib解析时已提取到Symbol::comDefaultMemberName
    if (!isArrayAccess && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty() && !node.positional.empty()) {
        auto& comIdent = static_cast<IdentifierExpr&>(*node.callee);
        std::string comLower = comIdent.name;
        std::transform(comLower.begin(), comLower.end(), comLower.begin(), ::tolower);

        // 前期绑定COM变量 (Dim d As Dictionary → knownTypedComVars_["d"] = &Dictionary)
        auto itTyped = knownTypedComVars_.find(comLower);
        if (itTyped != knownTypedComVars_.end() && !itTyped->second->comDefaultMemberName.empty()) {
            const Symbol* comSym = itTyped->second;
            emitExpr(*node.callee);
            std::string objExpr = std::move(lastExpr_);
            std::string defMember = comSym->comDefaultMemberRealName;

            // 查找默认成员签名以确定返回类型
            std::string defLower = comSym->comDefaultMemberName;
            ComSigView sv = comSigViewOf(comSym, defLower);

            // 有参数的默认属性调用: obj(args) → vb6_ComCall*(obj, L"Item", args, argc)
            std::vector<std::string> packedArgs;
            for (size_t i = 0; i < node.positional.size(); i++) {
                std::string packFn = comPackExpr(*node.positional[i]);
                emitExpr(*node.positional[i]);
                { std::string resolved = resolveComMarkerForPack(packFn); if (!resolved.empty()) lastExpr_ = resolved; }
                packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
            }
            int32_t argc = (int32_t)packedArgs.size();
            std::string argsArray = "(void*[]){";
            for (int i = 0; i < argc; i++) {
                if (i > 0) argsArray += ", ";
                argsArray += packedArgs[i];
            }
            argsArray += "}";

            std::string callArgs = objExpr + ", L\"" + defMember + "\", " + argsArray + ", " + std::to_string(argc);

            // 根据签名返回类型选择类型化调用函数
            // 账 #245/§B94: 档位选择收在 comTypedCallExpr（未知/表里没有 ⇒ 裸 vb6_ComCall）。
            lastExpr_ = comTypedCallExpr(sv, callArgs);
            return;
        }

        // ---- P24-10 后期绑定COM变量 (Dim obj As Object → knownObjectVars_) ----
        // 后期绑定无类型库签名, 默认成员名不可知 (不一定是 Item, Collection 是 _Item,
        // 控件/宿主各有各的 default member), 不能按名 GetIDsOfNames。VB6 语义:
        //   Set o = CreateObject(...): o(k) → o.<DISPID_VALUE>(k)
        // 直接按 DISPID_VALUE=0 调 vb6_ComCallByDispid (vb6com_invoke.c P24-10)。
        // 返回 VARIANT* (void*), 与 vb6_ComCall 同族 —— 下游各处对 "vb6_ComCall("
        // 前缀的 COM 结果识别已同步纳入 "vb6_ComCallByDispid(" (Fix 121 等)。
        // 前期绑定 (Dim d As Dictionary) 走上方签名路径, 已完全支持。
        auto itLate = knownObjectVars_.find(comLower);
        if (itLate != knownObjectVars_.end()) {
            emitExpr(*node.callee);  // emits "name" / "(*param)" / "me->field"(+自动实例化守卫)
            std::string objExpr = std::move(lastExpr_);
            std::vector<std::string> packedArgs;
            for (size_t i = 0; i < node.positional.size(); i++) {
                std::string packFn = comPackExpr(*node.positional[i]);
                emitExpr(*node.positional[i]);
                { std::string resolved = resolveComMarkerForPack(packFn); if (!resolved.empty()) lastExpr_ = resolved; }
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
            return;
        }

        // 第412格: 前期绑定 COM 变量的类型库里没有具名默认成员 (comDefaultMemberName 空)
        // 时, `obj(args)` 仍是 VB6 的 DISPID_VALUE(0) 语义。此前落到标识符调用, 发成
        // `JsonFile(x)` -> C2063 "不是函数" (Json\vbman-json-demo2)。晚绑定口径相同,
        // 直接按 DISPID 0 发 vb6_ComCallByDispid, 不猜成员名。
        if (knownTypedComVars_.count(comLower)) {
            emitExpr(*node.callee);
            std::string objExpr = std::move(lastExpr_);
            std::vector<std::string> packedArgs;
            for (size_t i = 0; i < node.positional.size(); i++) {
                std::string packFn = comPackExpr(*node.positional[i]);
                emitExpr(*node.positional[i]);
                { std::string resolved = resolveComMarkerForPack(packFn); if (!resolved.empty()) lastExpr_ = resolved; }
                packedArgs.push_back(packArgValue(packFn, lastExpr_, node.positional[i].get()));
            }
            int32_t argc = (int32_t)packedArgs.size();
            std::string argsArray = "(void*[]){" + [&]{ std::string j; for (size_t i = 0; i < packedArgs.size(); i++) { if (i) j += ", "; j += packedArgs[i]; } return j; }() + "}";
            lastExpr_ = "vb6_ComCallByDispid(" + objExpr + ", 0, " + argsArray + ", " + std::to_string(argc) + ")";
            return;
        }

        // 账 #611: 工程类实例的默认属性索引 (`Dim p As JSonFast`: `p("k")`)。
        // COM 两支都没命中才轮到这一支; 原地换成 `p.Item` 这个 callee, 后续
        // ident/member/withm 各分支就按显式 `.Item("k")` 发码, 不另发一份调用串。
        if (ExprPtr callee611 = makeClassDefaultMemberCallee(node)) {
            node.callee = std::move(callee611);
        }
    }

    }


    if (isArrayAccess) {
        // P8.1: 数组元素访问, 支持多维
        emitExpr(*node.callee);
        std::string callee = std::move(lastExpr_);

        int dimCount = 1;
        std::string dcKey = arrNameLower.empty() ? arrName : arrNameLower;
        auto itDc = arrayDimCounts_.find(dcKey);
        if (itDc != arrayDimCounts_.end()) dimCount = itDc->second;

        // Fix 055: UDT数组元素使用实际UDT C类型而非vb6_VARIANT
        std::string elemCType;
        std::string udKey = arrNameLower.empty() ? arrName : arrNameLower;
        auto itUdtArr = arrayUdtElemTypes_.find(udKey);
        if (itUdtArr != arrayUdtElemTypes_.end()) {
            elemCType = itUdtArr->second;  // e.g. "vb6_type_RECT"
        } else {
            elemCType = mapSaElemCType(arrElemType);
        }

        // Fix 081f: Dynamic array params default dimCount=1, but VB6 arr(i,j) has 2 indices.
        // Use positional.size() as the authoritative dimCount when it's >= 2.
        int actualDimCount = dimCount;
        if ((int)node.positional.size() >= 2 && (int)node.positional.size() > dimCount) {
            actualDimCount = (int)node.positional.size();
        }

        // 下标里含**晚绑定成员读**时 (`Arr(N.Childs(i).key)` / `Arr(N.Childs.Count)`),
        // `emitExpr(下标)` 只在 lastExpr_ 里留下基对象 (`Item(i)`), 真正的读法挂在
        // comObjExpr_/comMemberName_ 那条 "待解" 标记上 (isComMarker_)。
        //   · 不解 ⇒ 下标成了对象指针 (`VB6_SA_AT(..., Item(i))`), 索引本身错;
        //   · 标记还会**漏到数组元素之外**: 外层 (二元/实参/赋值) 见到 isComMarker_
        //     就把整枚 `VB6_SA_AT(...)` 改写成 `vb6_ComGetStringProp(Item(i), L"key")`
        //     —— 数组访问整段消失。实测 ucTreeView ClsTreeExplorer.OpenPath
        //     `UCase(ArrIDLIST(N.Childs(i).key))` 发成 `UCase(Item(i).key)`,
        //     路径逐级比对恒不等 ⇒ "Open Cursors folder" 只停在根节点、对话框文本为空。
        // 解包档取 Variant 再交 toLongIfVariant: 与显式 `CLng(...)` 同一形
        // (`vb6_VariantToLong(vb6_VariantFromComResult(...))`), 不另造一套转换。
        auto emitIndexAsLong = [&](Expr& idxExpr) -> std::string {
            emitExpr(idxExpr);
            if (isComMarker_) resolveComValue("Variant");
            return toLongIfVariant(std::move(lastExpr_), &idxExpr);
        };

        // Fix 152: VB6 整体数组引用 `arr()` (空括号, 0 实参)。仅对 **2 维及以上**
        // 拦截为装箱: 此前 2D+ 落入下方按维数取元素的路径, 在 positional 为空时
        // 越界读 indices[0]/indices[1] → std::string 解引用垃圾 → 0xC0000005
        // (VBFlexGrid.ctl:7451 `SaveArray = StrArr()`)。
        // 一维 `arr()` (含 lvalue 整体数组赋值 `bColors() = ...`) 保持既有行为:
        // 走下方 first 分支生成 VB6_SA_AT(elem, arr, 0) (是左值, 可赋可读),
        // 不能改成 vb6_VariantArray(...) 否则 C2106 非左值 (Charts2020)。
        //
        // Fix 170 改写了这一口径: **空括号 = 整个数组**, 一维右值不再是 0 号元素
        // (VB6_SA_AT(elem, A, 0) 让 `StrToVar = B()` 只搬走第一个字节、
        //  `UBound(B())` 拿到的是字节而非载体), 左值更致命 —— 未 ReDim 的动态数组
        // data==NULL, 写 0 号元素即解引用 NULL → 0xC0000005
        // (Common.bas:1479 `B() = Text`, VBFlexGridDemo 启动崩溃)。
        // 载体名对左值/右值都合法 (赋值目标是 vb6_SafeArray1D*, 不再需要
        // vb6_VariantArray 包装 → 旧 C2106 顾虑不适用), 而 2D+ 右值仍保留 Fix 152
        // 的装箱 (赋给 Variant 目标时由 wrapVariantValue 处理)。
        if (node.positional.empty() && (wholeArrayLvalue_ || actualDimCount <= 1)) {
            lastExpr_ = arrName;
            return;
        }
        if (node.positional.empty() && actualDimCount >= 2) {
            lastExpr_ = "vb6_VariantArray((void*)" + arrName + ")";
            return;
        }

        if (actualDimCount == 1 || node.positional.size() == 1) {
            // 一维访问: arr(i) -> VB6_SA_AT(type, arr, i)
            std::string index = "0";
            if (!node.positional.empty()) {
                // Fix 090an: Variant 下标 (如 CopyMemory 中 baBuffer(maxLen),
                // maxLen As Optional Variant ByRef) — VB6_SA_AT 宏内 [(idx)-lBound]
                // 对 vb6_VARIANT 做减法 → C2088. 与 084o 一致转 Long.
                index = emitIndexAsLong(*node.positional[0]);
            }
            lastExpr_ = "VB6_SA_AT(" + elemCType + ", " + arrName + ", " + index + ")";
        } else if (actualDimCount == 2 && node.positional.size() == 2) {
            // 二维访问: arr(i, j) -> VB6_SA_ND_AT2(type, (vb6_SafeArrayND*)arr, i, j)
            // Fix 056: 动态数组声明为vb6_SafeArray1D*但ReDim后可能是ND, 需要强转
            std::string idx0 = emitIndexAsLong(*node.positional[0]);
            std::string idx1 = emitIndexAsLong(*node.positional[1]);
            std::string ndArr = "(vb6_SafeArrayND*)" + arrName;
            lastExpr_ = "VB6_SA_ND_AT2(" + elemCType + ", " + ndArr + ", " + idx0 + ", " + idx1 + ")";
        } else if (actualDimCount == 3 && node.positional.size() == 3) {
            // 三维访问: arr(i, j, k) -> VB6_SA_ND_AT3(type, (vb6_SafeArrayND*)arr, i, j, k)
            std::string idx0 = emitIndexAsLong(*node.positional[0]);
            std::string idx1 = emitIndexAsLong(*node.positional[1]);
            std::string idx2 = emitIndexAsLong(*node.positional[2]);
            std::string ndArr = "(vb6_SafeArrayND*)" + arrName;
            lastExpr_ = "VB6_SA_ND_AT3(" + elemCType + ", " + ndArr + ", " + idx0 + ", " + idx1 + ", " + idx2 + ")";
        } else {
            // 4 秩及以上 (VB6 到 60): 一律交 VB6_SA_ND_ATN —— 秩数与**全部**下标一次交全。
            // 以前这一条拼的是 `(int[]){indices[0], indices[1]}`(只塞两个) 却按 actualDimCount
            // 交给 vb6_SafeArrayND_Offset ⇒ 秩 >=4 时读的是 indices[2]/[3] 那两块栈上垃圾,
            // 偏移成了垃圾再拿去寻址: 实测 `Dim a4(1 To 2, 1 To 2, 1 To 2, 1 To 2)` **在范围内**
            // 也当场 0xC0000005 (x86/x64 同形)，而 1/2/3 秩各 0 错位。
            // 秩数取「源码写了几枚下标」而不是 actualDimCount: 两者不等时以前是静默少传，
            // 现在交给运行期按 dimCount 问一句 (交回错误 9，不再拿越界的下标去寻址)。
            std::vector<std::string> indices;
            for (auto& arg : node.positional) {
                indices.push_back(emitIndexAsLong(*arg));
            }
            lastExpr_ = "VB6_SA_ND_ATN(" + elemCType + ", (vb6_SafeArrayND*)" + arrName +
                        ", " + std::to_string(indices.size()) +
                        ndAtnSubscriptArg(indices);
            // 下标实参 (含复合字面量外层括号与 VB6_SA_ND_ATN( 的收括号) 只在
            // ndAtnSubscriptArg 里拼一次: 预处理器按顶层逗号切宏实参, `{a, b, c}` 里的花括号
            // 挡不住它 —— 少了外层括号就是 cl C4002 "VB6_SA_ND_ATN 参数过多"(实测 P4.bas)。
        }
        return;
    }
