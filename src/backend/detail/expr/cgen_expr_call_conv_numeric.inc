// cgen_expr_call_conv_numeric.inc - visit(IndexOrCallExpr&) 函数体片段：数值转换函数适配：CInt/CLng/CDbl/CByte/CSng/CBool 的 V 后缀与 BSTR 实参数值化
// 由 src/backend/detail/expr/cgen_expr_call_pad_conv.inc 拆出（2026-09-19），
// 在函数体内被 #include，非独立编译单元。内容 = 拆分前该文件第 165~248 行，逐行未改。

    // P8.4: Variant参数适配 — 如果目标函数不接受Variant但参数是Variant类型, 使用V后缀函数
    // CInt(Variant)→vb6_CIntV, CDbl(Variant)→vb6_CDblV, CLng(Variant)→vb6_CLngV
    // Fix 090d: 扩展覆盖 CByte/CSng/CBool (CByte("&H"&hex) 字符串实参同样需解析适配)
    if (callee == "vb6_CInt" || callee == "vb6_CLng" || callee == "vb6_CDbl"
        || callee == "vb6_CByte" || callee == "vb6_CSng" || callee == "vb6_CBool"
        // ai/032: 四档无符号/窄整型转换函数 —— 同口径 (Variant → *V, BSTR → vb6_NumVal)
        || callee == "vb6_CSByte" || callee == "vb6_CUInt"
        || callee == "vb6_CULng" || callee == "vb6_CULngLng"
        || callee == "vb6_CLngLng"
        // twinBASIC 形 CLngPtr 同路 (RTL vb6_CLngPtr* 已在头里备齐三档)
        || callee == "vb6_CLngPtr"
        // C30-11 第六十三刀（续）: CCur 同族 —— 以前不在本闸里，于是 `CCur(Null)` 发成
        // vb6_CCur(vb6_VariantToDouble(v))，Null 在提取时已丢，静默给 0（真值 94）。
        || callee == "vb6_CCur") {
        // 账 #416: Boolean 那一档问的是另一句话 ("True"/"False" 是话, 不是数) —— 桥的名字
        // 要在下面 V 后缀改写之前按 VB 函数认, 不能等 callee 被换掉之后再猜。
        const bool convIsBool = (callee == "vb6_CBool");
        // 检查第一个参数是否为Variant变量
        bool firstArgIsVariant = false;
        bool firstArgIsBstr = false;
        if (!node.positional.empty()) {
            auto& firstArg = node.positional[0];
            if (firstArg->kind == ASTNodeKind::IdentifierExpr) {
                auto& idArg = static_cast<IdentifierExpr&>(*firstArg);
                std::string argLower = idArg.name;
                std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                if (knownVariantVars_.count(argLower)) firstArgIsVariant = true;
                else if (knownBstrVars_.count(argLower)) firstArgIsBstr = true;
            }
            // Fix 036: 非标识符 Variant 表达式 (函数返回 Variant 的调用/类方法等) 也需 V 后缀
            // P2 (A11): V 后缀函数收整只槽 (vb6_VARIANT), 所以这里问的是槽, 不是类型。
            // 类型是 Variant 但 C 是数组本体 (Array/Split/Filter、Variant() 返回) 时,
            // 先按 SafeArray 臂装箱再进 V 后缀 —— 不许把载体直接递给 vb6_VARIANT 形参。
            bool firstArgIsSlot = false;
            if (!args.empty()) firstArgIsSlot = isVariantSlot(args[0], firstArg.get());
            // 账 #416 续 (2026-11-07): CBool 的 C 形参是 double, 晚绑定属性读 (Object.Prop)
            // 在实参适配那一站已被包成 vb6_VariantToDouble(...) —— 那一步对 "True"/"False"
            // 答 0 (vb6_Val 不认布尔话), 于是 CBool(xmlAttr.Text) 永远 False
            // (实物: ucTreeViewPlus.ctl 的 FontBold/Expanded/Checked 共 10 处, 旧产物
            //  Form3/Form5 字重 400, 真 VB6 700)。这里把 double 包装剥回去, 让内层整只槽
            // 走 V 后缀 (下面的 extractPrefixes 会按同一口径收尾)。只对 Boolean 那一档做 ——
            // 数值族问的是另一句话, 不在本条改动范围。
            // C30-11 第六十三刀（续）: `CCur` 同款 —— 它的实参也在上游被包成
            // vb6_VariantToDouble(...)，所以 firstArgIsSlot 为 false、上下的 V 后缀映射不生效，
            // CCur(Null) 就静默给 0（读数 oracle_num.vbs 要 94）。把同一枚包装剥回去即可。
            if (!firstArgIsSlot && (callee == "vb6_CBool" || callee == "vb6_CCur")
                && !args.empty()) {
                static const char* kVarToDbl = "vb6_VariantToDouble(";
                size_t pl = strlen(kVarToDbl);
                if (args[0].size() > pl && args[0].compare(0, pl, kVarToDbl) == 0
                    && args[0].back() == ')') {
                    std::string inner = args[0].substr(pl, args[0].size() - pl - 1);
                    if (isVariantSlot(inner, firstArg.get())) firstArgIsSlot = true;
                    // §11.255 (第二百七十三刀): `Null` 那一格 —— 真机 P282 C3x `cc = Null`
                    //   ⇒ 目标仍 2.5 + 94; 这条剥包装的闸以前只认**槽**, Null 字面量落回
                    //   宽松路 (VariantToDouble 折 0、不报错) ⇒ 0/err0。剥回后走 CCurV,
                    //   它在 Null 上报 94 (与 CCur(Null) 同口径)。
                    else if (inner == "vb6_VariantNull()") {
                        args[0] = inner;
                        argList.clear();
                        for (size_t ai = 0; ai < args.size(); ai++) {
                            if (ai > 0) argList += ", ";
                            argList += args[ai];
                        }
                        firstArgIsSlot = true;
                    }
                }
            }
            if (!firstArgIsVariant) firstArgIsVariant = firstArgIsSlot;
            if (!firstArgIsVariant && isVariantType(firstArg.get()) && !args.empty()) {
                args[0] = "vb6_VariantFromValue(" + args[0] + ")";
                argList.clear();
                for (size_t i = 0; i < args.size(); i++) {
                    if (i > 0) argList += ", ";
                    argList += args[i];
                }
                firstArgIsVariant = true;
            }
        }
        if (firstArgIsVariant) {
            if (callee == "vb6_CInt") callee = "vb6_CIntV";
            else if (callee == "vb6_CLng") callee = "vb6_CLngV";
            else if (callee == "vb6_CDbl") callee = "vb6_CDblV";
            else if (callee == "vb6_CByte") callee = "vb6_CByteV";
            else if (callee == "vb6_CSng") callee = "vb6_CSngV";
            else if (callee == "vb6_CBool") callee = "vb6_CBoolV";
            // C30-11 第六十三刀: CCur 以前没进这张表 —— `CCur(Null)` 发成
            // vb6_CCur(vb6_VariantToDouble(v))，Null 在这里已经变成 0（读数 oracle_num.vbs
            // 要 94）。CCurV 走 vb6_VariantConvNum，与 CInt/CLng 同口径。
            else if (callee == "vb6_CCur")  callee = "vb6_CCurV";
            // ai/032: 四档无符号/窄整型同上
            else if (callee == "vb6_CSByte")   callee = "vb6_CSByteV";
            else if (callee == "vb6_CUInt")    callee = "vb6_CUIntV";
            else if (callee == "vb6_CULng")    callee = "vb6_CULngV";
            else if (callee == "vb6_CULngLng") callee = "vb6_CULngLngV";
            else if (callee == "vb6_CLngLng")  callee = "vb6_CLngLngV";
            else if (callee == "vb6_CLngPtr")  callee = "vb6_CLngPtrV";
            // Fix 084l: 撤销 Fix 038b-2 的 Variant→double 提前提取 (getRuntimeParamCType
            // 把 CLng/CDbl/CInt 形参当作 double, 已将 lRet 替换为 vb6_VariantToDouble(lRet)).
            // V 后缀函数直接接受 vb6_VARIANT — 保留提取会产生 vb6_CLngV(double) → C2440.
            if (!args.empty()) {
                static const char* extractPrefixes[] = {
                    "vb6_VariantToDouble(", "vb6_VariantToLong("};
                for (auto* pre : extractPrefixes) {
                    size_t pl = strlen(pre);
                    if (args[0].compare(0, pl, pre) == 0 && args[0].size() > pl + 1) {
                        args[0] = args[0].substr(pl, args[0].size() - pl - 1);
                        argList.clear();
                        for (size_t ai = 0; ai < args.size(); ai++) {
                            if (ai > 0) argList += ", ";
                            argList += args[ai];
                        }
                        break;
                    }
                }
            }
        }
        // Fix 036: BSTR 参数 → vb6_NumVal 转换为 double (CInt/CLng/CDbl/CByte/CSng/CBool
        // 接 double). Fix 090d: vb6_Val 不识别 "&H" 前缀 (Val("&HFF")=0), 而 VB6 类型
        // 转换函数解析 &H/&O → CByte("&H" & hex) 需 vb6_NumVal; 十进制语义不变.
        // Fix 084c: 扩展检测到字符串级 BSTR 表达式 (vb6_Trim/vb6_BSTR_Concat/vb6_CStr
        // /vb6_VariantToString 等), 不仅限于已知 BSTR 标识符 — 否则
        // vb6_CLng(vb6_Trim(vb6_VariantToString(...))) 触发 C2440 "BSTR → double".
        bool argIsBstrExpr = firstArgIsBstr;
        if (!argIsBstrExpr && !args.empty()) {
            std::string& a0 = args[0];
            // EBuilder FrmAddM: `CInt(Me.MaskEdBoxSL.Text)` emits vb6_MaskEd_GetText(...)
            // (BSTR, listed in kBstrReturningCalls) — consult the shared table as well.
            argIsBstrExpr = isBstrReturningCall(a0) ||
                a0.find("vb6_Trim(") == 0 || a0.find("vb6_LTrim(") == 0 ||
                a0.find("vb6_RTrim(") == 0 || a0.find("vb6_StrConv(") == 0 ||
                a0.find("vb6_Mid(") == 0 || a0.find("vb6_Left(") == 0 ||
                a0.find("vb6_Right(") == 0 || a0.find("vb6_Replace(") == 0 ||
                a0.find("vb6_String(") == 0 || a0.find("vb6_Format(") == 0 ||
                a0.find("vb6_UCase(") == 0 || a0.find("vb6_LCase(") == 0 ||
                a0.find("vb6_Space(") == 0 || a0.find("vb6_IIfBSTR(") == 0 ||
                a0.find("vb6_Chr(") == 0 || a0.find("vb6_ChrW(") == 0 ||
                a0.find("vb6_BSTR_Concat(") == 0 || a0.find("vb6_BSTR_ConcatFree(") == 0 ||
                a0.find("vb6_BSTR_FromStr(") == 0 ||  // 第一百九十五刀: 拼接站发的是 ConcatFree
                a0.find("vb6_CStr") == 0 || a0.find("vb6_VariantToString(") == 0 ||
                a0.find("VB6_SA_AT(BSTR,") != std::string::npos ||
                // Fix 152g: 控件字符串属性读取器返回 BSTR/wchar_t*, 之前未列入
                // 白名单 → vb6_CLng(vb6_GetControlText(...)) 等把 BSTR 直接喂给
                // 接 double 的转换函数 → C2440 "wchar_t* → double"。VB6 里
                // CLng(Text1)/CDbl(Text1) 合法 (解析字符串), 需用 vb6_NumVal 桥接。
                // 生成码在右括号后带 "  /* ctrl prop read */" 注释, 前缀匹配不受影响。
                a0.find("vb6_GetControlText(") == 0 ||
                a0.find("vb6_GetSelText(") == 0 ||
                a0.find("vb6_GetControlTag(") == 0 ||
                a0.find("vb6_GetToolTipText(") == 0 ||
                a0.find("vb6_GetListItem(") == 0 ||
                a0.find("vb6_GetMenuCaption(") == 0;
        }
        if (argIsBstrExpr && !args.empty()) {
            // 账 #305 第一百九十五刀: 这一发若**自己造串** (如 ConcatFree), 先按拼接站同一张
            // 提名表落成 _own_N (语句末收回), 再包 NumVal —— 否则串被 NumVal 吃进去之后没人放
            // (VbEclipse MagneticWnd `CByte("&H" & Mid(...))` 实测)。
            hoistOwnedTempSlot(args[0], callee, 0, std::string());
            // 账 #416: 两位主人各问各的 —— 数值族问 vb6_NumVal, CBool 问 vb6_BoolVal。
            args[0] = std::string(convIsBool ? "vb6_BoolVal(" : "vb6_NumVal(") + args[0] + ")";
            argList.clear();
            for (size_t i = 0; i < args.size(); i++) {
                if (i > 0) argList += ", ";
                argList += args[i];
            }
        }
        // §11.277 (第二百九十五刀): 静态 Object 实参进数值转换站 —— 真机 P326 十五格：
        // Nothing（空针）⇒ **91**、活对象 ⇒ **450**，值交回空档（0 / False）。
        // 旧形把对象指针沿 `void* → double` 直接交进去（`vb6_CDbl(o)` 实测 C2440），
        // 或者经 vb6_CLngFromPtr 截成地址低半（C13 读数 -799091808）。
        // 这个判据只认**静态档是 Object** 的实参 —— 句柄那一族（`CLng(hWnd)`）在 C3 里
        // 不是 Object 而是 Long/Ptr，因此 CLngFromPtr 那条老路一字不动。
        if (!args.empty() && node.positional[0]
            && isStaticObjectVarExpr(node.positional[0].get(), args[0])) {
            const char* objFn = (callee == "vb6_CBool") ? "vb6_ObjectScalarBool"
                : (callee == "vb6_CDbl" || callee == "vb6_CSng" || callee == "vb6_CCur")
                    ? "vb6_ObjectScalarDouble"
                    : "vb6_ObjectScalarLong";
            callee = objFn;
            args[0] = "(void*)(" + args[0] + ")";
            argList.clear();
            for (size_t i = 0; i < args.size(); i++) {
                if (i > 0) argList += ", ";
                argList += args[i];
            }
        }
    }
