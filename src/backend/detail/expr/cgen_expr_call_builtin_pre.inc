// cgen_expr_call_builtin_pre.inc - visit(IndexOrCallExpr&) 函数体片段：内置函数前置拦截（IIf / VarPtr / TypeName(Me) / Choose / Array / IsMissing / Len）
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 300~620 行，逐行未改。

    // C3 扩展 (ai/032): `If(cond, truePart, falsePart)` 三元运算符。
    //
    // 与紧邻下面的 IIf 是**两条不同的路**, 不要合并:
    //   · `IIf` 是 VB6 内置**函数** —— 实参在调用前全部求值, 两个分支都会跑;
    //   · `If` 是 VB.NET 的**运算符** —— 只对选中的那一支求值。
    // 差别是实打实的: `If(d <> 0, a / d, 0)` 在 d = 0 时不除零, 换成 IIf 会。
    // C 的三目 `?:` 天生短路, 所以这里直接发 `((cond) != 0 ? t : f)`, 连运行期
    // 辅助函数都不需要 —— 而 IIf 因为是函数语义, 必须走 vb6_IIfBSTR/Long/Double/…
    // 那一族 "两支都先算好再选" 的调用。
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr &&
        node.positional.size() == 3) {
        auto& identIf = static_cast<IdentifierExpr&>(*node.callee);
        std::string ifLower = identIf.name;
        std::transform(ifLower.begin(), ifLower.end(), ifLower.begin(), ::tolower);
        if (ifLower == "if") {
            emitExpr(*node.positional[0]);
            std::string ifCond = std::move(lastExpr_);
            emitExpr(*node.positional[1]);
            std::string ifTrue = std::move(lastExpr_);
            emitExpr(*node.positional[2]);
            std::string ifFalse = std::move(lastExpr_);
            // VB6 的 True = -1, 判真按 "非 0", 与 IIf 那一支同一口径。
            // 两支的外层括号是必要的: 实参顺序影响 C 的求值顺序, 但更关键的是
            // 分支本身可能是逗号表达式外的低优先级运算 (`a = b`), 不括会改写结合性。
            lastExpr_ = "(((" + ifCond + ") != 0) ? (" + ifTrue + ") : (" + ifFalse + "))";
            return;
        }
    }

    // §11.223 (第二百四十一刀): `Error(n)` —— 这一段自己把整个调用发完（与上面 If/IIf 同形）。
    // 为什么不在 fixup 里改装 args：`Error` 在语义层没有符号，参数表空 ⇒ 走到 fixup 时
    // args 已被清空，改不到那一格（实测：改写没生效）。
    // 号按 VB6 的 CLng 语义收（真机 .temp/k231p/P340/P343/P345/P346）：
    //   Variant → vb6_CLngV（Null 报 94、"abc" 报 13、Empty = 0）；
    //   String  → vb6_CLngBSTR（"" 也报 13）；
    //   数值档 → vb6_CLng((double)(x))（银行家舍入：11.6→12 / 0.5→0）。
    // ⚠ 不能一把棱用 `vb6_CLng(x)` 宏：BSTR 在 C 里是 `wchar_t*`，_Generic 只看指针类型，
    // 落到 default 把地址当号 ⇒ `Error("abc")` 报 6 而不是 13（实测过）。
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.positional.size() == 1) {
        auto& identErr = static_cast<IdentifierExpr&>(*node.callee);
        std::string errLower = identErr.name;
        std::transform(errLower.begin(), errLower.end(), errLower.begin(), ::tolower);
        if (errLower == "error") {
            emitExpr(*node.positional[0]);
            std::string errArg = std::move(lastExpr_);
            switch (inferExprType(*node.positional[0])) {
                case Vb6Type::Variant: errArg = "vb6_CLngV(" + errArg + ")"; break;
                case Vb6Type::String:  errArg = "vb6_CLngBSTR(" + errArg + ")"; break;
                default:               errArg = "vb6_CLng((double)(" + errArg + "))"; break;
            }
            lastExpr_ = "vb6_ErrorFunc(" + errArg + ")";
            return;
        }
    }

    // 账 #308 · 第五百四十九刀 (b974): `NewEnumOf(Me)` —— 通用枚举器 (RTL vb6com_enum.c).
    // 显式形态 (用户拍板): 类作者在 NewEnum 里写 `Set NewEnum = NewEnumOf(Me)` 即可, 不必再
    // 照 VTableHandle.bas 手工垫 IEnumVARIANT vtable. 实参是工程类实例 → 走 cgen 既有装箱腿那
    // 一句 (vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc("<类>"), (void*)expr)) 包成真
    // IDispatch, 交 RTL 晚绑定枚举器按 Count / Item(i) 拉元素 (1 基, VB6 集合惯例).
    // 非工程类实参 (Object 变量) 原样当 IDispatch 交过去.
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.positional.size() == 1) {
        auto& identNE = static_cast<IdentifierExpr&>(*node.callee);
        std::string neLower = identNE.name;
        std::transform(neLower.begin(), neLower.end(), neLower.begin(), ::tolower);
        if (neLower == "newenumof") {
            emitExpr(*node.positional[0]);
            std::string neArg = std::move(lastExpr_);
            std::string neCls = inferClassTypeOfExpr(*node.positional[0]);
            if (!neCls.empty()) {
                lastExpr_ = "(void*)vb6_EnumVariant_FromDispatchOwned((void*)vb6_ComObject_FromBorrowedInstance(vb6_FindCoClassDesc(\""
                          + neCls + "\"), (void*)(" + neArg + ")))";
            } else {
                lastExpr_ = "(void*)vb6_EnumVariant_FromDispatchOwned((void*)(" + neArg + "))";
            }
            return;
        }
    }

    // P14.2.4: IIf特殊处理 - 调用类型化RTL函数(函数调用语义确保两个分支都求值,符合VB6规范)
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.positional.size() == 3) {
        auto& ident = static_cast<IdentifierExpr&>(*node.callee);
        std::string iifLower = ident.name;
        std::transform(iifLower.begin(), iifLower.end(), iifLower.begin(), ::tolower);
        if (iifLower == "iif") {
            /* 第三百六十五刀: 实参是 COM 属性链（`Label1.Font.Bold` / `Label1.Visible`）时,
               `emitExpr` 只留下 comObjExpr_ / comMemberName_ 两个线索, lastExpr_ **不是值**
               （值的落定本来由消费者调用 resolveComValue 完成）。IIf 以前不当下消费, 于是整句
               退化成“接收者成员本身”:
                 探针 `.temp/probe_iif/p1`
                   IIf(Label1.Font.Bold, 1, 0)  → False   （应为 1）
                   x = IIf(Label1.Font.Bold, 11, 22) → 0（应为 11）
                   IIf(Label1.Font.Bold, "ta","fa") → False（应为 "ta"）
               这里**不走** resolveComValue: 那条会 hoistComRecvTemp 往表达式中间插声明。
               只按线索直接拼一个读口调用, 口径与它那几档函数名一致。 */
            auto iifTakeComArg = [&](std::string& val, Expr* arg, bool isCond) {
                if (!isComMarker_) return;
                isComMarker_ = false;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                std::string obj = std::move(comObjExpr_);
                std::string mem = std::move(comMemberName_);
                comObjExpr_.clear();
                comMemberName_.clear();
                const std::string args = obj + ", L\"" + mem + "\")";
                if (isCond) {
                    /* 第三百六十八刀: 条件位不按猜测的标量类型取码 —— 晚绑定读回来的是**值**本身,
                       是对象 (Font) 还是 BSTR (Caption) 只有运行时知道。交 vb6_IIfCondVar 按值分档:
                       对象 → 13/91, 字符串 → 整串解析, Null → 假。 */
                    val = "vb6_IIfCondVar(vb6_ComGetProp(" + args + ")";
                    return;
                }
                switch (inferExprType(*arg)) {
                    case Vb6Type::String:
                        val = "vb6_ComGetStringProp(" + args; break;
                    case Vb6Type::Single: case Vb6Type::Double:
                    case Vb6Type::Currency: case Vb6Type::Date:
                        val = "vb6_ComGetDoubleProp(" + args; break;
                    case Vb6Type::Object: case Vb6Type::DataObject:
                        val = "vb6_ComGetObjectProp(" + args; break;
                    default:
                        val = "vb6_ComGetIntProp(" + args; break;
                }
            };
            emitExpr(*node.positional[0]);
            std::string cond = std::move(lastExpr_);
            iifTakeComArg(cond, node.positional[0].get(), true);
            /* 第三百六十八刀: IIf 的条件形参是 `Expression As Boolean` —— 按静态类型分档转,
               与 If/While 的真假站不同。真机表 (.temp/probe_iifobj): 对象 13 / Nothing 91 /
               "123" 真 / "L" 13 / Null 假。见 vb6rtl_com.c 里 vb6_IIfCondObj/Str 的注释。 */
            {
                const Vb6Type condType = inferExprType(*node.positional[0]);
                if (condType == Vb6Type::String) {
                    cond = "vb6_IIfCondStr(" + cond + ")";
                } else if (condType == Vb6Type::Object || condType == Vb6Type::DataObject) {
                    cond = "vb6_IIfCondObj((void*)(intptr_t)(" + cond + "))";
                } else if (node.positional[0]->kind == ASTNodeKind::LiteralExpr) {
                    /* Nothing 字面量: 收到 Boolean 形参时是 91, 不是假。 */
                    auto& le368 = static_cast<LiteralExpr&>(*node.positional[0]);
                    if (le368.literalKind == LiteralKind::Nothing) {
                        cond = "vb6_IIfCondObj((void*)NULL)";
                    }
                } else if (node.positional[0]->kind == ASTNodeKind::MemberAccessExpr) {
                    /* 窗体控件属性读: 读法本身决定档 —— 文本类那几枚交 BSTR, 其余仍按 `!= 0`。 */
                    auto& me368 = static_cast<MemberAccessExpr&>(*node.positional[0]);
                    if (me368.object && me368.object->kind == ASTNodeKind::IdentifierExpr) {
                        IdentifierExpr& oid368 = static_cast<IdentifierExpr&>(*me368.object);
                        std::string ol368 = Symbol::toLower(oid368.name);
                        auto itc368 = knownFormControls_.find(ol368);
                        if (itc368 != knownFormControls_.end()) {
                            const std::string rf368 = getControlPropReadFn(itc368->second, me368.memberName);
                            if (rf368 == "vb6_GetControlText" || rf368 == "vb6_GetSelText"
                                || rf368 == "vb6_MaskEd_GetText" || rf368 == "vb6_MaskEd_GetClipText") {
                                cond = "vb6_IIfCondStr(" + cond + ")";
                            }
                        }
                    }
                }
            }
            // VB6 True=-1, C needs explicit !=0
            //
            // §11.256 (第二百七十四刀): 条件位与 If/Do 同一口径 —— **Null 当假**。
            // 真机 P283（`.temp/k256p`）: `IIf(Null,1,2)` / `IIf((Trim(Null)=""),1,2)` /
            // `IIf(x,1,2)`（x=Null）全答 **2**；旧形把 Variant 当裸标量比 `struct != 0`
            // （实测 4 条 C2088 编不过），命中的那一支也错成真支。
            // 判据只问两枚既有入口：§11.255 的装箱（Null 字面量 / 比较站 / 逻辑站）与
            // §11.255 的条件位（Variant 槽）。都不命中才落回原来的 `!= 0`（逐字节不变）。
            {
                const std::string condBox = nullGuardBoxV255(node.positional[0].get(), cond);
                if (!condBox.empty()) {
                    cond = "vb6_VariantToBool(" + condBox + ")";
                } else {
                    const std::string condTruth = conditionTruthExpr(cond, node.positional[0].get());
                    cond = (condTruth == cond) ? ("((" + cond + ") != 0)") : condTruth;
                }
            }
            emitExpr(*node.positional[1]);
            std::string trueVal = std::move(lastExpr_);
            iifTakeComArg(trueVal, node.positional[1].get(), false);
            emitExpr(*node.positional[2]);
            std::string falseVal = std::move(lastExpr_);
            iifTakeComArg(falseVal, node.positional[2].get(), false);
            // Type dispatch: BSTR > double > long
            auto isBstrResult = [&](const std::string& e) -> bool {
                if (e.compare(0, 8, "vb6_BSTR") == 0) return true;
                if (e.find("VB6_SA_AT(BSTR,") != std::string::npos) return true;
                static const char* bstrPfx[] = {"vb6_BSTR_FromStr","vb6_Left","vb6_Right","vb6_Mid",
                    "vb6_UCase","vb6_LCase","vb6_Trim","vb6_LTrim","vb6_RTrim","vb6_Chr",
                    "vb6_Str","vb6_CStr","vb6_Format","vb6_Replace","vb6_Space","vb6_String",
                    "vb6_Command","vb6_CurDir","vb6_Environ","vb6_Dir",
                    "vb6_IIfBSTR","vb6_InputBox","vb6_App_Path","vb6_App_EXEName","vb6_App_Title","vb6_App_HelpFile",
                    "vb6_Console_ReadLine","vb6_Console_ReadKey",  // Fix 161: Console 输入返回 BSTR
                    "vb6_GetControlText","vb6_GetControlCaption",nullptr};
                for (int i = 0; bstrPfx[i]; i++)
                    if (e.compare(0, strlen(bstrPfx[i]), bstrPfx[i]) == 0) return true;
                std::string low = e;
                std::transform(low.begin(), low.end(), low.begin(), ::tolower);
                return knownBstrVars_.count(low) > 0;
            };
            // 第359刀: isBstrResult 只按发码文本前缀认 BSTR, 认不出「UDT 的 String 字段读」
            // (形如 VB6_SA_AT(vb6_type_ShadowBandStruct, ..., i).Key —— 尾随成员点, 不是
            // VB6_SA_AT(BSTR, 那一形)。真语料 PPCoolBarBands.pag:608 `IIf(i <> CurrIndex,
            // PropShadowBands(i).Key, vbNullString)` 两支都是 String, 却因文本没命中 BSTR
            // 名单, 坠到下面 line 238 的 `.find('.')!=npos` (把成员点当小数点) -> IIfDouble
            // -> BSTR/NULL 喂 double 实参 -> C2440。补一条按 AST 声明档 (inferExprType) 的
            // String 判定, 但要求**两支都是 String** 才落 IIfBSTR; 混型 (一支 String 一支 Double,
            // 如 ucTreeViewPlus `IIf(IsNumeric(.Text), Val(.Text), .Text)`) 留给原路, 否则 double
            // 的 Val() 塞进 BSTR 形参 C2440。与 Fix 046/§11.257 同口径。
            auto iifArgIsStr = [&](int idx) -> bool {
                return idx < (int)node.positional.size() && node.positional[idx]
                    && inferExprType(*node.positional[idx]) == Vb6Type::String;
            };
            // Fix 046: IIf Variant arg extraction — when typed IIf function
            // is selected but an arg is a Variant, extract the concrete value.
            auto iifArgIsVariant = [&](int idx) -> bool {
                const std::string& val = (idx == 1) ? trueVal : falseVal;
                if (isVariantSlot(val, nullptr)) return true;  // P1.3: ast 不可得 (val 取自 trueVal/falseVal 局部文本)
                auto& arg = node.positional[idx];
                if (arg->kind == ASTNodeKind::IdentifierExpr) {
                    auto& idArg = static_cast<IdentifierExpr&>(*arg);
                    std::string argLower = idArg.name;
                    std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                    if (knownVariantVars_.count(argLower)) return true;
                }
                return false;
            };
            auto extractVariantArg = [&](std::string& val, int idx, const char* extractFn) {
                if (iifArgIsVariant(idx)) {
                    val = std::string(extractFn) + "(" + val + ")";
                }
            };
            // C30-10 第四十二刀: **两支档不一致**时 VB6 的 IIf 答「被选中那一支自己的
            // 子类型」，不是把两支升到公共档（用户真 VB6 日志 D03/D09/D10）:
            //   IIf(True, 1, 40000) → Integer（选 1）     ← 以前 Long
            //   IIf(True, Null, 1)  → Null                ← 以前 Long
            //   IIf(False, Null, 1) → Integer             ← 以前 Long
            // 两支本来就同档的那一族（D01/D02/D04/D05/D06/D07/D08/D11）不动 —— 它们今天
            // 已经逐条对上，发码保持逐字节不变。
            // 判据只认「静态能确定」的两形: 窄化与否不同，或某一支是 Null 字面量；BSTR
            // 参与的混型维持原路（不把 BSTR 所有权拉进这一形）。落到 vb6_IIfVariant:
            // 它把**被选中**那一枚原样交回、清掉另一枚，正是 VB6 的口径。
            {
                auto iifIsNullLit = [&](int idx) -> bool {
                    auto* a = node.positional[idx].get();
                    if (a && a->kind == ASTNodeKind::LiteralExpr)
                        return static_cast<const LiteralExpr&>(*a).literalKind == LiteralKind::Null;
                    return false;
                };
                const bool iifBstrAny = isBstrResult(trueVal) || isBstrResult(falseVal);
                const bool iifNarrowDiff =
                    isNarrowIntExpr(node.positional[1].get()) != isNarrowIntExpr(node.positional[2].get());
                // §11.257 (第二百七十五刀): 任一支是 **Boolean** 也要走 Variant 那一形 ——
                // 真机 P286 读数：`IIf(1, True, False)` = Boolean True、`IIf(1, True, 1)` = True，
                // 而 Long 那一形把 Boolean 压成 -1（打出来是 "-1"）。
                // 口径与上面那一段同一句：「IIf 答被选中那一支自己的子类型」。
                const bool iifBoolAny =
                    (node.positional[1] && inferExprType(*node.positional[1]) == Vb6Type::Boolean)
                    || (node.positional[2] && inferExprType(*node.positional[2]) == Vb6Type::Boolean);
                if (!iifBstrAny && (iifNarrowDiff || iifBoolAny || iifIsNullLit(1) || iifIsNullLit(2))) {
                    lastExpr_ = "vb6_IIfVariant(" + cond + ", "
                        + wrapVariantValue(node.positional[1].get(), trueVal) + ", "
                        + wrapVariantValue(node.positional[2].get(), falseVal) + ")";
                    return;
                }
            }
            if (isBstrResult(trueVal) || isBstrResult(falseVal)
                || (iifArgIsStr(1) && iifArgIsStr(2))) {
                // b940: 选 IIfBSTR 形时，两支都必须是真正的 BSTR 实参。
                // 原实现只对 knownVariant 槽抽 vb6_VariantToString，其他非 BSTR 支
                // 原样塞进 vb6_IIfBSTR(BSTR) 形参 —— APIBible GetFunction：
                //   strTempText(0) = IIf(IsNull(Fields(0)), "", Fields(0))
                // 的 false 支是 vb6_ComCallObject(...) 交回的 ADODB.Field 对象指针，
                // C 隐式转 BSTR 后把对象结构体当字符串读/替换（字段全 Null 时也一样），
                // 列表点击函数在 GetFunction 里断流、右侧详情完全不刷新。
                // 对 ComCallObject 先取默认成员 (Field.Value) 再走宽松 & 串化：
                // 未被选中的 Null 支保持空串，不触发严格 94。
                auto coerceIifBstr = [&](std::string& val, int idx) {
                    if (iifArgIsVariant(idx)) {
                        val = "vb6_VariantToString(" + val + ")";
                        return;
                    }
                    if (isBstrResult(val)) return;
                    if (val.compare(0, 18, "vb6_ComCallObject(") == 0) {
                        val = "vb6_AmpStr(vb6_VariantFromComResult(vb6_ComGetDefaultValue("
                              + val + ")))";
                        return;
                    }
                    if (idx < (int)node.positional.size() && node.positional[idx])
                        val = wrapToBSTR(val, *node.positional[idx]);
                };
                coerceIifBstr(trueVal, 1);
                coerceIifBstr(falseVal, 2);
                lastExpr_ = "vb6_IIfBSTR(" + cond + ", " + trueVal + ", " + falseVal + ")";
            } else if (trueVal.find('.') != std::string::npos || falseVal.find('.') != std::string::npos) {
                extractVariantArg(trueVal, 1, "vb6_VariantToDouble");
                extractVariantArg(falseVal, 2, "vb6_VariantToDouble");
                lastExpr_ = "vb6_IIfDouble(" + cond + ", " + trueVal + ", " + falseVal + ")";
            } else if (iifArgIsVariant(1) && iifArgIsVariant(2)) {
                // Both args are Variant — use vb6_IIfVariant (accepts VARIANT args)
                lastExpr_ = "vb6_IIfVariant(" + cond + ", " + trueVal + ", " + falseVal + ")";
            } else {
                extractVariantArg(trueVal, 1, "vb6_VariantToLong");
                extractVariantArg(falseVal, 2, "vb6_VariantToLong");
                lastExpr_ = "vb6_IIfLong(" + cond + ", " + trueVal + ", " + falseVal + ")";
            }
            return;
        }
    }

    // P18-D: VarPtr special handling - returns address of variable
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.positional.size() == 1) {
        auto& ident = static_cast<IdentifierExpr&>(*node.callee);
        std::string vpLower = ident.name;
        std::transform(vpLower.begin(), vpLower.end(), vpLower.begin(), ::tolower);
        if (vpLower == "varptr") {
            emitExpr(*node.positional[0]);
            /* Fix 082: VarPtr must return intptr_t, not int32_t.
               On x64, (int32_t)(intptr_t) truncates 8-byte pointers.
               Use (intptr_t) instead — safe on both x86 (4 bytes) and x64 (8 bytes). */
            /* Fix 084aa: VarPtr(函数调用) — 调用结果不是左值, &(call) → C2102.
               用复合字面量 &(void*){call} 包装 (VarPtr(.Glob(0)) 中的 .Glob 是 COM 属性
               调用 vb6_ComCall(...)); 变量/字段/数组元素保持原 &(expr). */
            bool vpIsCall = false;
            if (!lastExpr_.empty()
                && (std::isalpha(static_cast<unsigned char>(lastExpr_[0])) || lastExpr_[0] == '_')) {
                size_t vpParen = lastExpr_.find('(');
                if (vpParen != std::string::npos) {
                    vpIsCall = true;
                    for (size_t j = 0; j < vpParen; j++) {
                        char ch = lastExpr_[j];
                        if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') {
                            vpIsCall = false;
                            break;
                        }
                    }
                }
            }
            // Fix 092s: VB6_SA_AT / VB6_SA_ND_ATn 展开后是**左值** (SafeArray 元素),
            // 不能按"调用结果非左值"走复合字面量 — VarPtr(uOutput.Buffer(0)) 曾生成
            // (intptr_t)&(void*){VB6_SA_AT(...)} → C2440 (cTlsSocket 4093).
            // 注意 vb6_VariantArrayGet 按值返回, 不在白名单内.
            bool vpIsLvalue092s = lastExpr_.compare(0, 10, "VB6_SA_AT(") == 0
                || lastExpr_.compare(0, 12, "VB6_SA_ND_AT") == 0;
            // Fix 159-C: VarPtr(Variant 数组元素) — vb6_VariantArrayGet 按值返回
            // vb6_VARIANT 结构体, 复合字面量 &(void*){...} 把它塞进 void* 槽 →
            // C2440 "无法从 vb6_VARIANT 转换为 void *" (VTableHandle.c 181/187/267
            // ObjPtr(VarArgList(i)), VBFlexGrid.c 18504~18645 VarPtr(Value(i))).
            // 158f 的 vb6_VariantArrayElemPtr(vb6_VARIANT*, int32_t) 正是"取元素地址",
            // 与 vb6_VariantArrayGet 同参数形态 → 直接改名, 得到真左值地址.
            if (isVariantSlotElemRead(lastExpr_)) {
                lastExpr_ = "(intptr_t)" + variantSlotElemAddrRead(lastExpr_);
                return;
            }
            if (vpIsCall && !vpIsLvalue092s) {
                // ucSegmentedControl 的 mIOleInPlaceActivate.bas:
                //   `Invoke(..., QueryInterface, VarPtr(Str2Guid(IID_IOleInPlaceActiveObject)), ...)`
                // Str2Guid 返回 GUID (用户 UDT)。MSVC C 模式不支持把结构体 rvalue 塞进
                // `(T){expr}` 复合字面量 (会被当成首成员初始化 → C2440)，所以先落一枚
                // 块作用域临时再取址；标量 (void*/intptr_t 返回) 仍走原复合字面量。
                std::string vpUdt = node.positional[0] ? inferUdtTypeOfExpr(*node.positional[0]) : std::string();
                if (!vpUdt.empty()) {
                    std::string vpTemp = "_vp_" + std::to_string(varPtrTempCounter_++);
                    c_.emitLine(vpUdt + " " + vpTemp + " = " + lastExpr_ + ";  /* VarPtr(UDT 临时) */");
                    lastExpr_ = "(intptr_t)&" + vpTemp;
                } else {
                    lastExpr_ = "(intptr_t)&(void*){" + lastExpr_ + "}";
                }
            } else if (!lastExpr_.empty() && (std::isdigit(static_cast<unsigned char>(lastExpr_[0])) || lastExpr_[0] == '(')) {
                if (lastExpr_.size() > 1 && lastExpr_[0] == '(' && lastExpr_[1] == '*') {
                    // Fix 090h: (*name) / (*name).field / (*name)[idx] — ByRef 参数解引用是左值
                    // (如 VarPtr(File) → (*File), File As ByRef Variant; VarPtr(uFile.BufferArray)
                    // → (*uFile).BufferArray). 此前落入下方复合字面量分支, 生成
                    // (intptr_t)&(int32_t){(*File)} → C2440 (vb6_VARIANT → int32_t 初始化失败).
                    lastExpr_ = "(intptr_t)&(" + lastExpr_ + ")";
                } else {
                    // Fix 086: VarPtr(常量) — 常量被内联为字面量 (或括号表达式), 不可取址.
                    // 用 int32_t 复合字面量承载 (VB6 语义: 取常量临时副本地址).
                    lastExpr_ = "(intptr_t)&(int32_t){" + lastExpr_ + "}";
                }
            } else {
                lastExpr_ = "(intptr_t)&(" + lastExpr_ + ")";
            }
            return;
        }
    }

    // C30-11 第九十四刀: TypeName(<定长串>) —— 真机答 "String"。
    //
    // 读数 (.temp/k93/vb6probe/RealMachineProbe.bas 真机输出):
    //   A11 TypeName(module String*5)     = [String] err=0
    //   A12 TypeName(UDT field String*5)  = [String] err=0
    // 改前本仓 A11/A12 都答 "Object": 定长串在 C 侧是内联 `char[N]`，装进 Variant 的是
    // 数组退化的那枚 `char*` —— vb6_VariantFromValue 只认 BSTR 槽，指针按对象包 ⇒ TypeName 答 Object。
    // 定长串的 TypeName 在真机上是**不变的常量**（声明档决定，与装着几个字符无关；
    // A14/A16 越界赋值后仍是 String），所以与上面 TypeName(Me)/TypeName(类变量) 同一形：
    // 编译期折成字面量，不绕运行期那一问。
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.named.empty() && node.positional.size() == 1 && node.positional[0]) {
        auto& tnIdent94 = static_cast<IdentifierExpr&>(*node.callee);
        std::string tnLow94 = tnIdent94.name;
        std::transform(tnLow94.begin(), tnLow94.end(), tnLow94.begin(), ::tolower);
        if (tnLow94 == "typename" && !fixedStrLenOfExpr(*node.positional[0]).empty()) {
            lastExpr_ = "vb6_BSTR_FromStr(L\"String\")";
            return;
        }
    }

    // C30-11 第九十五刀: 整型目标上的 Int/Fix/Abs(<整只 Variant 槽>) —— 真机 Null 进 ⇒ 94 + 目标不动。
    //
    // 读数 (.temp/k93/vb6probe/RealMachineProbe.bas 真机输出):
    //   C3 Int(v=Null) into Long = [-1] err=94
    //   C4 Abs(v=Null) into Long = [-1] err=94
    // 改前本仓这两格都是 [0] err=0：发的是 vb6_Int(vb6_VariantToDouble(v))，而
    // vb6_VariantToDouble **宽松**（Null → 0.0、不报错），于是「标记 + 临时量」那套守卫白设。
    //
    // 这一问必须由赋值站先标（只有它知道目标是整型标量，见 nullFamIntTarget_ 的说明）；
    // 本站只负责改道，与 Len/LenB 那一形同构：`vb6_VariantToLong(vb6_IntV(x))` ——
    // IntV 把 Null 原样带出来，VariantToLong 那一站报 94，外层 ChkLong/FltToLng 原样不动。
    if ((nullFamIntTarget_ || nullFamDblTarget_) && node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.named.empty() && node.positional.size() == 1 && node.positional[0]) {
        auto& ni95 = static_cast<IdentifierExpr&>(*node.callee);
        std::string fn95 = ni95.name;
        std::transform(fn95.begin(), fn95.end(), fn95.begin(), ::tolower);
        const char* vName95 = fn95 == "abs" ? "vb6_AbsV("
                            : fn95 == "fix" ? "vb6_FixV("
                            : fn95 == "int" ? "vb6_IntV(" : nullptr;
        if (vName95) {
            // 只改道一次 —— 右值顶层那一枚。
            const bool dbl97 = nullFamDblTarget_ && !nullFamIntTarget_;
            nullFamIntTarget_ = false;
            nullFamDblTarget_ = false;
            emitExpr(*node.positional[0]);
            if (dbl97) {
                // 第九十七刀 (§11.75): Double 目标 —— 先严格转 double（Null ⇒ 94、文本非数字 ⇒ 13），
                // 再交回 vb6_Int/Fix/Abs 本身（不能走 IntV：Abs(-1.5) 会被弄成 2）。
                // 目标不动由赋值站的守卫 + 临时量兜（序号变了就不写）。
                const char* fnD97 = fn95 == "abs" ? "vb6_Abs("
                                  : fn95 == "fix" ? "vb6_Fix(" : "vb6_Int(";
                lastExpr_ = std::string(fnD97) + "vb6_DblStrict(" + lastExpr_ + "))";
            } else {
                lastExpr_ = std::string("vb6_VariantToLong(") + vName95 + lastExpr_ + "))";
            }
            return;
        }
    }

    // Fix 092t: TypeName(Me) — Me 在 C 侧是类指针 (vb6_cls_pvSubClass*), 而
    // vb6_TypeName 形参是 vb6_VARIANT → C2440 (pvSubClass 543/544,
    // clsSubClass.cls 497/498: App.LogEvent TypeName(Me) & ...).
    // 类名在编译期已知 (vbp 的 Class= 名 == moduleName_), 直接折叠为字符串字面量 —
    // 这也是 VB6 语义上唯一正确的形态: TypeName(对象实例) 返回其实类的名字,
    // 经 Variant 包装对象只会得到 "Object".
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.positional.size() == 1 && node.positional[0]
        && node.positional[0]->kind == ASTNodeKind::MeExpr && isClassModule_) {
        auto& tn092t = static_cast<IdentifierExpr&>(*node.callee);
        std::string tnLower092t = tn092t.name;
        std::transform(tnLower092t.begin(), tnLower092t.end(), tnLower092t.begin(), ::tolower);
        if (tnLower092t == "typename") {
            lastExpr_ = "vb6_BSTR_FromStr(L\"" + moduleName_ + "\")";
            return;
        }
    }

    // 账 #305 §B189 第二档 (第八十八刀): TypeName(<一枚 typed 工程类变量>) —— VB6 答的是
    // **声明档那个类的模块名**，而这一路改前把实参装进槽再去问 vb6_TypeName: 槽里是裸实例
    // 指针 (不是 §B189 第一档认得出的那枚包装器)，于是交回 "Object" (两台实测:
    // .build/k93_t 的 A 臂 42060)。真语料 9949 份里 65 处拿 TypeName 比工程内类名，56 处比的
    // 就是自己那个类 ⇒ 承面在行为，不在外观。
    // 闸门三条，都在**发码之前**问完 (发射实参只在决定折之后才做，免得拒折时留下发射副作用):
    //   · 实参必须是一枚裸标识符 —— 调用结果/成员读那一族的值不是"一枚变量"，声明档说了不算;
    //   · 名字被谁 Implements 过 ⇒ 这是接口视图，VB6 答实体的真身类名，声明档不是答案 ⇒ 不折
    //     (真语料那 9 处 CEmployeeCol 那一族就是这一形);
    //   · 控件那一族留在闸门外 (与 boxIntoLateSlot 同一条负条件): 窗体上的子控件在 C 侧的值是
    //     HWND，按声明档折会给句柄报出个类名 —— tests/setobj 钉的 TypeName(o) = "TextBox"
    //     那一档归宿主那一问 (Fix 112) 管。
    // NULL 那一支与第八十七刀同一条口径: 对象变量不指向对象 = "Nothing"。
    // 第四道闸 (§B147 那一条口径用在这里): 实参是**整枚槽** ⇒ 这一问是运行期的, 声明档不是答案。
    // 逼出这条闸的是 A/B 上唯一一处真语料移动 (尺 .build/k96_ab.py, 读数 .build/k96_ab.txt):
    // VBFlexGrid.ctl 的 `Public Property Let ColImageList(ByVal Index As Long, ByVal Value As Variant)`
    // 里 `TypeName(Value) = "ImageList"` 被折成了常量 —— 因为"这枚标识符是哪一枚类"按名查的那张表
    // (knownClassVars_)把**另一个过程**里那枚 `Property Let FlexDataSource(ByVal Value As
    // IVBFlexDataSource)` 的声明漏了过来 (两台产物对上: 改前那一行发的是 `vb6_TypeName(vb6_VariantFromValue(
    // vb6_VariantFromValue(Value)))`, 内层那一枚就是"Value 是槽"的既有答案)。折了就是把这个分支
    // 变成恒假 ⇒ 静默行为改动, 不是外观改动。
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.positional.size() == 1 && node.positional[0]
        && node.positional[0]->kind == ASTNodeKind::IdentifierExpr) {
        auto& tnId88 = static_cast<IdentifierExpr&>(*node.callee);
        std::string tnLow88 = tnId88.name;
        std::transform(tnLow88.begin(), tnLow88.end(), tnLow88.begin(), ::tolower);
        if (tnLow88 == "typename") {
            std::string tnCls88 = inferClassTypeOfExpr(*node.positional[0]);
            std::string tnSpell88 = tnCls88.empty() ? std::string() : projectClassNameOf(tnCls88);
            if (!tnSpell88.empty() && !classUsedAsInterface(tnCls88)
                && !isVariantType(node.positional[0].get())) {
                std::string tnKeep88 = lastExpr_;
                emitExpr(*node.positional[0]);
                std::string tnArg88 = lastExpr_;
                lastExpr_ = tnKeep88;
                if (tnArg88.find("vb6_hwnd_") == std::string::npos
                    && tnArg88.find("vb6_form_ctrl_") == std::string::npos) {
                    lastExpr_ = "(((" + tnArg88 + ") != NULL) ? vb6_BSTR_FromStr(L\""
                              + tnSpell88 + "\") : vb6_BSTR_FromStr(L\"Nothing\"))";
                    return;
                }
            }
            // C30-10 第三十一刀: TypeName(<一枚前期绑定 COM 接口变量>) —— VB6 答的是**实际对象
            // 的 coclass 名** (实测 `Dim d As New Scripting.Dictionary` → "Dictionary"),
            // 而这一路改前把接口指针当 LongPtr 装箱: 局部声明把接口指针登记进
            // knownLongPtrVars_ (x64 指针宽度那一问, cgen_decl_var.cpp:326), 于是
            // wrapVariantValue 发 `vb6_VariantFromValue((intptr_t)d)` ⇒ VT_I8 ⇒ TypeName
            // 答 "Long" (夹具 tests/dict_native/NewBind.bas 的 n3; 同一轮发码里的模块级
            // gDict 与局部 RegExp 都对, 只错「局部 + 类型化接口」这一格 —— 前者不登记
            // LongPtr、后者是 void*, 两条都不进 (intptr_t) 那一档)。
            // 闸门只开在**这一站**: 装箱表 (wrapVariantValue/boxToVariant) 一个字不动 ——
            // 那张表喂的是 Is Nothing / `Set v = d` 一类的**值语义**, 改它影响面大。
            // 判据是 knownTypedComVars_ 那张**名字表** (工程类不在其中: 它们登记在
            // knownClassVars_, 上面那一块已按声明档折过), 所以对撞名免疫。
            // 显式转 void*: `vb6_VariantFromValue` 的 _Generic 没有 vb6_ComIface_* 那一档,
            // 落 default = vb6_VariantObject (vt=VT_DISPATCH, 构造侧 AddRef) —— 这正是
            // vb6_TypeName 里「宿主 HWND / 工程包装器 / CreateObject coclass」三问的入口,
            // 取值语义与模块级那一格 (n4) 逐字同形。
            {
                const std::string tnLowLoc =
                    Symbol::toLower(static_cast<IdentifierExpr&>(*node.positional[0]).name);
                if (knownTypedComVars_.count(tnLowLoc)) {
                    std::string tnKeepLoc = lastExpr_;
                    emitExpr(*node.positional[0]);
                    const std::string tnArgLoc = std::move(lastExpr_);
                    lastExpr_ = tnKeepLoc;
                    lastExpr_ = "vb6_TypeName(vb6_VariantFromValue((void*)(" + tnArgLoc + ")))";
                    return;
                }
            }
        }
    }

    // P18-E: Choose special handling - nested ternary chain
    if (node.callee && !node.positional.empty()) {
        std::string csLower;
        if (node.callee->kind == ASTNodeKind::IdentifierExpr) {
            csLower = static_cast<IdentifierExpr&>(*node.callee).name;
        } else if (node.callee->kind == ASTNodeKind::MemberAccessExpr) {
            // Fix 137a: VBA.Choose(...) / VBA.Switch(...) — 源码以 VBA. 成员形态调用
            // (VBFlexGrid.ctl 3824, MainForm.frm 567/571, UserEditingForm.frm 242).
            // 需先约简 MemberAccessExpr 得到全局函数名再按 builtin 折叠, 否则 fallback
            // 生成裸 vb6_Choose(...) 直调 → 无签名/类型信息 → LNK2019 (VBFLXGRD).
            auto& maCs = static_cast<MemberAccessExpr&>(*node.callee);
            if (maCs.object && maCs.object->kind == ASTNodeKind::IdentifierExpr) {
                std::string objnm = Symbol::toLower(static_cast<IdentifierExpr&>(*maCs.object).name);
                if (objnm == "vba" || objnm == "vba5") {
                    csLower = maCs.memberName;
                }
            }
        }
        std::transform(csLower.begin(), csLower.end(), csLower.begin(), ::tolower);
        if (csLower == "choose" && node.positional.size() >= 2) {
            emitExpr(*node.positional[0]);
            std::string idx = std::move(lastExpr_);
            // C30-10 第五十五刀: `Choose` **一律发变体三目**，越界交 `vb6_VariantNull()`。
            // 真 VB6 采集器 U 的 S 段 16 行读数：选中支原样（Choose(1,1,40000&) → Integer 1、
            // Choose(1,Null,1) → Null、Choose(1,1.5!,1.7) → Single 1.5），越界/无匹配 → Null
            // （S07 Choose(3,1,2) / S08 Choose(0,1,2) / S15 Switch(False,1,False,2)）。
            // 最后这三行只有**整只 VARIANT** 表达得出来：标量三目两支同型，给不出 Null。
            // 上一刀留的"同档走标量三目"那一半正是这三行对不上的原因；本刀把代价挪到消费面：
            // 类型 oracle 对 choose/switch 答 Variant ⇒ 赋值站出 vb6_VariantToLong(...)、
            // 算术站走 §B145 那一族运行期出口（vb6_VarMulV 等）。
            std::string result = "vb6_VariantNull()";
            for (int i = (int)node.positional.size() - 1; i >= 1; i--) {
                emitExpr(*node.positional[i]);
                std::string brBox = wrapVariantValue(node.positional[i].get(), lastExpr_);
                result = "((" + idx + ")==" + std::to_string(i) + " ? (" + brBox + ") : (" + result + "))";
            }
            lastExpr_ = result;
            return;
        }
        if (csLower == "switch" && node.positional.size() >= 2 && node.positional.size() % 2 == 0) {
            // C30-10 第五十五刀: 同 Choose —— 一律变体三目，无匹配交 Null（S15 读数）。
            std::string result = "vb6_VariantNull()";
            for (int i = (int)node.positional.size() - 2; i >= 0; i -= 2) {
                emitExpr(*node.positional[i]);
                std::string cond = "((" + lastExpr_ + ")!=0)";
                emitExpr(*node.positional[i + 1]);
                std::string brBox = wrapVariantValue(node.positional[i + 1].get(), lastExpr_);
                result = "(" + cond + " ? (" + brBox + ") : (" + result + "))";
            }
            lastExpr_ = result;
            return;
        }
    }

        // P21-B: Array(arglist) special handling - creates a Variant SafeArray
    // Array(1, "hello", 3.14) → vb6_ArrayCreate(3) + vb6_ArraySetLong/SetBSTR/SetDouble
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr) {
        auto& arrIdent = static_cast<IdentifierExpr&>(*node.callee);
        std::string arrLower = arrIdent.name;
        std::transform(arrLower.begin(), arrLower.end(), arrLower.begin(), ::tolower);
        if (arrLower == "array" && node.positional.size() >= 0) {
            int count = (int)node.positional.size();
            std::string arrVar = "_arr_" + std::to_string(tempCounter_++);
            if (count > 0) {
                c_.emitLine("vb6_SafeArray1D* " + arrVar + " = vb6_ArrayCreate(" + std::to_string(count) + ");");
                for (int i = 0; i < count; i++) {
                    emitExpr(*node.positional[i]);
                    std::string argExpr = std::move(lastExpr_);
                    // 账 #611 第348刀: Array() 元素档保真 —— 这一格原本「只认
                    // Long/Double/BSTR 三档, 其余一律 SetLong」:
                    //   Array(True)       → SetLong(-1)     ⇒ VT_I4, 丢了 vbBoolean(11)
                    //   Array(Null/Empty) → SetLong(0)      ⇒ VT_I4, 丢了 vbNull(1)/vbEmpty(0)
                    //   Array(Nothing)    → SetLong(NULL)   ⇒ 指针塞 int32 形参 (x64 截断)
                    //   Array(Array(..))  → SetLong(_arr_N) ⇒ 同上, 且整枚嵌套数组丢失
                    //   Array(#date#) / Array(1.5!)        ⇒ 日期/单精度档被压成 I4/R8
                    // 现成出口 = vb6_ArraySetVariant (vb6rtl_date.c, 逐枚 VariantCopy)
                    // + vb6_Variant* 工厂。只接「现有三档明确兜不住」的那几格,
                    // 其余分支逐字不动 ⇒ 既有语料发码零变化 (全语料暴露面实测 0 处)。
                    // Currency/Decimal 没有对应 VARIANT 工厂, 不在这刀 (另格)。
                    std::string variantSetter;
                    if (node.positional[i]->kind == ASTNodeKind::LiteralExpr) {
                        auto& litSp = static_cast<LiteralExpr&>(*node.positional[i]);
                        switch (litSp.literalKind) {
                            case LiteralKind::Boolean:
                                variantSetter = "vb6_VariantBool(" + argExpr + ")";
                                break;
                            case LiteralKind::Null:
                            case LiteralKind::Empty:
                                variantSetter = argExpr;  // emitExpr 已交整枚 vb6_VARIANT
                                break;
                            case LiteralKind::Nothing:
                                // 第六十刀: 原来给 vb6_VariantFromValue(NULL), 注释假设 "_Generic
                                // default ⇒ vb6_VariantObject(NULL)" —— 实测没落那一支，元素成了非对象档。
                                // 真 VB6 的 Array(Nothing)(0) 是 VarType 9 / IsObject=True。
                                // 走对象专属出口，免得 VariantCopy 多留一份引用。
                                c_.emitLine("vb6_ArraySetObject(" + arrVar + ", " + std::to_string(i) + ", NULL);");
                                continue;
                            case LiteralKind::Date:
                                variantSetter = "vb6_VariantDate(" + argExpr + ")";
                                break;
                            case LiteralKind::Single:
                                // float 文本 ⇒ _Generic float: ⇒ vb6_VariantSingle (VT_R4)
                                variantSetter = "vb6_VariantFromValue(" + argExpr + ")";
                                break;
                            default: break;
                        }
                    } else if (node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr
                               && argExpr.compare(0, 5, "_arr_") == 0) {
                        auto& nestedSp = static_cast<IndexOrCallExpr&>(*node.positional[i]);
                        if (nestedSp.callee && nestedSp.callee->kind == ASTNodeKind::IdentifierExpr) {
                            std::string nestedName = static_cast<IdentifierExpr&>(*nestedSp.callee).name;
                            std::transform(nestedName.begin(), nestedName.end(), nestedName.begin(), ::tolower);
                            // 1D 描述符 ⇒ _Generic struct vb6_SafeArray1D*: ⇒ vb6_VariantArray
                            if (nestedName == "array")
                                variantSetter = "vb6_VariantFromValue(" + argExpr + ")";
                        }
                    }
                    // 实参是不是「整只 Variant」（Variant 变量 / Variant 数组元素 /
                    // Variant 函数返回值）。这条问句要放在出口之前 —— 第三十七刀就是
                    // 因为它原来排在下游，只能用 VariantToLong/ToString 收敛掉子类型。
                    bool argIsVariant = isVariantSlot(argExpr, nullptr);
                    if (!argIsVariant && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                        auto& idArg = static_cast<IdentifierExpr&>(*node.positional[i]);
                        std::string argLower = idArg.name;
                        std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                        if (knownVariantVars_.count(argLower)) argIsVariant = true;
                    }
                    // C30-10 第三十六刀: Integer 档元素保真 —— VB6 的 `Array(1)(0)` 是
                    // Variant/Integer (VarType 2 / TypeName "Integer"), 而下面的
                    // `isLongArg ⇒ vb6_ArraySetLong` 把它写成 VT_I4 (VarType 3)。
                    // 判据不在本处: 只问装箱权威 isNarrowIntExpr (小字面量 / `&H`≤0xFFFF /
                    // `3%` / `As Integer` 变量 / Integer 档用户 Const 与内建那一族)。
                    // 箱子与 wrapVariantValue 的 `case Long` 同一个 (vb6_VariantInt),
                    // 而且**不新开出口**: 只填 variantSetter, 由上面那条唯一的
                    // ArraySetVariant 发射行带出去 —— 静态哨兵 R2
                    // (scripts/check_array_literal_variants.ps1) 按正则数出口, 要求恰好 1 处。
                    if (variantSetter.empty() && isNarrowIntExpr(node.positional[i].get()))
                        variantSetter = "vb6_VariantInt((int16_t)(" + argExpr + "))";
                    // C30-10 第三十七刀: 实参本身就是**整只 Variant** ⇒ VB6 的 Array()
                    // 元素保留运行时子类型（VariantCopy），不收敛到任何一档。这一格原来
                    // 一律 `VariantToLong`/`VariantToString`（靠一个 looksLikeBSTR 猜），
                    // 实测两个后果：`Dim vs As Variant: vs = "x": Array(vs)` 连**值**都没了
                    // （答 VT_I4/0），`Array(vi)`（Variant 里装 Integer）答 3。
                    // 出口仍复用同一条 ArraySetVariant：它按值收 vb6_VARIANT、内部 VariantCopy
                    // ⇒ 子类型与 BSTR 引用计数都对。
                    // oracle（cscript，W7.vbs）：Integer 2 / String 8 / Double 5 / Long 3。
                    if (variantSetter.empty() && argIsVariant) variantSetter = argExpr;
                    // C30-11 第六十刀: 认得出档的实参一律走 Variant 出口，不落进下面"默认 Long"。
                    // 读数（.temp/arr/oracle_arr2.vbs）：CByte→17 / CDate→7 / CCur→6 / CSng→4；
                    // 改动前这四档分别写成 Long(3)/BSTR(8, 并因实参里含 L"..." 而 C2440)/Long/Long。
                    // 对象档：Array(<对象>) 在 VB6 里存**引用**（VarType 9, IsObject=True），
                    // 旧路径 ArraySetLong 把 IDispatch* 当整数存 —— Array(obj) 于是答 TypeName=Long，
                    // Join(Array(obj)) 也走不到 450 那条（对象元素判定）。
                    // Nothing 字面量的 argExpr 不是指针（旧写法先造了一枚空 Variant），单列一格。
                    if (variantSetter.empty()) {
                        bool isNothingLit = false;
                        if (node.positional[i]->kind == ASTNodeKind::LiteralExpr) {
                            isNothingLit = (static_cast<LiteralExpr&>(*node.positional[i]).literalKind == LiteralKind::Nothing);
                        }
                        // 对象变量：inferExprType 对局部 `As Object` 答不出来（它只看 symTab_，
                        // 局部变量在那里不可达），得问 knownObjectVars_ —— 那是 Set/成员调用
                        // 共用的同一张表。
                        bool isObjVar = false;
                        if (!isNothingLit && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                            std::string ol = static_cast<IdentifierExpr&>(*node.positional[i]).name;
                            std::transform(ol.begin(), ol.end(), ol.begin(), ::tolower);
                            isObjVar = (knownObjectVars_.count(ol) != 0);
                        }
                        if (isNothingLit || isObjVar) {
                            c_.emitLine("vb6_ArraySetObject(" + arrVar + ", " + std::to_string(i) + ", "
                                        + (isNothingLit ? std::string("NULL") : "(void*)(" + argExpr + ")") + ");");
                            continue;
                        } else {
                            Vb6Type elemVt = inferExprType(*node.positional[i]);
                            if (elemVt == Vb6Type::Object || elemVt == Vb6Type::DataObject) {
                                c_.emitLine("vb6_ArraySetObject(" + arrVar + ", " + std::to_string(i) + ", (void*)(" + argExpr + "));");
                                continue;
                            }
                            else if (elemVt == Vb6Type::Byte)
                                variantSetter = "vb6_VariantByte((uint8_t)(" + argExpr + "))";
                            else if (elemVt == Vb6Type::Date)
                                variantSetter = "vb6_VariantDate(" + argExpr + ")";
                            else if (elemVt == Vb6Type::Currency)
                                variantSetter = "vb6_VariantCur(" + argExpr + ")";
                            else if (elemVt == Vb6Type::Single)
                                variantSetter = "vb6_VariantSingle((float)(" + argExpr + "))";
                        }
                    }
                    if (!variantSetter.empty()) {
                        c_.emitLine("vb6_ArraySetVariant(" + arrVar + ", " + std::to_string(i) + ", " + variantSetter + ");");
                        continue;
                    }
                    // Detect argument type for proper setter selection
                    bool isLongArg = false;
                    bool isDoubleArg = false;
                    if (node.positional[i]->kind == ASTNodeKind::LiteralExpr) {
                        auto& lit = static_cast<LiteralExpr&>(*node.positional[i]);
                        if (lit.literalKind == LiteralKind::Integer) isLongArg = true;
                        else if (lit.literalKind == LiteralKind::Double) isDoubleArg = true;
                    }
                    // Fix 038b-3: 剩下的具体档（BSTR 变量的名字判定）
                    bool argIsBstr = false;
                    if (node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                        auto& idArg = static_cast<IdentifierExpr&>(*node.positional[i]);
                        std::string argLower = idArg.name;
                        std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                        if (knownBstrVars_.count(argLower)) argIsBstr = true;
                    }
                    if (isLongArg) {
                        c_.emitLine("vb6_ArraySetLong(" + arrVar + ", " + std::to_string(i) + ", " + argExpr + ");");
                    } else if (isDoubleArg) {
                        c_.emitLine("vb6_ArraySetDouble(" + arrVar + ", " + std::to_string(i) + ", " + argExpr + ");");
                    } else if (argIsBstr) {
                        c_.emitLine("vb6_ArraySetBSTR(" + arrVar + ", " + std::to_string(i) + ", " + argExpr + ");");
                    } else {
                        bool looksLikeBSTR = (argExpr.find("vb6_BSTR") != std::string::npos ||
                                              argExpr.find("L\"") != std::string::npos);
                        // Fix 081i: 也用 inferExprType 检测, 避免内置函数返回 BSTR
                        // (如 vb6_ErrSource/vb6_ErrDescription) 被误判为 Long
                        if (!looksLikeBSTR) {
                            Vb6Type argVt = inferExprType(*node.positional[i]);
                            if (argVt == Vb6Type::String) looksLikeBSTR = true;
                        }
                        if (looksLikeBSTR) {
                            c_.emitLine("vb6_ArraySetBSTR(" + arrVar + ", " + std::to_string(i) + ", " + argExpr + ");");
                        } else {
                            // Default: treat as Long (covers variable references etc.)
                            c_.emitLine("vb6_ArraySetLong(" + arrVar + ", " + std::to_string(i) + ", " + argExpr + ");");
                        }
                    }
                }
            } else {
                c_.emitLine("vb6_SafeArray1D* " + arrVar + " = vb6_ArrayCreate(0);");
            }
            lastExpr_ = arrVar;
            return;
        }
    }

    // 函数调用路径 (原有逻辑)
    // P20-36: IsMissing(arg) -> (!_has_arg) for Optional params
    // Must intercept BEFORE callee mapping to vb6_IsMissing
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty()) {
        auto& ismIdent = static_cast<IdentifierExpr&>(*node.callee);
        std::string ismLower = ismIdent.name;
        std::transform(ismLower.begin(), ismLower.end(), ismLower.begin(), ::tolower);
        if (ismLower == "ismissing" && node.positional.size() == 1) {
            auto& arg = node.positional[0];
            if (arg->kind == ASTNodeKind::IdentifierExpr) {
                std::string argName = static_cast<IdentifierExpr&>(*arg).name;
                std::string argLower = argName;
                std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                if (currentProc_) {
                    for (auto& p : currentProc_->P().params) {
                        std::string pLower = p.name;
                        std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);
                        if (pLower == argLower && p.isOptional && !p.isParamArray) {
                            // 账 #257 第二十层: 必须交 **VB6 布尔 (-1/0)**, 不能交 C 布尔 (0/1)。
                            // VB6 的 `Not` 在 cgen_expr.cpp 发成 `(~(int32_t)(<操作数>))` —— 按位
                            // 取反只有在操作数是 -1/0 时才等于逻辑非: ~0=-1 (True), ~(-1)=0 (False)。
                            // 交 0/1 时 ~0=-1 与 ~1=-2 **都非零** ⇒ `Not IsMissing(x)` 恒真。
                            // 实测 ComCtlsDemo TvwNodes.Add: `If Not IsMissing(Relative) Then` 在
                            // Relative 省略 (`TreeView1.Nodes.Add , , , "1", 1`) 时也成立, 于是走进
                            // `Select Case VarType(Relative)` 对 vbEmpty 落 Case Else ⇒ Err.Raise 13。
                            // 直接写 `If IsMissing(x)` 那一形不受影响 (0 与 -1 都按假/真成立)。
                            lastExpr_ = "(-(!_has_" + cIdent(p.name) + "))";
                            return;
                        }
                        // Fix 091k: ParamArray 整体 — RTL vb6_IsMissing(SAFEARRAY*)
                        // 语义为"未传任何实参" (psa == NULL).
                        if (pLower == argLower && p.isParamArray) {
                            lastExpr_ = "vb6_IsMissing(" + cIdent(p.name) + ")";
                            return;
                        }
                    }
                }
                // Not an Optional param - IsMissing returns False (0)
                lastExpr_ = "(0)";
                return;
            }
            // Fix 091k: 实参是复合表达式 (数组元素 / ParamArray 元素 / 函数结果).
            // VB6 IsMissing 仅对 Optional Variant 形参可能为 True, 其余恒 False;
            // 而 RTL vb6_IsMissing 形参是 SAFEARRAY* (ParamArray 专用), 直接透传
            // Variant 值会 C2440 (cToolsArray: IsMissing(Vars(i)), IsMissing(OutVars(i))).
            lastExpr_ = "(0)";
            return;
        }
    }

    // §11.279 (第二百九十七刀): Abs / Int / Fix / Sgn / Hex / Oct / LenB(静态 Object) ——
    // 真机 P330 十三格：Nothing ⇒ **91**、活对象 ⇒ **450**，值交回空档
    // （Abs/Int/Fix/Sgn/LenB 答 0，Hex/Oct 答**空串**）。旧形把 void* 当
    // double/long/BSTR 用：Abs/Int/Fix 是 C2440（无法从 void* 转为 double），
    // LenB 是 C2036（void 大小未知）—— 本机实测 K330 就是这两串红。
    //
    // ⚠ 这一块必须排在 `if (lenLower == "len")` 那层**外面**（它管的不止 Len）。
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr
        && node.named.empty() && node.positional.size() == 1 && node.positional[0]) {
        auto& ni279 = static_cast<IdentifierExpr&>(*node.callee);
        std::string fn279 = ni279.name;
        std::transform(fn279.begin(), fn279.end(), fn279.begin(), ::tolower);
        const char* st279 = (fn279 == "abs" || fn279 == "int" || fn279 == "fix")
                                ? "vb6_ObjectScalarDouble((void*)("
                            : (fn279 == "sgn" || fn279 == "lenb")
                                ? "vb6_ObjectScalarLong((void*)("
                            : (fn279 == "hex" || fn279 == "oct")
                                ? "vb6_ObjectScalarStr((void*)("
                                : nullptr;
        if (st279 && isObjectValueSlot(node.positional[0].get())) {
            emitExpr(*node.positional[0]);
            // 账 §56.57: 控件默认成员在**读口**已经折成标量
            // （`vb6_ComGetDoubleProp(hwnd, L"Value")`）。此时整枚实参不是对象，
            // 再套 `(void*)` 就是 double→void* 的 C2440，外层调用还会被 MSVC
            // 级联成 C2198（PhotoDemon dialog_ExportJP2.c:730 `Abs(sltQuality)`）。
            // 数值三枚按普通内建收口；其余（Sgn/LenB/Hex/Oct）保持原路。
            if (isScalarComReadText(lastExpr_)
                && (fn279 == "abs" || fn279 == "int" || fn279 == "fix")) {
                lastExpr_ = (fn279 == "abs" ? "vb6_Abs("
                            : fn279 == "int" ? "vb6_Int(" : "vb6_Fix(")
                          + lastExpr_ + ")";
                return;
            }
            lastExpr_ = std::string(st279) + lastExpr_ + "))";
            return;
        }
    }

    // Fix 038: Len(udt) → sizeof(udt) — VB6 Len on UDT returns size in bytes.
    // vb6_Len is declared as int32_t vb6_Len(BSTR), so passing a UDT causes C2440.
    // Must intercept BEFORE callee mapping to vb6_Len.
    if (node.callee && node.callee->kind == ASTNodeKind::IdentifierExpr && node.named.empty()) {
        auto& lenIdent = static_cast<IdentifierExpr&>(*node.callee);
        std::string lenLower = lenIdent.name;
        std::transform(lenLower.begin(), lenLower.end(), lenLower.begin(), ::tolower);
        if (lenLower == "len" && node.positional.size() == 1) {
            // 账 #118 ①: **定长串的 Len 恒为声明长度 N**, 与当前装着几个字符无关
            // (`Dim a As String * 5: a = "ab"` 在真 VB6 里 Len(a) = 5)。
            // 此前落通用 vb6_Len 路 ⇒ SysStringLen 给的是**值的长度** (2)。
            // 这一条必须排在下面所有 sizeof 兜底**之前**: 模块级定长串不进
            // knownBstrVars_ (那张表每过程入口 clear), 会被"兜底桶"当数值发成
            // sizeof(指针) —— x64 读 8 (LEN-DECL 实测), 而定长串要给的就是 N。
            {
                const std::string fsLen118 = fixedStrLenOfExpr(*node.positional[0]);
                if (!fsLen118.empty()) {
                    lastExpr_ = "((int32_t)(" + fsLen118 + "))";
                    return;
                }
            }
            // §11.277 (第二百九十五刀): Len(静态 Object) —— 真机 P326 G06/G07：Nothing ⇒ 91、
            // 活对象 ⇒ 450，长度交回 0。旧形把对象指针当 BSTR 读长度（1207963776 那种垃圾）。
            // 判据与转换函数那一站同一句：按名表认 Object（inferExprType 对静态 Object 变量
            // 答的不是 Object，所以这里不能问类型）。
            if (isObjectValueSlot(node.positional[0].get())) {
                emitExpr(*node.positional[0]);
                lastExpr_ = "vb6_ObjectScalarLen((void*)(" + lastExpr_ + "))";
                return;
            }
            // VB6 口径 (真 VB6 实测): Len 的实参不是 String 就必须**能落到变量上** ——
            // 非 String 的 Len 取的是"存储宽度", 字面量没有存储宽度可言, 真 VB6 直接
            // 编译错误 "Variable required - can't assign to this expression"
            // (Len(1234) / Len(234.5) 均报错; Len("1234")=4 合法)。
            // 此前 C3 静默把它字符串化再数字符 (Len(1234)=4 纯属巧合, Len(234.5)=5)。
            if (node.positional[0]->kind == ASTNodeKind::LiteralExpr) {
                auto& lit44 = static_cast<LiteralExpr&>(*node.positional[0]);
                // §11.259 (第二百七十七刀): `Null` 不是「数值/日期字面量」——
                // 真机 `n = Len(Null)` 是 **Null / Err 0**（P292 F1；Len 收到 Variant 按 String
                // 看的那条口径，见 vb6_LenV）。以前这一行把它当「没有存储宽度的字面量」
                // 硬报 VB4001 ⇒ 合法语句编译不过。
                if (lit44.literalKind != LiteralKind::String
                    && lit44.literalKind != LiteralKind::Null) {
                    // 复用既有的 CodeGenUnsupportedFeature (4001): 不新增诊断号位。
                    diag_.error(DiagnosticID::CodeGenUnsupportedFeature, node.positional[0]->loc,
                        "Len argument must be a variable or a String expression; "
                        "a numeric/date literal has no storage width");
                    lastExpr_ = "(0)";
                    return;
                }
            }
            std::string udtCType = inferUdtTypeOfExpr(*node.positional[0]);
            if (!udtCType.empty()) {
                // 第九十六刀: 有声明布局就按真机口径折（Len = Σ成员 Len；真机 A7/A9 = 5/9），
                // 折叠时**不发实参**（避开副作用）。认不出的 UDT 仍走下面的 sizeof。
                int64_t lLen96 = 0, lLenB96 = 0;
                if (udtLayoutSum(udtCType, lLen96, lLenB96)) {
                    lastExpr_ = "((int32_t)" + std::to_string(lLen96) + ")";
                    return;
                }
                emitExpr(*node.positional[0]);
                lastExpr_ = "((int32_t)sizeof(" + lastExpr_ + "))";
                return;
            }
            // Task #44 探针发现: Len(数值) = **该类型的存储宽度** (Long→4, Integer→2, ...),
            // 不是"十进制位数"。此前落进 vb6_Len(BSTR) 通用路径 → 实参先被 vb6_CStrLong
            // 转成字符串再数字符, `Len(h)` (h=33489972) 打出 8, VB6 语义是 4。
            // 与 Fix 125 (LenB 数值→sizeof) / Fix 038 (Len UDT→sizeof) 同族, 在实参
            // 字符串化之前拦截。Variant/字符串实参不在此列 (走原路径)。
            // VB6 口径 (用户拿真 VB6 实测, 2026-09-27): 非 String 的 Len **必须吃变量**
            // —— 它要的是"存储宽度", 数值字面量/表达式在真 VB6 里直接编译错误
            // "变量要求 - 不能赋值到该表达式" (Len(1234) 报错; Len("1234")=4 合法,
            // 因为 String 走的是字符数那条语义)。
            // 所以下面两条只对**变量形态** (标识符 / 成员访问) 生效。
            // 复合表达式 (Len(a+1) / Len(Foo())) 落回原 vb6_Len 路径 —— 与本次改动前
            // 逐字相同, 零回归。真 VB6 对这些也报错, 但"函数调用返回数值"与"数组元素"
            // 在 AST 层不易区分 (Len(mCustomColors(0)) 是合法的), 误报会打断编译,
            // 故只把**字面量**这一 unambiguous 的形状做成硬报错 (见上, 3043)。
            const bool lenArgIsVar44 =
                node.positional[0]->kind == ASTNodeKind::IdentifierExpr
                || node.positional[0]->kind == ASTNodeKind::MemberAccessExpr;
            Vb6Type tLen44 = inferExprType(*node.positional[0]);
            // Task #44 (SSTabEx "..."): 数组元素下标访问 (Len(mCustomColors(0)))
            // 同样是"变量形态" —— VB6 语义 Len(数组元素) = **元素类型的存储宽度**
            // (Long → 4)。此前 IndexOrCallExpr 被排除在 lenArgIsVar44 之外, 落回
            // vb6_Len 通用路径: 实参先被 vb6_CStrLong 字符串化再**数字符** →
            // 元素值 0 打出 "0" → Len=1。真实场景: cDlg.ShowColor 的
            // lCustomColorSize = Len(mCustomColors(0))*16 → GlobalAlloc(16),
            // 而 ChooseColorA 按 16 个 Long 写 64 字节 → 堆越界 48 字节 →
            // 0xC000041D (SSTabEx "..." 按钮一点即退, 实测)。
            // 判"下标访问的是数组"而非函数调用, 双查口径同 For Each 源判定
            // (cgen_control.cpp): knownArrays_ 命中, 或符号表 Variable+isArray。
            // 普通函数调用 Len(Foo()) 两者皆不满足 → 维持落回原路径的既有口径。
            Vb6Type tArrElem44 = Vb6Type::Unknown;
            if (node.positional[0]->kind == ASTNodeKind::IndexOrCallExpr) {
                auto& call44 = static_cast<IndexOrCallExpr&>(*node.positional[0]);
                if (call44.callee && call44.callee->kind == ASTNodeKind::IdentifierExpr) {
                    std::string arrName44 = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*call44.callee).name);
                    if (knownArrays_.count(arrName44)) {
                        tArrElem44 = arrayElemTypes_[arrName44];
                    } else {
                        Symbol* sym44 = symTab_.lookup(arrName44);
                        if (!sym44) sym44 = symTab_.lookupModule(arrName44);
                        if (sym44 && sym44->kind == SymbolKind::Variable && sym44->isArray) {
                            // 数组符号的 type 带 Array 位 (mapType 依它生成
                            // SafeArray), 元素类型 = 去 Array 位的基础类型
                            // (口径同 cgen_base_type.cpp mapType)。
                            tArrElem44 = static_cast<Vb6Type>(
                                static_cast<uint16_t>(sym44->type)
                                & ~static_cast<uint16_t>(Vb6Type::Array));
                        }
                    }
                }
            }
            const bool lenArrElemIsNumeric44 =
                tArrElem44 == Vb6Type::Byte     || tArrElem44 == Vb6Type::Boolean ||
                tArrElem44 == Vb6Type::Integer  || tArrElem44 == Vb6Type::Long ||
                tArrElem44 == Vb6Type::LongPtr  || tArrElem44 == Vb6Type::LongLong ||
                tArrElem44 == Vb6Type::Single   || tArrElem44 == Vb6Type::Double ||
                tArrElem44 == Vb6Type::Currency || tArrElem44 == Vb6Type::Date;
            if (lenArrElemIsNumeric44) {
                emitExpr(*node.positional[0]);
                // 数组元素表达式 (VB6_SA_AT 展开成 ((T*)data)[i-lBound] 或
                // Byte 数组的指针下标) 已是左值形态, sizeof 取其 C 存储宽度 ——
                // 与标量分支同口径; sizeof 不求值, 下标副作用不被重复执行。
                // 第八十刀 (§B228): 档位收成 **int16_t** —— 真机 `Len(<数值变量>)` 是编译期
                // 常量, VB6 把能装下的常量定为 **Integer**（探针 D1/D2：TypeName = Integer，
                // 字符串那一档才是 Long）。C 侧 int16_t 让装箱的 _Generic 落到 VT_I2。
                lastExpr_ = "((int16_t)sizeof(" + lastExpr_ + "))";
                return;
            }
            // 只拦**标量数值**; String / Variant / Object / 未知一律走原 vb6_Len 路径。
            const bool lenIsNumeric44 =
                lenArgIsVar44 && (
                tLen44 == Vb6Type::Byte     || tLen44 == Vb6Type::Boolean ||
                tLen44 == Vb6Type::Integer  || tLen44 == Vb6Type::Long ||
                tLen44 == Vb6Type::LongPtr  || tLen44 == Vb6Type::LongLong ||
                tLen44 == Vb6Type::Single   || tLen44 == Vb6Type::Double ||
                tLen44 == Vb6Type::Currency || tLen44 == Vb6Type::Date);
            if (lenIsNumeric44) {
                emitExpr(*node.positional[0]);
                // 用 sizeof(实参) 而**不是**按 Vb6Type 查字节数表:
                //   knownLongVars_ 把 Integer/Long/Byte 并进同一个登记桶 (C 型分别是
                //   int16_t/int32_t/uint8_t 但登记串同), inferExprType 对 `Dim i As
                //   Integer` 也返回 Long → 查表会把 Len(i) 判成 4 (VB6 是 2)。
                //   sizeof 直接取 C 侧真实存储宽度, 与 VB6 "Len(数值)=存储字节数" 同义。
                // 顺带修掉既有崩溃: `Dim b As Byte` 不落任何登记桶 → 此前漏拦 →
                //   vb6_Len(uint8_t) 把 200 当 BSTR 指针解引用 → 0xC0000005 (LEN-BYTE 实测)。
                // sizeof 不求值其操作数, 故 Len(Foo()) 不会重复调用 (VB6 会求值一次;
                // 数值实参求值无可观测副作用的场景占绝大多数, 这里取不崩优先)。
                // 第八十刀 (§B228): 同数组元素那一支，档收成 int16_t（真机答 Integer）。
                lastExpr_ = "((int16_t)sizeof(" + lastExpr_ + "))";
                return;
            }
            // Byte / Currency / LongLong / 枚举 之类**不落任何登记桶**
            // (cgen_localdecl.cpp:160-186 只登记 BSTR / int32_t|int16_t|VBABOOL /
            // intptr_t / ComIface / vb6_VARIANT), inferExprType 对它们返回 Unknown,
            // 上面拦不住 → `Dim b As Byte: b = 200: Len(b)` 生成 vb6_Len(uint8_t),
            // 把 200 当 BSTR 指针解引用 → 0xC0000005 (LEN-BYTE 实测, 既有 bug)。
            // 对"确认不是字符串/Variant/对象"的裸标识符兜底 sizeof。
            // 2026-09-28 订正：上面那句"字符串侧 knownBstrVars_ 在声明处必登记"**只对局部成立** ——
            // 那张表在每过程入口 clear (cgen_decl_func.cpp:43 / cgen_decl_proc.cpp:51)，
            // 模块级 `Dim gS As String` 压根不进表 ⇒ 兜底桶把模块级 String 也吞了，
            // `Len(gS)` 发成 (int32_t)sizeof(gS) = 指针宽度（x64 读 8、x86 读 4，实测）。
            // 改判两把尺，都不动数值那一半的既有口径：
            //   · knownFixedStringLen_ —— 定长串在**模块级声明处也登记**(cgen_decl_var.cpp:199)，
            //     它的 C 型不是 BSTR，Len 要的就是存储宽度，继续走 sizeof；
            //   · tLen44 == String —— 符号表认得的字符串（模块级变量、vbCrLf 这类常量）走
            //     通用 vb6_Len 路，那才是字符数。
            if (node.positional[0]->kind == ASTNodeKind::IdentifierExpr) {
                std::string low44 = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*node.positional[0]).name);
                if (!knownBstrVars_.count(low44) && !knownVariantVars_.count(low44)
                    && !knownObjectVars_.count(low44)
                    && !knownFixedStringLen_.count(low44)
                    && tLen44 != Vb6Type::String) {
                    emitExpr(*node.positional[0]);
                    // 第八十刀 (§B228): 这一支同样收成 int16_t（Byte/Currency/枚举 都是
                    // “编译期常量”那一档，真机 TypeName 答 Integer）。
                    lastExpr_ = "((int16_t)sizeof(" + lastExpr_ + "))";
                    return;
                }
            }
        }
    }
