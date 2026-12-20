// cgen_expr_call_conv_varargs_lenb.inc - visit(IndexOrCallExpr&) 函数体片段：CallByName 变参打包 + LenB 类型分派（UDT / UDT 数组元素 / 数值）
// 由 src/backend/detail/expr/cgen_expr_call_pad_conv.inc 拆出（2026-09-19），
// 在函数体内被 #include，非独立编译单元。内容 = 拆分前该文件第 354~436 行，逐行未改。

    // Fix 040d: CallByName variadic args packing
    // C signature: vb6_CallByName(void* obj, const wchar_t* procName, int32_t callType,
    //                              void* args, int32_t argc)
    // First 3 VB6 args map to obj/procName/callType. Extra args (4+) are method
    // arguments, packed into (void*[]){vb6_ComPackValue(arg), ...} with argc.
    if (callee == "vb6_CallByName" && args.size() >= 3) {
        if (args.size() == 3) {
            // No extra method args: pass NULL, 0
            argList = args[0] + ", " + args[1] + ", " + args[2] + ", NULL, 0";
        } else {
            // Pack extra args [3..] into void*[] array using vb6_ComPackValue
            std::string argsArray = "(void*[]){";
            for (size_t i = 3; i < args.size(); i++) {
                if (i > 3) argsArray += ", ";
                // B5: 第 4 个起是方法实参; 带型本工程类实例变量按**借用型**打包
                // (packArgValue 的 B5 格), 其余仍是 ComPackValue 原路.
                argsArray += (i < node.positional.size())
                    ? packArgValue("vb6_ComPackValue", args[i], node.positional[i].get())
                    : ("vb6_ComPackValue(" + args[i] + ")");
            }
            argsArray += "}";
            int32_t extraArgc = (int32_t)args.size() - 3;
            argList = args[0] + ", " + args[1] + ", " + args[2] + ", "
                    + argsArray + ", " + std::to_string(extraArgc);
        }
    }
    // b828: LenB(StrConv(s, vbFromUnicode)) 的 VB6 语义是原始 ANSI 字节数
    // (含 DBCS 尾字节，可能是奇数)。C3 的 StrConv 返回 BSTR，按 UTF-16 单元计长，
    // 奇数 ANSI 字节会被向下取整到 2N；若调用方把它当 DrawTextA 的 nCount，
    // 末尾半个 DBCS 字会被截断并渲染成缺字方框（SnowCalcButton 按钮 caption）。
    // 对纯字符串源直接改走 vb6_BSTR_ToANSILen(原串)，返回真实 GBK 字节数。
    if (callee == "vb6_LenB" && node.positional.size() == 1) {
        ASTNode* lenArg = node.positional[0].get();
        if (lenArg && lenArg->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& inner = static_cast<IndexOrCallExpr&>(*lenArg);
            IdentifierExpr* innerId = (inner.callee && inner.callee->kind == ASTNodeKind::IdentifierExpr)
                ? static_cast<IdentifierExpr*>(inner.callee.get()) : nullptr;
            if (innerId && Symbol::toLower(innerId->name) == "strconv"
                && inner.positional.size() >= 2) {
                int64_t convMode = 0;
                if (tryEvalConstInt(inner.positional[1].get(), convMode)
                    && (convMode & 0xC0) == 0x80) {
                    std::function<bool(const ASTNode*)> isPureSrc = [&](const ASTNode* e) -> bool {
                        if (!e) return false;
                        if (e->kind == ASTNodeKind::IdentifierExpr) return true;
                        if (e->kind == ASTNodeKind::MemberAccessExpr)
                            return isPureSrc(static_cast<const MemberAccessExpr*>(e)->object.get());
                        return false;
                    };
                    Expr* src = inner.positional[0].get();
                    if (isPureSrc(src)) {
                        emitExpr(*src);
                        lastExpr_ = "vb6_BSTR_ToANSILen(" + lastExpr_ + ")";
                        return;
                    }
                }
            }
        }
    }
    // Fix 065: LenB(UDT) — MSVC _Generic 对自定义结构体类型匹配有问题,
    // 直接生成 sizeof(vb6_type_XXX) 而不经 vb6_LenB _Generic 宏
    if (callee == "vb6_LenB" && args.size() == 1) {
        // 检查参数是否是已知 UDT 变量
        std::string argLower = args[0];
        // 去除可能的 With 前缀: _vb6_with_N. → 提取变量名
        // 去除 me-> 前缀
        if (argLower.substr(0, 4) == "me->") argLower = argLower.substr(4);
        std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
        auto udtIt = knownUdtVars_.find(argLower);
        if (udtIt != knownUdtVars_.end()) {
            // C30-11 第九十六刀: LenB(<整枚 UDT>) **刻意不折**，保留 sizeof。
            //
            // 真机读数 A8/A10 是 10/16（定长串按 UTF-16、2N），而 C3 的 UDT 定长串是按
            // **ANSI 内联** 存的（cgen_decl 那支 `char f[N]`，与 SHFILEINFO 那个真机 "Len = 352"
            // 同一条 ABI 选择）。真机里 UDT 实打实就是 2N 字节，报 692 是安全；C3 里它只有 N 字节，
            // 报 2N 会让 `cbSize = LenB(u)` 这类 Idiom 越过自己的对象底（语法钉 tests/test_declare_shadows_builtin
            // 就是这一形：GetObjectA 的 cbSize）。所以这一格选择「与自己的存储一致」，差异登记在台账。
            lastExpr_ = "(int32_t)sizeof(" + udtIt->second + ")";
            return;
        }
        // Fix 160w: LenB(UDT变量.字段) — arg 是字段链 "pbitmapinfo.bmiheader"
        // (VBFlexGrid.ctl: LenB(pBitmapInfo.BMIHeader)), 基名在 knownUdtVars_ 而
        // 字段名不在 (knownUdtVars_ 只登记变量级). Fix 065 精确全串匹配失败,
        // M22 之后落入 _Generic 宏 → MSVC 对所有分支做转换检查含 struct→BSTR
        // → C2440 "无法从 vb6_type_BITMAPINFOHEADER 转换到 BSTR". 取基名命中
        // 已知 UDT 即按 sizeof(基 UDT) 处理 (LenB 语义 = 该类型栈宽度, 足够).
        {
            size_t dot160w = argLower.find('.');
            if (dot160w != std::string::npos) {
                std::string base160w = argLower.substr(0, dot160w);
                auto itBase160w = knownUdtVars_.find(base160w);
                if (itBase160w != knownUdtVars_.end()) {
                    lastExpr_ = "(int32_t)sizeof(" + itBase160w->second + ")";
                    return;
                }
            }
        }
        // Fix 084h: UDT 数组元素 LenB(VB6_SA_AT(vb6_type_XXX, arr, idx)) →
        // sizeof(vb6_type_XXX)。_Generic 宏无法匹配自定义结构体类型, 且
        // 数组元素类型未知, 直接由类型名生成 sizeof。
        //
        // §45 (C2065 族② `MergedEntry`12 条): 两处收口 ——
        //   ① 只认**整枚元素**: 实参必须是 `VB6_SA_AT(...)` 本身, 不能带 `.字段`。
        //      `LenB(m_hashTable(i).sKey)` 的 sKey 是 BSTR 字段, 语义是**字节长度**,
        //      不是结构体宽度; 以前它也被这一支截走, 而双负号版还被当成数组元素。
        //   ② 类型名必须带 `vb6_type_` 前缀: 以前 substr(19) 把前缀吃掉, 发出
        //      `sizeof(MergedEntry)` ⇒ C2065 (裸 VB 类型名不是 C 标识符)。
        {
            std::string rawArg = args[0];
            std::string rawLower = rawArg;
            std::transform(rawLower.begin(), rawLower.end(), rawLower.begin(), ::tolower);
            const char* saPrefix = "vb6_sa_at(vb6_type_";
            if (rawLower.compare(0, 19, saPrefix) == 0
                && rawArg.find(").") == std::string::npos) {
                size_t comma = rawArg.find(',');
                if (comma != std::string::npos) {
                    std::string typeName = rawArg.substr(10, comma - 10);
                    lastExpr_ = "(int32_t)sizeof(" + typeName + ")";
                    return;
                }
            }
        }
        // 账 §56.59（C2440 桶 C）: LenB(<ByRef UDT 形参>) —— 实参文本带解引用括号
        // `(*dstOutlineMetrics)` / `(*srcRectF1)`，上面的精确名与字段基名匹配都落空，
        // 落入 _Generic 宏后 MSVC 对 struct→BSTR 报 C2440
        // (PhotoDemon Fonts.c 1095 / PDMath.c 639)。用 inferUdtTypeOfExpr 认**整枚** UDT；
        // 标量字段 / 字符串字段它答空，不会抢走 LenB(字符串) 的字节长度语义。
        if (!node.positional.empty()) {
            const std::string udtC125b = inferUdtTypeOfExpr(*node.positional[0]);
            if (udtC125b.rfind("vb6_type_", 0) == 0) {
                lastExpr_ = "(int32_t)sizeof(" + udtC125b + ")";
                return;
            }
        }
        // Fix 125: LenB(数值实参) — vb6_LenB 的 _Generic 宏在 MSVC 下对**所有**
        // 关联分支都做实参→形参的隐式转换检查 (double→BSTR 非法 → C2440, 即使
        // 该分支未被选中; 独立最小复现在 cl /std:c11 下确认). 数值/日期/Currency
        // 实参 (VB6 LenB 语义 = 该类型栈宽度) 必须在生成器侧直接生成 sizeof,
        // 不能落入 _Generic 宏. 例: cZipArchive LenB(uHdr.Ext.CSize) (Currency).
        if (!node.positional.empty()) {
            Vb6Type tLenB125 = inferExprType(*node.positional[0]);
            switch (tLenB125) {
                case Vb6Type::Currency:
                case Vb6Type::Double:
                case Vb6Type::Date:
                    lastExpr_ = "(int32_t)sizeof(double)";
                    return;
                case Vb6Type::Single:
                    lastExpr_ = "(int32_t)sizeof(float)";
                    return;
                case Vb6Type::Long:
                case Vb6Type::Integer:
                case Vb6Type::Boolean:
                case Vb6Type::Error:
                    lastExpr_ = "(int32_t)sizeof(int32_t)";
                    return;
                case Vb6Type::Byte:
                    lastExpr_ = "(int32_t)sizeof(uint8_t)";
                    return;
                default:
                    break;  // BSTR/Variant/UDT/未知 → 走既有路径
            }
        }
    }
