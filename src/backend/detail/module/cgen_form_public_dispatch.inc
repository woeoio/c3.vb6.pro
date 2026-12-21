// cgen_form_public_dispatch.inc - 窗体 Public 成员晚绑定分派表
// 背景：`WithEvents wCalc As frmCalculator` 被当作通用对象发成
// `vb6_ComSetProp(wCalc, L"Style", ...)` / `vb6_ComCall(wCalc, L"pLoadForm", ...)`。
// 宿主模型只认窗体内建标准属性；.Style 被通用的按钮样式分支吞掉、.pLoadForm 落未知。
// 这里为每个窗体生成按名字分派的 Public Property Let/Get / Public Sub/Function / Public 变量
// 的回调，在模块初始化时登记；宿主模型优先询问它。
// 只覆盖数值/布尔/Variant 成员；String 成员暂不接管，避免手抄 BSTR 槽位写入（见 variant_slot_store 静态门）。

    {
        std::string pubFormIdent = cIdent(formName);
        struct PubPropLet { std::string name; std::string type; bool byVal; bool isSet; };
        struct PubPropGet { std::string name; std::string type; };
        struct PubParam { std::string type; bool byVal; bool isOptional; };
        struct PubSub { std::string name; std::vector<PubParam> params; std::string retType; };
        struct PubVar { std::string name; std::string type; };
        std::vector<PubPropLet> pubLets;
        std::vector<PubPropGet> pubGets;
        std::vector<PubSub> pubSubs;
        std::vector<PubVar> pubVars;

        auto simpleTypeName = [](const TypeRefPtr& t) -> std::string {
            if (!t) return "Variant";
            if (t->kind == ASTNodeKind::SimpleTypeRef)
                return static_cast<SimpleTypeRef*>(t.get())->name;
            return "";
        };
        auto lowerStr = [](std::string s) {
            std::transform(s.begin(), s.end(), s.begin(), [](unsigned char c){ return (char)std::tolower(c); });
            return s;
        };
        auto isStringT = [&](const std::string& t) { return lowerStr(t) == "string"; };
        auto isPubScalarT = [&](const std::string& t) {
            std::string l = lowerStr(t);
            return l.empty() || l == "variant" || l == "boolean" || l == "byte"
                || l == "integer" || l == "long" || l == "single"
                || l == "double" || l == "currency" || l == "longptr" || l == "longlong";
        };
        auto pubCheck = [](AccessLevel a) { return a == AccessLevel::Public || a == AccessLevel::Default; };

        if (!module.declarations.empty()) {
            for (const auto& declPtr : module.declarations) {
                Decl* d = declPtr.get();
                if (!d) continue;
                if (d->kind == ASTNodeKind::PropertyDecl) {
                    PropertyDecl* pd = static_cast<PropertyDecl*>(d);
                    if (!pubCheck(pd->access)) continue;
                    if ((pd->propKind == ProcKind::PropertyLet || pd->propKind == ProcKind::PropertySet) && pd->params.size() == 1) {
                        std::string pt = simpleTypeName(pd->params[0]->asType);
                        if (isStringT(pt) || !isPubScalarT(pt) || pd->params[0]->isOptional) continue;
                        pubLets.push_back({ pd->name, pt, pd->params[0]->isByVal, pd->propKind == ProcKind::PropertySet });
                    } else if (pd->propKind == ProcKind::PropertyGet && pd->params.empty()) {
                        std::string rt = simpleTypeName(pd->returnType);
                        if (isStringT(rt) || !isPubScalarT(rt)) continue;
                        pubGets.push_back({ pd->name, rt });
                    }
                } else if (d->kind == ASTNodeKind::SubDecl) {
                    SubDecl* sd = static_cast<SubDecl*>(d);
                    if (!pubCheck(sd->access)) continue;
                    PubSub ps; ps.name = sd->name;
                    bool skip = false;
                    for (const auto& pp : sd->params) {
                        std::string pt = simpleTypeName(pp->asType);
                        if (isStringT(pt) || !isPubScalarT(pt)) { skip = true; break; }
                        ps.params.push_back({ pt, pp->isByVal, pp->isOptional });
                    }
                    if (!skip) pubSubs.push_back(ps);
                } else if (d->kind == ASTNodeKind::FunctionDecl) {
                    FunctionDecl* fd = static_cast<FunctionDecl*>(d);
                    if (!pubCheck(fd->access)) continue;
                    std::string rt = simpleTypeName(fd->returnType);
                    if (isStringT(rt) || !isPubScalarT(rt)) continue;
                    PubSub ps; ps.name = fd->name; ps.retType = rt;
                    bool skip = false;
                    for (const auto& pp : fd->params) {
                        std::string pt = simpleTypeName(pp->asType);
                        if (isStringT(pt) || !isPubScalarT(pt)) { skip = true; break; }
                        ps.params.push_back({ pt, pp->isByVal, pp->isOptional });
                    }
                    if (!skip) pubSubs.push_back(ps);
                } else if (d->kind == ASTNodeKind::VariableDecl) {
                    VariableDecl* vd = static_cast<VariableDecl*>(d);
                    if (!pubCheck(vd->access)) continue;
                    if (!vd->dimensions.empty() || vd->isDynamicArray) continue;
                    std::string vt = simpleTypeName(vd->asType);
                    if (isStringT(vt) || !isPubScalarT(vt)) continue;
                    pubVars.push_back({ vd->name, vt });
                }
            }
        }

        if (!pubLets.empty() || !pubGets.empty() || !pubSubs.empty() || !pubVars.empty()) {
            auto isVariantT = [&](const std::string& t) {
                std::string l = lowerStr(t);
                return l.empty() || l == "variant";
            };
            auto cTempType = [&](const std::string& t) -> std::string {
                std::string l = lowerStr(t);
                if (l == "integer" || l == "boolean") return "int16_t";
                if (l == "single") return "float";
                if (l == "double" || l == "currency") return "double";
                if (l == "longlong") return "int64_t";
                if (l == "longptr") return "intptr_t";
                return "int32_t";
            };
            auto emitNumericFromVariant = [&](const std::string& t, const std::string& variantExpr) -> std::string {
                std::string l = lowerStr(t);
                if (l == "single" || l == "double" || l == "currency")
                    return "vb6_VariantToDouble(*(" + variantExpr + "))";
                if (l == "longptr" || l == "longlong")
                    return "vb6_VariantToLongPtr(*(" + variantExpr + "))";
                return "vb6_VariantToLong(*(" + variantExpr + "))";
            };
            auto emitVariantFromVar = [&](const std::string& t, const std::string& expr) -> std::string {
                std::string l = lowerStr(t);
                // b849 (vbman demo2 Form1 builder() As Variant 回归): 公共过程/属性返回 Variant 时,
                //   被调 expr (vb6_Form1_builder()) 本身已是 vb6_VARIANT → 直接交回, 不能再
                //   vb6_VariantFromValue((int32_t)(...)) 强转 (C2440 无法从 vb6_VARIANT 转 int32_t)。
                //   numeric/string 各分支不变 → 既有工程零漂移 (此前 Variant 返回本就直接编不过)。
                if (l == "variant") return expr;
                if (l == "single" || l == "double" || l == "currency")
                    return "vb6_VariantFromValue((double)(" + expr + "))";
                // A8 契约：LongPtr 数值句柄装箱全工程只走唯一主人 boxToVariant（与 boxUcGetter
                // 同形，传入已 cast 到 intptr_t 的 cExpr），不在别处再写平行装箱模板，
                // 否则 check_ctrl_prop_type_authority.ps1 的 A8 判成第二条装箱路。
                if (l == "longptr")
                    return boxToVariant(nullptr, "(intptr_t)(" + expr + ")");
                if (l == "longlong")
                    return "vb6_VariantFromValue((int64_t)(" + expr + "))";
                return "vb6_VariantFromValue((int32_t)(" + expr + "))";
            };

            // ---- SetProp ----
            c_.emitLine("static int32_t vb6_formpub_set_" + pubFormIdent + "(void* hwnd, const wchar_t* name, const void* inV) {");
            c_.indent();
            c_.emitLine("(void)hwnd;");
            for (const auto& l : pubLets) {
                std::string fn = cProcName(propFnSegment(l.isSet ? "prop_set_" : "prop_let_", l.name), AccessLevel::Public, "");
                c_.emitLine("if (_wcsicmp(name, L\"" + l.name + "\") == 0) {");
                c_.indent();
                if (isVariantT(l.type)) {
                    c_.emitLine(fn + "((vb6_VARIANT*)inV);");
                } else {
                    std::string ct = cTempType(l.type);
                    c_.emitLine(ct + " _a0 = (" + ct + ")" + emitNumericFromVariant(l.type, "(vb6_VARIANT*)inV") + ";");
                    c_.emitLine(fn + (l.byVal ? "(_a0);" : "(&_a0);"));
                }
                c_.emitLine("return 1;");
                c_.dedent();
                c_.emitLine("}");
            }
            for (const auto& v : pubVars) {
                c_.emitLine("if (_wcsicmp(name, L\"" + v.name + "\") == 0) {");
                c_.indent();
                std::string l = lowerStr(v.type);
                if (l == "boolean")
                    c_.emitLine(cIdent(v.name) + " = (int16_t)(vb6_VariantToLong(*(vb6_VARIANT*)inV) ? -1 : 0);");
                else
                    c_.emitLine(cIdent(v.name) + " = (" + cTempType(v.type) + ")" + emitNumericFromVariant(v.type, "(vb6_VARIANT*)inV") + ";");
                c_.emitLine("return 1;");
                c_.dedent();
                c_.emitLine("}");
            }
            c_.emitLine("return 0;");
            c_.dedent();
            c_.emitLine("}");

            // ---- GetProp ----
            c_.emitLine("static int32_t vb6_formpub_get_" + pubFormIdent + "(void* hwnd, const wchar_t* name, void* outV) {");
            c_.indent();
            c_.emitLine("(void)hwnd;");
            for (const auto& g : pubGets) {
                std::string fn = cProcName(propFnSegment("prop_get_", g.name), AccessLevel::Public, "");
                c_.emitLine("if (_wcsicmp(name, L\"" + g.name + "\") == 0) {");
                c_.indent();
                c_.emitLine("if (outV) *(vb6_VARIANT*)outV = " + emitVariantFromVar(g.type, fn + "()") + ";");
                c_.emitLine("return 1;");
                c_.dedent();
                c_.emitLine("}");
            }
            for (const auto& v : pubVars) {
                c_.emitLine("if (_wcsicmp(name, L\"" + v.name + "\") == 0) {");
                c_.indent();
                std::string l = lowerStr(v.type);
                if (l == "boolean")
                    c_.emitLine("if (outV) *(vb6_VARIANT*)outV = vb6_VariantFromValue((int16_t)(" + cIdent(v.name) + " ? -1 : 0));");
                else
                    c_.emitLine("if (outV) *(vb6_VARIANT*)outV = " + emitVariantFromVar(v.type, cIdent(v.name)) + ";");
                c_.emitLine("return 1;");
                c_.dedent();
                c_.emitLine("}");
            }
            c_.emitLine("return 0;");
            c_.dedent();
            c_.emitLine("}");

            // ---- Call ----
            c_.emitLine("static int32_t vb6_formpub_call_" + pubFormIdent + "(void* hwnd, const wchar_t* name, int32_t argc, void** argv, void* outV) {");
            c_.indent();
            c_.emitLine("(void)hwnd; (void)outV;");
            for (const auto& s : pubSubs) {
                bool isFunc = !s.retType.empty();
                std::string fn = cProcName(s.name, AccessLevel::Public, "");
                c_.emitLine("if (_wcsicmp(name, L\"" + s.name + "\") == 0) {");
                c_.indent();
                std::vector<std::string> callArgs;
                for (size_t ai = 0; ai < s.params.size(); ai++) {
                    const auto& pt = s.params[ai];
                    const std::string idx = std::to_string(ai);
                    const std::string hasArg = "(argc > " + idx + " && argv && argv[" + idx + "])";
                    if (isVariantT(pt.type)) {
                        if (pt.byVal) {
                            callArgs.push_back("(" + hasArg + " ? *(vb6_VARIANT*)argv[" + idx + "] : vb6_VariantEmpty())");
                        } else {
                            callArgs.push_back("(" + hasArg + " ? (vb6_VARIANT*)argv[" + idx + "] : &(vb6_VARIANT){0})");
                        }
                    } else {
                        std::string vn = "_a" + idx;
                        std::string ct = cTempType(pt.type);
                        c_.emitLine(ct + " " + vn + " = " + hasArg + " ? (" + ct + ")" + emitNumericFromVariant(pt.type, "(vb6_VARIANT*)argv[" + idx + "]") + " : (" + ct + ")0;");
                        callArgs.push_back(pt.byVal ? vn : ("&" + vn));
                    }
                }
                // Optional 形参的 `_has_<name>` 尾标志：与声明端和常规调用端同一约定，
                // 按形参顺序追加在所有实参之后；值取「调用方是否真的递了这一位」。
                for (size_t ai = 0; ai < s.params.size(); ai++) {
                    if (s.params[ai].isOptional) {
                        callArgs.push_back("(argc > " + std::to_string(ai) + " ? 1 : 0)");
                    }
                }
                std::string argsJoined;
                for (size_t ai = 0; ai < callArgs.size(); ai++) {
                    if (ai) argsJoined += ", ";
                    argsJoined += callArgs[ai];
                }
                if (isFunc) {
                    c_.emitLine("if (outV) *(vb6_VARIANT*)outV = " + emitVariantFromVar(s.retType, fn + "(" + argsJoined + ")") + ";");
                } else {
                    c_.emitLine(fn + "(" + argsJoined + ");");
                }
                c_.emitLine("return 1;");
                c_.dedent();
                c_.emitLine("}");
            }
            c_.emitLine("return 0;");
            c_.dedent();
            c_.emitLine("}");

            moduleInitStmts_.push_back(
                "vb6_RegisterFormPublicMembers(\"" + clsName + "\", vb6_formpub_set_" + pubFormIdent +
                ", vb6_formpub_get_" + pubFormIdent + ", vb6_formpub_call_" + pubFormIdent + ");");
        }
    }
