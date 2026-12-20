// cgen_form_public_dispatch.inc - 窗体 Public 成员晚绑定分派表
// 背景：`WithEvents wCalc As frmCalculator` 被当作通用对象发成
// `vb6_ComSetProp(wCalc, L"Style", ...)` / `vb6_ComCall(wCalc, L"pLoadForm", ...)`。
// 宿主模型只认窗体内建标准属性；.Style 被通用的按钮样式分支吞掉、.pLoadForm 落未知。
// 这里为每个窗体生成按名字分派的 Public Property Let/Get / Public Sub/Function / Public 变量
// 的回调，在模块初始化时登记；宿主模型优先询问它。

    {
        std::string pubFormIdent = cIdent(formName);
        struct PubPropLet { std::string name; std::string type; bool byVal; };
        struct PubPropGet { std::string name; std::string type; };
        struct PubSub { std::string name; std::vector<std::pair<std::string,bool>> params; std::string retType; };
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
        auto pubCheck = [](AccessLevel a) { return a == AccessLevel::Public || a == AccessLevel::Default; };

        if (!module.declarations.empty()) {
            for (const auto& declPtr : module.declarations) {
                Decl* d = declPtr.get();
                if (!d) continue;
                if (d->kind == ASTNodeKind::PropertyDecl) {
                    PropertyDecl* pd = static_cast<PropertyDecl*>(d);
                    if (!pubCheck(pd->access)) continue;
                    if ((pd->propKind == ProcKind::PropertyLet || pd->propKind == ProcKind::PropertySet) && pd->params.size() == 1) {
                        pubLets.push_back({ pd->name, simpleTypeName(pd->params[0]->asType), pd->params[0]->isByVal });
                    } else if (pd->propKind == ProcKind::PropertyGet && pd->params.empty()) {
                        pubGets.push_back({ pd->name, simpleTypeName(pd->returnType) });
                    }
                } else if (d->kind == ASTNodeKind::SubDecl) {
                    SubDecl* sd = static_cast<SubDecl*>(d);
                    if (!pubCheck(sd->access)) continue;
                    PubSub ps; ps.name = sd->name;
                    for (const auto& pp : sd->params)
                        ps.params.push_back({ simpleTypeName(pp->asType), pp->isByVal });
                    pubSubs.push_back(ps);
                } else if (d->kind == ASTNodeKind::FunctionDecl) {
                    FunctionDecl* fd = static_cast<FunctionDecl*>(d);
                    if (!pubCheck(fd->access)) continue;
                    PubSub ps; ps.name = fd->name; ps.retType = simpleTypeName(fd->returnType);
                    for (const auto& pp : fd->params)
                        ps.params.push_back({ simpleTypeName(pp->asType), pp->isByVal });
                    pubSubs.push_back(ps);
                } else if (d->kind == ASTNodeKind::VariableDecl) {
                    VariableDecl* vd = static_cast<VariableDecl*>(d);
                    if (!pubCheck(vd->access)) continue;
                    if (!vd->dimensions.empty() || vd->isDynamicArray) continue;
                    pubVars.push_back({ vd->name, simpleTypeName(vd->asType) });
                }
            }
        }

        if (!pubLets.empty() || !pubGets.empty() || !pubSubs.empty() || !pubVars.empty()) {
            auto isVariantT = [&](const std::string& t) {
                std::string l = lowerStr(t);
                return l.empty() || l == "variant";
            };
            auto isStringT = [&](const std::string& t) {
                return lowerStr(t) == "string";
            };
            auto cTempType = [&](const std::string& t) -> std::string {
                std::string l = lowerStr(t);
                if (l == "integer" || l == "boolean") return "int16_t";
                if (l == "single") return "float";
                if (l == "double" || l == "currency") return "double";
                if (l == "string") return "BSTR";
                return "int32_t";
            };
            auto emitNumericFromVariant = [&](const std::string& t, const std::string& variantExpr) -> std::string {
                std::string l = lowerStr(t);
                if (l == "single" || l == "double" || l == "currency")
                    return "vb6_VariantToDouble(*(" + variantExpr + "))";
                if (l == "string")
                    return "vb6_CStrStrict(*(" + variantExpr + "))";
                return "vb6_VariantToLong(*(" + variantExpr + "))";
            };
            auto emitVariantFromVar = [&](const std::string& t, const std::string& expr) -> std::string {
                std::string l = lowerStr(t);
                if (l == "single" || l == "double" || l == "currency")
                    return "vb6_VariantFromValue((double)(" + expr + "))";
                return "vb6_VariantFromValue((int32_t)(" + expr + "))";
            };

            // ---- SetProp ----
            c_.emitLine("static int32_t vb6_formpub_set_" + pubFormIdent + "(void* hwnd, const wchar_t* name, const void* inV) {");
            c_.indent();
            c_.emitLine("(void)hwnd;");
            for (const auto& l : pubLets) {
                std::string fn = "vb6_" + pubFormIdent + "_prop_let_" + cIdent(l.name);
                c_.emitLine("if (_wcsicmp(name, L\"" + l.name + "\") == 0) {");
                c_.indent();
                if (isVariantT(l.type)) {
                    c_.emitLine(fn + "((vb6_VARIANT*)inV);");
                } else if (isStringT(l.type)) {
                    c_.emitLine("BSTR _a0 = vb6_CStrStrict(*((vb6_VARIANT*)inV));");
                    c_.emitLine(fn + (l.byVal ? "(_a0);" : "(&_a0);"));
                    c_.emitLine("vb6_BSTR_Free(_a0);");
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
                else if (l == "string")
                    c_.emitLine("vb6_BSTR_Assign(&" + cIdent(v.name) + ", vb6_CStrStrict(*((vb6_VARIANT*)inV)));");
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
                std::string fn = "vb6_" + pubFormIdent + "_prop_get_" + cIdent(g.name);
                c_.emitLine("if (_wcsicmp(name, L\"" + g.name + "\") == 0) {");
                c_.indent();
                if (isStringT(g.type))
                    c_.emitLine("vb6_VariantAssignString((vb6_VARIANT*)outV, " + fn + "());");
                else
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
                else if (l == "string")
                    c_.emitLine("if (outV) *(vb6_VARIANT*)outV = vb6_VariantFromValue(" + cIdent(v.name) + ");");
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
                std::string fn = "vb6_" + pubFormIdent + "_" + cIdent(s.name);
                c_.emitLine("if (_wcsicmp(name, L\"" + s.name + "\") == 0) {");
                c_.indent();
                bool ok = true;
                std::vector<std::string> callArgs;
                for (size_t ai = 0; ai < s.params.size(); ai++) {
                    const auto& pt = s.params[ai];
                    if (isVariantT(pt.first)) {
                        callArgs.push_back("(vb6_VARIANT*)argv[" + std::to_string(ai) + "]");
                    } else if (isStringT(pt.first)) {
                        std::string vn = "_a" + std::to_string(ai);
                        c_.emitLine("BSTR " + vn + " = vb6_CStrStrict(*((vb6_VARIANT*)argv[" + std::to_string(ai) + "]));");
                        callArgs.push_back(pt.second ? vn : ("&" + vn));
                    } else {
                        std::string vn = "_a" + std::to_string(ai);
                        std::string ct = cTempType(pt.first);
                        c_.emitLine(ct + " " + vn + " = (" + ct + ")" + emitNumericFromVariant(pt.first, "(vb6_VARIANT*)argv[" + std::to_string(ai) + "]") + ";");
                        callArgs.push_back(pt.second ? vn : ("&" + vn));
                    }
                }
                std::string call = fn + "(";
                for (size_t ai = 0; ai < callArgs.size(); ai++) {
                    if (ai) call += ", ";
                    call += callArgs[ai];
                }
                call += ");";
                if (isFunc) {
                    if (isStringT(s.retType)) c_.emitLine("vb6_VariantAssignString((vb6_VARIANT*)outV, " + fn + "());");
                    else {
                        std::string argsJoined;
                        for (size_t ai = 0; ai < callArgs.size(); ai++) {
                            if (ai) argsJoined += ", ";
                            argsJoined += callArgs[ai];
                        }
                        c_.emitLine("if (outV) *(vb6_VARIANT*)outV = " + emitVariantFromVar(s.retType, fn + "(" + argsJoined + ")") + ";");
                    }
                } else {
                    c_.emitLine(call);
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


