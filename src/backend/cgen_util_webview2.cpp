#include "backend/cgen.hpp"
#include "backend/webview2_client_abi.hpp"

#include <algorithm>
#include <cctype>
#include <iostream>

namespace vb6c3 {

namespace {

bool startsWith(const std::string& s, const char* p) {
    return s.rfind(p, 0) == 0;
}

std::string stripConst(std::string s) {
    const char* k = "const";
    size_t p;
    while ((p = s.find(k)) != std::string::npos) s.erase(p, 5);
    std::string out;
    for (char c : s) if (!std::isspace(static_cast<unsigned char>(c))) out.push_back(c);
    return out;
}

bool isIVbCollectionIid(const std::string& iid) {
    std::string n;
    for (unsigned char c : iid) {
        if (c == '{' || c == '}' || c == '-') continue;
        n.push_back(static_cast<char>(std::toupper(c)));
    }
    return n == "A4C46780499F101BBB7800AA00383CBB";
}

struct RawTypeInfo {
    std::string raw;
    std::string base;
    int stars = 0;
    bool isOut = false;
    bool isRetval = false;
    bool isOptional = false;
    bool isInterface = false;
    bool isPointerLike = false;

    bool isI32() const {
        if (stars || isPointerLike) return false;
        return base == "BOOL" || base == "int" || base == "HRESULT" || base == "LONG"
            || startsWith(base, "COREWEBVIEW2_");
    }
    bool isU32() const { return !stars && base == "UINT32"; }
    bool isU64() const { return !stars && base == "UINT64"; }
    bool isDouble() const { return !stars && base == "double"; }
    bool isToken() const { return !stars && base == "EventRegistrationToken"; }
    bool isVariantPtr() const { return stars == 1 && base == "VARIANT"; }
    bool isCurrency() const { return !stars && base == "CURRENCY"; }
    bool isCurrencyRef() const { return stars == 1 && base == "CURRENCY"; }
    bool isStructByName() const {
        return !stars && !isPointerLike && (base == "RECT" || base == "POINT");
    }
    bool isStringPtr() const { return base == "LPCWSTR" || base == "LPWSTR"; }
};

RawTypeInfo rawTypeOf(const WebView2RawParam& p) {
    RawTypeInfo t;
    t.raw = p.type ? p.type : "";
    t.isOut = (p.dir & 6) != 0;
    t.isRetval = (p.dir & 4) != 0;
    t.isOptional = (p.dir & 8) != 0;
    std::string s = stripConst(t.raw);
    t.stars = 0;
    while (!s.empty() && s.back() == '*') {
        s.pop_back();
        t.stars++;
    }
    t.base = s;
    t.isInterface = startsWith(t.base, "ICoreWebView2") || t.base == "IStream" || t.base == "IUnknown";
    t.isPointerLike = t.stars > 0 || t.base == "LPCWSTR" || t.base == "LPWSTR"
                    || t.base == "HWND" || t.isInterface || t.base == "IStream"
                    || t.base == "IUnknown";
    return t;
}

std::string rawBaseCType(const RawTypeInfo& t) {
    if (t.base == "double") return "double";
    if (t.base == "UINT64" || t.base == "EventRegistrationToken") return "int64_t";
    if (t.base == "UINT32") return "uint32_t";
    if (t.isStructByName()) return t.base;
    if (t.isPointerLike || t.stars > 0 || t.base == "LPWSTR" || t.base == "HWND"
        || t.isInterface) return "void*";
    return "int32_t";
}

std::string rawFnParamCType(const RawTypeInfo& t) {
    if (t.isOut) return "void*";
    if (t.isDouble()) return "double";
    if (t.isU64()) return "uint64_t";
    if (t.isToken()) return "int64_t";
    if (t.isCurrency()) return "int64_t";
    if (t.isStructByName()) return t.base;
    if (t.isU32()) return "uint32_t";
    if (t.isI32()) return "int32_t";
    return "void*";
}

bool rawTypeIsInterfaceOut(const RawTypeInfo& t) {
    return t.isOut && t.isInterface;
}

bool rawTypeIsPointerOut(const RawTypeInfo& t) {
    return t.isOut && (t.isInterface || t.base == "IStream" || t.base == "IUnknown"
                       || t.base == "LPWSTR" || t.base == "HWND" || t.stars >= 2);
}

std::string callPtrExpr(const std::string& fnCasts, const std::string& recvVar, int32_t slot) {
    // fnCasts = e.g. "HRESULT (__stdcall *)(void*, void*)"
    return "(((" + fnCasts + ")(*(void***)(void*)" + recvVar + ")[" + std::to_string(slot) + "])("
         + recvVar;
}

int visibleParamCount(const Symbol::ComMethodSig* sig) {
    if (!sig) return 0;
    int n = 0;
    for (const auto& p : sig->params) if (!p.isRetVal) n++;
    return n;
}

std::string tlbArgExpr(const std::vector<Expr*>& args, size_t i) {
    if (i >= args.size() || !args[i]) return "0";
    return "";
}

} // namespace

bool CCodeGen::isWebView2RawSymbol(const Symbol* comSym) const {
    return comSym && comSym->kind == SymbolKind::ComInterface
        && webView2RawIidKnown(comSym->comIidStr);
}

bool CCodeGen::emitWebView2RawGetterExpr(const Symbol* comSym, const std::string& objExpr,
                                         const std::string& memberName,
                                         const Symbol::ComMethodSig* tlbSig,
                                         std::string& resultExpr) {
    if (!isWebView2RawSymbol(comSym) || !tlbSig) return false;
    const WebView2RawMethod* raw = webView2RawMethodForIidSlot(comSym->comIidStr, tlbSig->vtableIndex);
    if (!raw) return false;
    return emitWebView2RawCallExpr(comSym, objExpr, memberName, tlbSig, {}, resultExpr);
}

bool CCodeGen::emitWebView2RawCallExpr(const Symbol* comSym, const std::string& objExpr,
                                       const std::string& memberName,
                                       const Symbol::ComMethodSig* tlbSig,
                                       const std::vector<Expr*>& args,
                                       std::string& resultExpr) {
    if (!isWebView2RawSymbol(comSym) || !tlbSig) return false;
    lastRawResultIface_ = nullptr;
    lastRawResultExpr_.clear();
    const WebView2RawMethod* raw = webView2RawMethodForIidSlot(comSym->comIidStr, tlbSig->vtableIndex);
    if (!raw) return false;

    // Visible companion params (retval slots are hidden from VB call syntax).
    std::vector<const ParameterInfo*> vis;
    for (const auto& p : tlbSig->params) if (!p.isRetVal) vis.push_back(&p);

    // Receiver is evaluated once into a pending void*.
    const std::string recvVar = "__wvrecv" + std::to_string(tempCounter_++);
    c_.addPending("void* " + recvVar + " = (void*)(" + objExpr + ");");

    // Lazily evaluate one user argument (each AST argument once).
    std::vector<std::string> argVals(args.size());
    std::vector<bool> argEmitted(args.size(), false);
    auto getArg = [&](size_t i) -> std::string {
        if (i >= args.size() || !args[i]) return "0";
        if (!argEmitted[i]) {
            emitExpr(*args[i]);
            argVals[i] = lastExpr_;
            argEmitted[i] = true;
        }
        return argVals[i];
    };

    struct BoundArg {
        std::string pass;
        std::string fnType;
    };
    std::vector<BoundArg> bound;
    bound.reserve(raw->nparams);
    std::vector<std::string> postActions;

    std::string retExpr;
    std::string checkName = memberName.empty() ? "WebView2Call" : memberName;
    std::string checkStr;
    for (char c : checkName) {
        if (c == '"' || c == '\\') continue;
        checkStr.push_back(c);
    }

    // Raw output slots that are not represented in the VB signature.
    struct HiddenOut {
        int rawIndex = -1;
        RawTypeInfo ti;
        std::string var;
        bool isRetval = false;
    };
    std::vector<HiddenOut> hiddenOuts;

    auto addHiddenOut = [&](const RawTypeInfo& ti, bool isRetval) -> std::string {
        const std::string v = "__wvout" + std::to_string(tempCounter_++);
        std::string hiddenCType = rawBaseCType(ti);
        if (ti.isOut && ti.base == "RECT") {
            hiddenCType = "vb6_type_APIRECT";
            usedUdtTypes_.insert("APIRECT");
        } else if (ti.isOut && ti.base == "POINT") {
            hiddenCType = "vb6_type_APIPOINT";
            usedUdtTypes_.insert("APIPOINT");
        }
        c_.addPending(hiddenCType + " " + v + " = {0};");
        HiddenOut h;
        h.ti = ti;
        h.var = v;
        h.isRetval = isRetval;
        hiddenOuts.push_back(h);
        return "(void*)&" + v;
    };

    const int rawN = webView2RawParamCount(raw);
    size_t vi = 0;

    // ABI-equivalence adapters used by the VB6 companion TLB:
    // SetBounds(4 longs) == put_Bounds(RECT); SetBoundsAndZoomFactor(4 longs,double);
    // SetDefaultDownloadDialogMargin(2 longs) == put_DefaultDownloadDialogMargin(POINT).
    bool usedAdapter = false;
    if (rawN >= 1 && std::string(raw->params[0].type) == "RECT" && vis.size() >= 4) {
        std::string a0 = getArg(0), a1 = getArg(1), a2 = getArg(2), a3 = getArg(3);
        const std::string rv = "__wvrect" + std::to_string(tempCounter_++);
        c_.addPending("RECT " + rv + " = { (LONG)vb6_RawArgI32(" + a0 + "), (LONG)vb6_RawArgI32(" + a1
                      + "), (LONG)vb6_RawArgI32(" + a2 + "), (LONG)vb6_RawArgI32(" + a3 + ") };");
        bound.push_back({rv, "RECT"});
        vi = 4;
        usedAdapter = true;
    } else if (rawN >= 1 && std::string(raw->params[0].type) == "POINT" && vis.size() >= 2) {
        std::string a0 = getArg(0), a1 = getArg(1);
        const std::string pv = "__wvpt" + std::to_string(tempCounter_++);
        c_.addPending("POINT " + pv + " = { (LONG)vb6_RawArgI32(" + a0 + "), (LONG)vb6_RawArgI32(" + a1 + ") };");
        bound.push_back({pv, "POINT"});
        vi = 2;
        usedAdapter = true;
    } else {
        // Bind first non-adapter raw param normally below; handled by generic loop.
    }

    for (int ri = 0; ri < rawN; ++ri) {
        if (usedAdapter && ri == 0) continue;
        const RawTypeInfo ti = rawTypeOf(raw->params[ri]);
        const bool hasLaterInput = [&]() {
            for (int k = ri + 1; k < rawN; ++k) {
                const RawTypeInfo nt = rawTypeOf(raw->params[k]);
                if (!nt.isOut) return true;
            }
            return false;
        }();
        const bool explicitParam = !ti.isOut || (vi < vis.size() && !hasLaterInput);

        if (ti.isOut) {
            if (explicitParam) {
                if (ti.isCurrencyRef()) {
                    if (vi >= vis.size()) return false;
                    if (vi >= args.size() || !args[vi]) {
                        if (!ti.isOptional) return false;
                        bound.push_back({"((void*)0)", "void*"});
                        vi++;
                        continue;
                    }
                    const std::string av = getArg(vi);
                    const std::string cv = "__wvcur" + std::to_string(tempCounter_++);
                    c_.addPending("int64_t " + cv + " = (int64_t)vb6_RawArgCur(" + av + ");");
                    bound.push_back({"((void*)&" + cv + ")", "void*"});
                    Expr* an = args[vi];
                    if (an && (an->kind == ASTNodeKind::IdentifierExpr
                               || an->kind == ASTNodeKind::MemberAccessExpr)) {
                        postActions.push_back(av + " = (double)" + cv + " / 10000.0");
                    }
                    vi++;
                    continue;
                }
                // Explicit [out]/[inout] supplied by the caller (TryGet...).
                if (vi >= vis.size()) return false;
                if (vi >= args.size() || !args[vi]) {
                    if (!ti.isOptional) return false;
                    bound.push_back({"((void*)0)", "void*"});
                    vi++;
                    continue;
                }
                const std::string av = getArg(vi);
                Expr* an = args[vi];
                std::string pass;
                if (an && (an->kind == ASTNodeKind::IdentifierExpr
                           || an->kind == ASTNodeKind::MemberAccessExpr
                           || an->kind == ASTNodeKind::NewExpr)) {
                    pass = "(void*)&(" + av + ")";
                } else {
                    const std::string tv = "__wvarg" + std::to_string(tempCounter_++);
                    c_.addPending(rawBaseCType(ti) + " " + tv + " = 0;");
                    pass = "(void*)&" + tv;
                }
                bound.push_back({pass, "void*"});
                vi++;
            } else {
                bound.push_back({addHiddenOut(ti, ti.isRetval), "void*"});
            }
            continue;
        }

        // Input parameter.
        if (vi >= vis.size()) continue; // optional/omitted trailing
        if (ti.isOptional && (vi >= args.size() || !args[vi])) {
            const std::string ft = rawFnParamCType(ti);
            bound.push_back({ft == "void*" ? "((void*)0)" : "0", ft});
            vi++;
            continue;
        }
        const ParameterInfo* tp = vis[vi];
        const std::string av = getArg(vi);
        if (ti.isVariantPtr()) {
            const std::string vv = "__wvvar" + std::to_string(tempCounter_++);
            c_.addPending("vb6_VARIANT " + vv + " = vb6_VariantFromValue(" + av + ");");
            bound.push_back({"((void*)&" + vv + ")", "void*"});
            vi++;
            continue;
        }
        if (ti.isCurrency()) {
            bound.push_back({"vb6_RawArgCur(" + av + ")", "int64_t"});
            vi++;
            continue;
        }
        std::string pass;
        if (ti.isInterface) {
            const std::string cls = (args.size() > vi && args[vi]) ? inferClassTypeOfExpr(*args[vi]) : std::string();
            const std::string sink = tp ? tvSinkNameOfType(tp->comTypeName) : std::string();
            if (!cls.empty() && !sink.empty() && tvSinkClasses_
                && tvSinkClasses_->count(Symbol::toLower(cls))) {
                const std::string tmp = "__wvobj" + std::to_string(tempCounter_++);
                c_.addPending("void* " + tmp + " = vb6_tv_thin_" + cIdent(cls) + "_" + cIdent(sink)
                              + "((void*)(" + av + "));");
                pass = tmp;
            } else {
                pass = "vb6_RawArgObj(" + av + ")";
            }
            bound.push_back({pass, rawFnParamCType(ti)});
        } else if (ti.isStringPtr()) {
            bound.push_back({"vb6_RawArgStr(" + av + ")", "void*"});
        } else if (ti.isDouble()) {
            bound.push_back({"vb6_RawArgDbl(" + av + ")", "double"});
        } else if (ti.isU64()) {
            bound.push_back({"(uint64_t)vb6_RawArgI64(" + av + ")", "uint64_t"});
        } else if (ti.isToken()) {
            bound.push_back({"vb6_RawArgI64(" + av + ")", "int64_t"});
        } else if (ti.isStructByName()) {
            // Non-adapter struct-by-value input: pass through a pending local if shape matches.
            const std::string tv = "__wvst" + std::to_string(tempCounter_++);
            c_.addPending(ti.base + " " + tv + " = {0};");
            bound.push_back({tv, ti.base});
        } else if (ti.isU32()) {
            bound.push_back({"(uint32_t)vb6_RawArgI32(" + av + ")", "uint32_t"});
        } else if (ti.isI32()) {
            bound.push_back({"vb6_RawArgI32(" + av + ")", "int32_t"});
        } else {
            bound.push_back({"vb6_RawArgHandle(" + av + ")", "void*"});
        }
        vi++;
    }

    std::string call;
    if (isIVbCollectionIid(comSym->comIidStr) && raw->slot >= 7 && raw->slot <= 11) {
        // C3's internal Collection (New Collection) is a non-COM vb6_CollRec,
        // while external VB6 Collections are real COM objects. Route both
        // through the runtime bridge, which dispatches by slot and object kind.
        call = "vb6_IVbCollectionRawCall(" + recvVar + ", " + std::to_string(raw->slot);
        for (const auto& b : bound) call += ", " + b.pass;
        for (size_t k = bound.size(); k < 4; ++k) call += ", ((void*)0)";
        call += ")";
    } else {
        // Build function pointer type: HRESULT (__stdcall *)(void*, ...).
        std::string fnType = "HRESULT (__stdcall *)(void*";
        for (const auto& b : bound) fnType += ", " + b.fnType;
        fnType += ")";

        call = "(((" + fnType + ")(*(void***)(void*)" + recvVar + ")[" + std::to_string(raw->slot) + "])("
             + recvVar;
        for (const auto& b : bound) call += ", " + b.pass;
        call += "))";
    }
    std::string hrCall = "((int32_t)(" + call + "))";
    if (!postActions.empty()) {
        const std::string hrTmp = "__wvhr" + std::to_string(tempCounter_++);
        c_.addPending("int32_t " + hrTmp + " = 0;");
        std::string seq = "((" + hrTmp + " = ((int32_t)(" + call + "))), ";
        for (const auto& pa : postActions) seq += pa + ", ";
        seq += hrTmp + ")";
        hrCall = seq;
    }

    // Locate hidden retval slot, if any.
    const HiddenOut* hiddenRet = nullptr;
    for (const auto& h : hiddenOuts) if (h.isRetval) hiddenRet = &h;

    const std::string hrExpr = hrCall;
    const std::string checkCall = "vb6_RawComCheckHr(" + hrExpr + ", L\"" + checkStr + "\")";

    // Return semantics mirror the VB6-safe interface declaration:
    //  - hidden [out,retval] -> expression is the output value; HRESULT failure is checked;
    //  - no retval -> expression is the raw HRESULT/status (TryGet/ add_ stay inspectable);
    //    calls declared as Sub (Void return) still check HRESULT.
    if (hiddenRet) {
        std::string val;
        const RawTypeInfo& ti = hiddenRet->ti;
        if (ti.base == "RECT" || ti.base == "POINT") {
            val = hiddenRet->var;
        } else if (tlbSig->returnType == Vb6Type::Object || tlbSig->returnType == Vb6Type::Variant) {
            val = "(void*)(" + hiddenRet->var + ")";
        } else if (rawTypeIsInterfaceOut(ti) || rawTypeIsPointerOut(ti)) {
            if (tlbSig->returnType == Vb6Type::Long) {
                val = "(int32_t)(intptr_t)(" + hiddenRet->var + ")";
            } else {
                val = "(void*)(" + hiddenRet->var + ")";
            }
        } else if (ti.isDouble()) {
            val = "(double)(" + hiddenRet->var + ")";
        } else if (ti.isU64() || ti.isToken()) {
            val = "(int64_t)(" + hiddenRet->var + ")";
        } else {
            val = "(int32_t)(" + hiddenRet->var + ")";
        }
        resultExpr = "((" + checkCall + ", " + val + "))";
        if (ti.isInterface) {
            std::string compName;
            if (ti.base.rfind("ICoreWebView2", 0) == 0)
                compName = "IVB" + ti.base.substr(1);
            else if (ti.base == "IStream")
                compName = "IVBStream";
            if (!compName.empty()) {
                const Symbol* retSym = symTab_.lookupModule(Symbol::toLower(compName));
                if (std::getenv("C3_DBG_ST")) {
                    std::cerr << "[WV-RET] base=" << ti.base << " comp=" << compName
                              << " sym=" << (retSym ? retSym->name : std::string("<null>")) << std::endl;
                }
                if (retSym && retSym->kind == SymbolKind::ComInterface) {
                    lastRawResultIface_ = retSym;
                    lastRawResultExpr_ = resultExpr;
                }
            }
        }
        return true;
    }

    if (tlbSig->returnType == Vb6Type::Void) {
        resultExpr = "(void)" + checkCall;
        return true;
    }
    // TLB Long return with no retval is the companion's PreserveSig-style HRESULT result.
    resultExpr = hrExpr;
    return true;
}

bool CCodeGen::emitWebView2RawPropPutStmt(const Symbol* comSym, const std::string& objExpr,
                                           const std::string& memberName,
                                           Expr& valueNode) {
    if (!isWebView2RawSymbol(comSym)) return false;
    ComSigView sv = comSigViewOf(comSym, memberName);
    if (!sv.found || !sv.sig) return false;
    // get and put share one comMethods key (get wins); raw propput is the next slot.
    const int32_t putSlot = sv.isGet ? sv.sig->vtableIndex + 1 : sv.sig->vtableIndex;
    const WebView2RawMethod* raw = webView2RawMethodForIidSlot(comSym->comIidStr, putSlot);
    if (!raw) return false;

    std::string expr;
    Symbol::ComMethodSig putSig;
    putSig.vtableIndex = putSlot;
    putSig.returnType = Vb6Type::Void;
    ParameterInfo pv;
    pv.name = "Value";
    pv.type = Vb6Type::Variant;
    pv.isByVal = true;
    putSig.params.push_back(pv);
    if (!emitWebView2RawCallExpr(comSym, objExpr, memberName, &putSig, std::vector<Expr*>{&valueNode}, expr)) return false;
    // The returned comma expression performs the call and HRESULT check; keep it as a statement.
    c_.emitLine(expr + ";  /* raw WebView2 property put */");
    return true;
}

} // namespace vb6c3