#include "backend/cgen.hpp"
#include "common/raw_vtable_abi.hpp"

#include <algorithm>
#include <cctype>
#include <iostream>

namespace vb6c3 {

namespace {

bool startsWith(const std::string& s, const char* p) {
    return s.rfind(p, 0) == 0;
}

std::string stripConst(std::string s) {
    size_t p;
    while ((p = s.find("const")) != std::string::npos) s.erase(p, 5);
    std::string out;
    for (char c : s) if (!std::isspace(static_cast<unsigned char>(c))) out.push_back(c);
    return out;
}

std::string lowerAscii(std::string s) {
    for (char& c : s) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    return s;
}

bool isIVbCollectionIid(const std::string& iid) {
    return normalizeRawIid(iid) == "A4C46780499F101BBB7800AA00383CBB";
}

struct RawTypeInfo {
    std::string raw;
    std::string base;
    int stars = 0;
    bool isOut = false;
    bool isRetval = false;
    bool isOptional = false;
    bool isRecord = false;
    bool isInterface = false;
    bool isPointerLike = false;
    bool isSingleFieldI64Record = false;

    bool isI32() const { return !stars && !isPointerLike && base == "int32_t"; }
    bool isU32() const { return !stars && !isPointerLike && base == "uint32_t"; }
    bool isI16() const { return !stars && !isPointerLike && base == "int16_t"; }
    bool isU16() const { return !stars && !isPointerLike && base == "uint16_t"; }
    bool isU64() const { return !stars && !isPointerLike && base == "uint64_t"; }
    bool isI64() const { return !stars && !isPointerLike && base == "int64_t"; }
    bool isDouble() const { return !stars && !isPointerLike && base == "double"; }
    bool isFloat() const { return !stars && !isPointerLike && base == "float"; }
    bool isToken() const { return isSingleFieldI64Record; }
    bool isVariantPtr() const { return stars == 1 && base == "VARIANT"; }
    bool isCurrency() const { return !stars && !isPointerLike && base == "CURRENCY"; }
    bool isCurrencyRef() const { return stars == 1 && base == "CURRENCY"; }
    bool isStringPtr() const { return stars == 1 && base == "wchar_t" && !isOut; }
    bool isStringOut() const { return stars >= 2 && base == "wchar_t"; }
};

// 把 TypeLib 的 TYPEDESC 规范化串拆成 (base, stars)，并识别记录/接口/指针。
RawTypeInfo rawTypeOfText(const std::string& rawText, int32_t dir,
                          const RawRecordMap* records) {
    RawTypeInfo t;
    t.raw = rawText;
    t.isOut = (dir & 6) != 0;
    t.isRetval = (dir & 4) != 0;
    t.isOptional = (dir & 8) != 0;
    std::string s = stripConst(rawText);
    t.stars = 0;
    while (!s.empty() && s.back() == '*') {
        s.pop_back();
        t.stars++;
    }
    t.base = s;
    const RawRecord* rec = nullptr;
    if (records && !t.base.empty()) {
        auto it = records->find(t.base);
        if (it != records->end()) rec = &it->second;
    }
    t.isRecord = (rec != nullptr);
    if (rec && rec->fields.size() == 1) {
        const std::string& ft = rec->fields[0].abiType;
        if (ft == "int64_t" || ft == "uint64_t") t.isSingleFieldI64Record = true;
    }
    const bool scalarLike = t.base == "void" || t.base == "wchar_t" || t.base == "char"
        || t.base == "BSTR" || t.base == "VARIANT" || t.base == "CURRENCY"
        || t.base == "SAFEARRAY" || t.base == "int8_t" || t.base == "uint8_t"
        || t.base == "int16_t" || t.base == "uint16_t" || t.base == "int32_t"
        || t.base == "uint32_t" || t.base == "int64_t" || t.base == "uint64_t"
        || t.base == "float" || t.base == "double";
    // 指针到非标量、非记录类型即 COM 接口指针。
    t.isInterface = t.stars >= 1 && !t.isRecord && !scalarLike && !t.base.empty();
    t.isPointerLike = t.stars > 0 || t.base == "BSTR" || t.base == "SAFEARRAY";
    return t;
}

RawTypeInfo rawTypeOf(const RawVtableParam& p, const RawRecordMap* records) {
    return rawTypeOfText(p.abiType, p.dir, records);
}

std::string rawRecordIdent(const std::string& name) {
    std::string out;
    out.reserve(name.size());
    for (unsigned char c : name) {
        out.push_back((std::isalnum(c) || c == '_') ? static_cast<char>(c) : '_');
    }
    return out;
}

std::string rawRecordCType(const std::string& base, const RawRecordMap* records) {
    if (records) {
        auto it = records->find(base);
        if (it != records->end()) {
            if (!it->second.vbTypeName.empty()) {
                return "vb6_type_" + it->second.vbTypeName;
            }
            // Reference 导入的 record 与 VB 侧 UDT 符号同名同口径: 一律 vb6_type_<Name>,
            // 既不撞 Windows SDK 的裸结构名 (POINT/RECT/SIZE...)，也与 mapTypeRef 一致。
            if (it->second.fromReference) {
                return "vb6_type_" + rawRecordIdent(it->second.name.empty() ? base : it->second.name);
            }
        }
    }
    std::string l = lowerAscii(base);
    if (l == "tagrect" || l == "rect") return "RECT";
    if (l == "tagpoint" || l == "point") return "POINT";
    if (l == "apirect" || l == "apipoint") return "vb6_type_" + base;
    return base;
}

std::string rawRecordFieldCType(const std::string& abi, const RawRecordMap* records) {
    RawTypeInfo t = rawTypeOfText(abi, 1, records);
    if (t.isRecord) return t.isToken() ? "int64_t" : rawRecordCType(t.base, records);
    if (t.isDouble()) return "double";
    if (t.isFloat()) return "float";
    if (t.isU64()) return "uint64_t";
    if (t.isI64()) return "int64_t";
    if (t.isCurrency()) return "int64_t";
    if (t.isU32()) return "uint32_t";
    if (t.isU16()) return "uint16_t";
    if (t.isI16()) return "int16_t";
    if (t.base == "uint8_t" || t.base == "int8_t") return t.base;
    if (t.isPointerLike || t.stars > 0 || t.isInterface) return "void*";
    if (t.isI32()) return "int32_t";
    return "int32_t";
}

std::string rawRecordFieldName(const std::string& name, size_t index) {
    std::string out;
    for (unsigned char c : name) {
        if (std::isalnum(c) || c == '_') out.push_back(static_cast<char>(c));
    }
    if (out.empty() || std::isdigit(static_cast<unsigned char>(out[0]))) {
        out = "f" + std::to_string(index);
    }
    return out;
}

std::string rawBaseCType(const RawTypeInfo& t, const RawRecordMap* records) {
    if (t.isRecord) {
        if (t.isToken()) return "int64_t";
        return rawRecordCType(t.base, records);
    }
    if (t.isDouble()) return "double";
    if (t.isFloat()) return "float";
    if (t.isU64() || t.isI64()) return t.base;
    if (t.isU32()) return "uint32_t";
    if (t.isI16()) return "int16_t";
    if (t.isU16()) return "uint16_t";
    if (t.isCurrency()) return "int64_t";
    if (t.isPointerLike || t.stars > 0 || t.isInterface) return "void*";
    if (t.isI32()) return "int32_t";
    return "int32_t";
}

std::string rawFnParamCType(const RawTypeInfo& t, const RawRecordMap* records) {
    if (t.isOut) return "void*";
    if (t.isDouble()) return "double";
    if (t.isFloat()) return "float";
    if (t.isU64()) return "uint64_t";
    if (t.isI64() || t.isToken()) return "int64_t";
    if (t.isCurrency()) return "int64_t";
    if (t.isRecord && t.stars == 0) return rawRecordCType(t.base, records);
    if (t.isU32()) return "uint32_t";
    if (t.isI16()) return "int16_t";
    if (t.isU16()) return "uint16_t";
    if (t.isI32()) return "int32_t";
    return "void*";
}

// 把 VB Variant 实参转成记录字段所需的 C 标量/指针实参。
std::string rawRecordFieldArg(const std::string& av, const std::string& fieldAbi,
                              const RawRecordMap* records) {
    RawTypeInfo f = rawTypeOfText(fieldAbi, 1, records);
    if (f.isDouble()) return "vb6_RawArgDbl(" + av + ")";
    if (f.isFloat()) return "(float)vb6_RawArgDbl(" + av + ")";
    if (f.isU64()) return "(uint64_t)vb6_RawArgI64(" + av + ")";
    if (f.isI64() || f.isToken()) return "vb6_RawArgI64(" + av + ")";
    if (f.isCurrency()) return "vb6_RawArgCur(" + av + ")";
    if (f.isU32()) return "(uint32_t)vb6_RawArgI32(" + av + ")";
    if (f.isI16()) return "(int16_t)vb6_RawArgI32(" + av + ")";
    if (f.isU16()) return "(uint16_t)vb6_RawArgI32(" + av + ")";
    if (f.isI32()) return "vb6_RawArgI32(" + av + ")";
    if (f.isStringPtr()) return "vb6_RawArgStr(" + av + ")";
    if (f.isInterface) return "vb6_RawArgObj(" + av + ")";
    if (f.isPointerLike) return "vb6_RawArgHandle(" + av + ")";
    return "vb6_RawArgI32(" + av + ")";
}

bool rawTypeIsInterfaceOut(const RawTypeInfo& t) {
    return t.isOut && t.isInterface;
}

bool rawTypeIsPointerOut(const RawTypeInfo& t) {
    return t.isOut && (t.isInterface || t.isStringOut()
                       || (t.base == "void" && t.stars >= 2)
                       || (t.stars >= 2 && !t.isRecord)
                       || (t.base == "BSTR" && t.stars == 1));
}

int visibleParamCount(const Symbol::ComMethodSig* sig) {
    if (!sig) return 0;
    int n = 0;
    for (const auto& p : sig->params) if (!p.isRetVal) n++;
    return n;
}

} // namespace

void CCodeGen::ensureRawRecordType(const std::string& base) {
    if (!rawVtableRecords_ || base.empty()) return;
    auto it = rawVtableRecords_->find(base);
    if (it == rawVtableRecords_->end()) {
        const std::string lo = lowerAscii(base);
        for (auto& kv : *rawVtableRecords_) {
            if (lowerAscii(kv.first) == lo) { it = rawVtableRecords_->find(kv.first); break; }
        }
    }
    if (it == rawVtableRecords_->end()) return;
    const std::string ctype = rawRecordCType(it->first, rawVtableRecords_);
    if (usedRawRecordDefs_.count(ctype)) return;
    const RawRecord* rec = &it->second;
    if (!rec->vbTypeName.empty()) {
        auto cit = rawVtableRecords_->find(rec->vbTypeName);
        if (cit != rawVtableRecords_->end()) rec = &cit->second;
    }
    // 先保证嵌套 record 字段的类型定义出现。
    for (const auto& f : rec->fields) {
        RawTypeInfo ft = rawTypeOfText(f.abiType, 1, rawVtableRecords_);
        if (ft.isRecord && !ft.isToken()) ensureRawRecordType(ft.base);
    }
    const std::string typeBase = (ctype.rfind("vb6_type_", 0) == 0)
        ? ctype.substr(std::strlen("vb6_type_")) : ctype;
    std::string guard = "VB6_TYPE_" + typeBase + "_DEFINED";
    for (char& c : guard) {
        if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') c = '_';
    }
    std::string block = "#ifndef " + guard + "\n#define " + guard + "\n";
    block += "typedef struct " + ctype + " {\n";
    for (size_t i = 0; i < rec->fields.size(); ++i) {
        const RawRecordField& fld = rec->fields[i];
        // C 多维数组声明序与 VB 相反 (VB 第一维在最外).
        std::string dims;
        for (auto rit = fld.arrayDims.rbegin(); rit != fld.arrayDims.rend(); ++rit) {
            dims += "[" + std::to_string(*rit) + "]";
        }
        block += "    " + rawRecordFieldCType(fld.abiType, rawVtableRecords_)
               + " " + rawRecordFieldName(fld.name, i) + dims + ";\n";
    }
    block += "} " + ctype + ";\n#endif\n";
    usedRawRecordDefs_[ctype] = block;
    usedRawRecordDefOrder_.push_back(ctype);
}

bool CCodeGen::isRawVtableSymbol(const Symbol* comSym) const {
    if (!comSym || comSym->kind != SymbolKind::ComInterface
        || comSym->comIidStr.empty() || !rawVtableAbis_) return false;
    return rawVtableAbis_->find(normalizeRawIid(comSym->comIidStr)) != rawVtableAbis_->end();
}

bool CCodeGen::emitRawVtableGetterExpr(const Symbol* comSym, const std::string& objExpr,
                                       const std::string& memberName,
                                       const Symbol::ComMethodSig* tlbSig,
                                       std::string& resultExpr) {
    if (!isRawVtableSymbol(comSym) || !tlbSig) return false;
    return emitRawVtableCallExpr(comSym, objExpr, memberName, tlbSig, {}, resultExpr);
}

bool CCodeGen::emitRawVtableCallExpr(const Symbol* comSym, const std::string& objExpr,
                                     const std::string& memberName,
                                     const Symbol::ComMethodSig* tlbSig,
                                     const std::vector<Expr*>& args,
                                     std::string& resultExpr) {
    if (!isRawVtableSymbol(comSym) || !tlbSig) return false;
    lastRawResultIface_ = nullptr;
    lastRawResultExpr_.clear();
    const auto itAbi = rawVtableAbis_->find(normalizeRawIid(comSym->comIidStr));
    if (itAbi == rawVtableAbis_->end()) return false;
    const RawVtableIface& abiIface = itAbi->second;
    const RawVtableMethod* raw = abiIface.findSlot(tlbSig->vtableIndex);
    if (!raw) return false;

    // Visible companion params (retval slots are hidden from VB call syntax).
    std::vector<const ParameterInfo*> vis;
    for (const auto& p : tlbSig->params) if (!p.isRetVal) vis.push_back(&p);

    // Receiver is evaluated once into a pending void*.
    const std::string recvVar = "__rvrecv" + std::to_string(tempCounter_++);
    c_.addPending("void* " + recvVar + " = vb6_ObjectRequireSet((void*)(" + objExpr + "));");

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
    bound.reserve(raw->params.size());
    std::vector<std::string> postActions;

    std::string checkName = memberName.empty() ? "COM call" : memberName;
    std::string checkStr;
    for (char c : checkName) {
        if (c == '"' || c == '\\') continue;
        checkStr.push_back(c);
    }

    struct HiddenOut {
        int rawIndex = -1;
        RawTypeInfo ti;
        std::string var;
        bool isRetval = false;
    };
    std::vector<HiddenOut> hiddenOuts;

    auto addHiddenOut = [&](const RawTypeInfo& ti, bool isRetval) -> std::string {
        const std::string v = "__rvout" + std::to_string(tempCounter_++);
        std::string hiddenCType;
        if (ti.isVariantPtr()) {
            hiddenCType = "vb6_VARIANT";
        } else if (ti.isRecord && ti.stars == 1 && !ti.isToken()) {
            ensureRawRecordType(ti.base);
            std::string rn;
            for (const auto& p : tlbSig->params) {
                if (p.isRetVal && !p.comTypeName.empty()) {
                    rn = p.comTypeName;
                    break;
                }
            }
            const Symbol* rs = rn.empty() ? nullptr
                : symTab_.lookupModule(Symbol::toLower(rn));
            if (!rn.empty() && rs && rs->kind == SymbolKind::UserDefinedType) {
                hiddenCType = "vb6_type_" + rn;
                usedUdtTypes_.insert(rn);
            } else {
                hiddenCType = rawRecordCType(ti.base, rawVtableRecords_);
            }
        } else {
            hiddenCType = rawBaseCType(ti, rawVtableRecords_);
        }
        c_.addPending(hiddenCType + " " + v + " = {0};");
        HiddenOut h;
        h.ti = ti;
        h.var = v;
        h.isRetval = isRetval;
        hiddenOuts.push_back(h);
        return "(void*)&" + v;
    };

    const int rawN = static_cast<int>(raw->params.size());
    size_t vi = 0;
    for (int ri = 0; ri < rawN; ++ri) {
        const RawVtableParam& rp = raw->params[ri];
        const RawTypeInfo ti = rawTypeOf(rp, rawVtableRecords_);
        const bool hasLaterInput = [&]() {
            for (int k = ri + 1; k < rawN; ++k) {
                RawTypeInfo nt = rawTypeOf(raw->params[k], rawVtableRecords_);
                if (!nt.isOut) return true;
            }
            return false;
        }();
        const bool explicitParam = !ti.isOut || (vi < vis.size() && !hasLaterInput);
        (void)explicitParam;

        // 通用记录参数适配：真实 ABI 期待一个按值 record（例如 Win32 RECT/POINT），
        // 而 VB 投影把字段拆成连续标量实参时，按 TKIND_RECORD 字段顺序打包成 C 记录。
        if (!ti.isOut && ti.isRecord && ti.stars == 0 && !ti.isToken()) {
            const RawRecord* rec = nullptr;
            if (rawVtableRecords_) {
                auto rit = rawVtableRecords_->find(ti.base);
                if (rit != rawVtableRecords_->end()) rec = &rit->second;
            }
            if (rec && !rec->fields.empty() && vis.size() >= vi + rec->fields.size()) {
                ensureRawRecordType(ti.base);
                const std::string rv = "__rvrec" + std::to_string(tempCounter_++);
                std::string init = "{ ";
                for (size_t j = 0; j < rec->fields.size(); ++j) {
                    if (j) init += ", ";
                    init += rawRecordFieldArg(getArg(vi + j), rec->fields[j].abiType,
                                              rawVtableRecords_);
                }
                init += " }";
                const std::string ctype = rawRecordCType(ti.base, rawVtableRecords_);
                c_.addPending(ctype + " " + rv + " = " + init + ";");
                bound.push_back({rv, ctype});
                vi += rec->fields.size();
                continue;
            }
            if (rec && rec->fields.size() == 1 && vi < vis.size() && vi < args.size()
                && args[vi]) {
                // 单字段 record（如 token）与 64 位标量 ABI 等价
                const std::string ft = rec->fields[0].abiType;
                const std::string av = getArg(vi);
                if (ft == "int64_t" || ft == "uint64_t") {
                    bound.push_back({"vb6_RawArgI64(" + av + ")", "int64_t"});
                    vi++;
                    continue;
                }
            }
            // 没有可展开的标量实参：保留一个零值记录局部量（ABI 形状仍正确）。
            ensureRawRecordType(ti.base);
            const std::string rv = "__rvrec" + std::to_string(tempCounter_++);
            const std::string ctype = rawRecordCType(ti.base, rawVtableRecords_);
            c_.addPending(ctype + " " + rv + " = {0};");
            bound.push_back({rv, ctype});
            if (vi < vis.size()) vi++;
            continue;
        }

        // 指向记录的指针参数（REFPROPERTYKEY / REFIID 等）：VB 调用实参本身就是
        // 一枚 UDT 值或返回 UDT 的表达式，不能再按记录字段拆成多个标量实参。
        // 纯输入取一份局部记录把地址传下去；[in,out] 且实参是可寻址左值时直接
        // 传地址以保留写回；函数调用结果（如 IID_XXX()）不能取址，先落临时量。
        if (ti.isRecord && ti.stars > 0) {
            if (vi >= vis.size()) continue;
            if (vi >= args.size() || !args[vi]) {
                if (ti.isOptional) {
                    bound.push_back({"((void*)0)", "void*"});
                    vi++;
                    continue;
                }
            }
            ensureRawRecordType(ti.base);
            const std::string ctype = rawRecordCType(ti.base, rawVtableRecords_);
            const std::string av = getArg(vi);
            Expr* an = (vi < args.size()) ? args[vi] : nullptr;
            const bool simpleLv = an
                && (an->kind == ASTNodeKind::IdentifierExpr
                    || an->kind == ASTNodeKind::MemberAccessExpr
                    || an->kind == ASTNodeKind::WithMemberExpr)
                && !(av.size() && av.back() == ')');
            // b904 (VBDX9 GetDeviceCaps): typelib 把 D3DCAPS9* 标成 [in]，旧判据要求
            // ti.isOut 才取实参地址，于是 D3DCAPS9 先拷进 __rvrec 局部量再传址，
            // 被调方写回落在临时量上丢弃 —— CWD3Dc9 全零 → JSorH 退化成软件顶点处理、
            // VertexShaderVersion=0。record* 形参只要实参是可寻址左值就直接交它
            // 自己的地址（in/out、in 都成立；右值/表达式仍走临时量）。
            if (simpleLv) {
                bound.push_back({"(void*)&(" + av + ")", "void*"});
            } else {
                const std::string rv = "__rvrec" + std::to_string(tempCounter_++);
                c_.addPending(ctype + " " + rv + " = " + av + ";");
                bound.push_back({"((void*)&" + rv + ")", "void*"});
            }
            vi++;
            continue;
        }

        if (ti.isOut) {
            // 原始 ABI 的 [out] 标记可能只是数组/缓冲区方向说明（如 MIDL 的
            // RemoteRead 把缓冲区标成 out）。若声明侧还有对应的可见实参，
            // 按声明侧的方向决定它是“承载地址的标量”还是显式 ByRef 输出；
            // 只有声明侧已无对应实参的 out 才是隐藏返回值。
            if (ti.isRetval || vi >= vis.size()) {
                bound.push_back({addHiddenOut(ti, ti.isRetval), "void*"});
                continue;
            }
            const ParameterInfo* outTp = vis[vi];
            const bool scalarCarrier = outTp->isByVal
                && (outTp->type == Vb6Type::Long || outTp->type == Vb6Type::Integer
                    || outTp->type == Vb6Type::LongPtr || outTp->type == Vb6Type::LongLong
                    || outTp->type == Vb6Type::ULong || outTp->type == Vb6Type::UInteger
                    || outTp->type == Vb6Type::ULongLong);
            if (scalarCarrier && ti.isPointerLike) {
                const std::string av = getArg(vi);
                Expr* an = (vi < args.size()) ? args[vi] : nullptr;
                const std::string udtT = an ? inferUdtTypeOfExpr(*an) : std::string();
                if (!udtT.empty()) {
                    // UDT 实参填声明侧的 Long/句柄载体槽：VB6 传结构首地址，不是把
                    // 结构体值塞进 vb6_RawArgHandle (C2440 struct → __int64)。
                    const bool isSaElemLv = an->kind == ASTNodeKind::IndexOrCallExpr
                        && (av.rfind("VB6_SA_AT(", 0) == 0 || av.rfind("VB6_SA_ND_AT", 0) == 0);
                    const bool simpleLv = ((an->kind == ASTNodeKind::IdentifierExpr
                                            || an->kind == ASTNodeKind::MemberAccessExpr
                                            || an->kind == ASTNodeKind::WithMemberExpr
                                            || isSaElemLv)
                                           && !(an->kind != ASTNodeKind::IndexOrCallExpr
                                                && av.size() && av.back() == ')'));
                    if (simpleLv) {
                        bound.push_back({"(void*)&(" + av + ")", "void*"});
                    } else {
                        const std::string rv = "__rvudt" + std::to_string(tempCounter_++);
                        c_.addPending(udtT + " " + rv + " = " + av + ";");
                        bound.push_back({"(void*)&" + rv, "void*"});
                    }
                } else {
                    bound.push_back({"vb6_RawArgHandle(" + av + ")", "void*"});
                }
                vi++;
                continue;
            }
            {
                const bool companionCurrency = outTp
                    && outTp->type == Vb6Type::Currency
                    && (ti.isRecord || ti.isCurrency() || ti.isI64() || ti.isU64()
                        || ((ti.base == "int64_t" || ti.base == "uint64_t" || ti.base == "CURRENCY")
                            && ti.stars == 1));
                if (ti.isCurrencyRef() || companionCurrency) {
                    if (vi >= vis.size()) return false;
                    if (vi >= args.size() || !args[vi]) {
                        if (!ti.isOptional) return false;
                        bound.push_back({"((void*)0)", "void*"});
                        vi++;
                        continue;
                    }
                    const std::string av = getArg(vi);
                    const std::string cv = "__rvcur" + std::to_string(tempCounter_++);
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
                    if (ti.isRecord) ensureRawRecordType(ti.base);
                    const std::string tv = "__rvarg" + std::to_string(tempCounter_++);
                    c_.addPending(rawBaseCType(ti, rawVtableRecords_) + " " + tv + " = 0;");
                    pass = "(void*)&" + tv;
                }
                bound.push_back({pass, "void*"});
                vi++;
            }
            continue;
        }

        // Input parameter.
        if (vi >= vis.size()) continue;
        if (ti.isOptional && (vi >= args.size() || !args[vi])) {
            const std::string ft = rawFnParamCType(ti, rawVtableRecords_);
            bound.push_back({ft == "void*" ? "((void*)0)" : "0", ft});
            vi++;
            continue;
        }
        const ParameterInfo* tp = vis[vi];
        const std::string av = getArg(vi);
        if (ti.isVariantPtr()) {
            const std::string vv = "__rvvar" + std::to_string(tempCounter_++);
            c_.addPending("vb6_VARIANT " + vv + " = vb6_VariantFromValue(" + av + ");");
            bound.push_back({"((void*)&" + vv + ")", "void*"});
            vi++;
            continue;
        }
        if (tp && tp->type == Vb6Type::Currency
            && (ti.isCurrency() || ti.isRecord || ti.isI64() || ti.isU64())) {
            // 声明侧以 Currency 投影 64 位标量/单字段 record (如流位置) 时保持缩放语义。
            bound.push_back({"vb6_RawArgCur(" + av + ")", "int64_t"});
            vi++;
            continue;
        }
        if (ti.isCurrency()) {
            bound.push_back({"vb6_RawArgCur(" + av + ")", "int64_t"});
            vi++;
            continue;
        }
        // TypeLib 里方向只标 [in]、但 ABI 是标量指针 (LONG* / ULONG* 等)，
        // 且 VB 声明侧是默认 ByRef 的实参：必须把变量地址交给被调方。
        // 例：IShellIcon::GetIconOf(..., LONG* lpIconIndex) 在 oleexp.tlb 里
        // flags=FIN，但 VB 传 Long 变量给它是 ByRef，发成数值会写空指针崩。
        if (ti.isPointerLike && ti.stars >= 1 && !ti.isInterface && !ti.isRecord
            && !ti.isStringPtr() && ti.base != "void"
            && tp && (tp->comAbiPointer || !tp->isByVal)) {
            Expr* an = (vi < args.size()) ? args[vi] : nullptr;
            const bool simpleLv = an
                && (an->kind == ASTNodeKind::IdentifierExpr
                    || an->kind == ASTNodeKind::MemberAccessExpr)
                && !(av.size() && av.back() == ')');
            if (simpleLv) {
                bound.push_back({"(void*)&(" + av + ")", "void*"});
            } else {
                std::string ptC = "int32_t";
                std::string init = "vb6_RawArgI32(" + av + ")";
                if (ti.base == "double") { ptC = "double"; init = "vb6_RawArgDbl(" + av + ")"; }
                else if (ti.base == "float") { ptC = "float"; init = "(float)vb6_RawArgDbl(" + av + ")"; }
                else if (ti.base == "int64_t") { ptC = "int64_t"; init = "vb6_RawArgI64(" + av + ")"; }
                else if (ti.base == "uint64_t") { ptC = "uint64_t"; init = "(uint64_t)vb6_RawArgI64(" + av + ")"; }
                else if (ti.base == "uint32_t") { ptC = "uint32_t"; init = "(uint32_t)vb6_RawArgI32(" + av + ")"; }
                else if (ti.base == "int16_t") { ptC = "int16_t"; init = "(int16_t)vb6_RawArgI32(" + av + ")"; }
                else if (ti.base == "uint16_t") { ptC = "uint16_t"; init = "(uint16_t)vb6_RawArgI32(" + av + ")"; }
                else if (ti.base == "int8_t") { ptC = "int8_t"; init = "(int8_t)vb6_RawArgI32(" + av + ")"; }
                else if (ti.base == "uint8_t") { ptC = "uint8_t"; init = "(uint8_t)vb6_RawArgI32(" + av + ")"; }
                else if (ti.base == "BSTR") { ptC = "BSTR"; init = "(" + av + ")"; }
                else if (ti.base == "int32_t" || ti.base == "void" || ti.base == "char" || ti.base == "wchar_t") {
                    ptC = "int32_t"; init = "vb6_RawArgI32(" + av + ")";
                }
                const std::string tv = "__rvarg" + std::to_string(tempCounter_++);
                c_.addPending(ptC + " " + tv + " = " + init + ";");
                bound.push_back({"((void*)&" + tv + ")", "void*"});
            }
            vi++;
            continue;
        }
        if (ti.isInterface) {
            const std::string cls = (args.size() > vi && args[vi])
                ? inferClassTypeOfExpr(*args[vi]) : std::string();
            const std::string sink = tp ? tvSinkNameOfType(tp->comTypeName) : std::string();
            if (!cls.empty() && !sink.empty() && tvSinkClasses_
                && tvSinkClasses_->count(Symbol::toLower(cls))) {
                const std::string tmp = "__rvobj" + std::to_string(tempCounter_++);
                c_.addPending("void* " + tmp + " = vb6_tv_thin_" + cIdent(cls) + "_" + cIdent(sink)
                              + "((void*)(" + av + "));");
                bound.push_back({tmp, "void*"});
            } else {
                bound.push_back({"vb6_RawArgObj(" + av + ")", "void*"});
            }
        } else if (ti.isStringPtr()) {
            bound.push_back({"vb6_RawArgStr(" + av + ")", "void*"});
        } else if (ti.isDouble()) {
            bound.push_back({"vb6_RawArgDbl(" + av + ")", "double"});
        } else if (ti.isFloat()) {
            bound.push_back({"(float)vb6_RawArgDbl(" + av + ")", "float"});
        } else if (ti.isU64()) {
            bound.push_back({"(uint64_t)vb6_RawArgI64(" + av + ")", "uint64_t"});
        } else if (ti.isI64() || ti.isToken()) {
            bound.push_back({"vb6_RawArgI64(" + av + ")", "int64_t"});
        } else if (ti.isU32()) {
            bound.push_back({"(uint32_t)vb6_RawArgI32(" + av + ")", "uint32_t"});
        } else if (ti.isI16()) {
            bound.push_back({"(int16_t)vb6_RawArgI32(" + av + ")", "int16_t"});
        } else if (ti.isU16()) {
            bound.push_back({"(uint16_t)vb6_RawArgI32(" + av + ")", "uint16_t"});
        } else if (ti.isI32()) {
            bound.push_back({"vb6_RawArgI32(" + av + ")", "int32_t"});
        } else if (ti.isRecord) {
            ensureRawRecordType(ti.base);
            const std::string rv = "__rvrec" + std::to_string(tempCounter_++);
            const std::string ctype = rawRecordCType(ti.base, rawVtableRecords_);
            c_.addPending(ctype + " " + rv + " = {0};");
            bound.push_back({rv, ctype});
        } else {
            // UDT 实参传给 TypeLib 声明为指针/句柄的形参 (如 IDirect3DDevice9::
            // DrawPrimitiveUP 的 pVertexStreamZeroData As Any/Long)：VB6 传的是
            // 结构体首地址，而非把结构体值转整数 (C2440 struct → __int64)。
            // 左值直接取地址；右值先落临时量再取地址。
            Expr* an = (vi < args.size()) ? args[vi] : nullptr;
            const std::string udtT = an ? inferUdtTypeOfExpr(*an) : std::string();
            if (!udtT.empty()) {
                const bool isSaElemLv = an && an->kind == ASTNodeKind::IndexOrCallExpr
                    && (av.rfind("VB6_SA_AT(", 0) == 0 || av.rfind("VB6_SA_ND_AT", 0) == 0);
                const bool simpleLv = an
                    && ((an->kind == ASTNodeKind::IdentifierExpr
                         || an->kind == ASTNodeKind::MemberAccessExpr
                         || an->kind == ASTNodeKind::WithMemberExpr
                         || isSaElemLv)
                        && !(an->kind != ASTNodeKind::IndexOrCallExpr
                             && av.size() && av.back() == ')'));
                if (simpleLv) {
                    bound.push_back({"(void*)&(" + av + ")", "void*"});
                } else {
                    const std::string rv = "__rvudt" + std::to_string(tempCounter_++);
                    c_.addPending(udtT + " " + rv + " = " + av + ";");
                    bound.push_back({"(void*)&" + rv, "void*"});
                }
            } else {
                bound.push_back({"vb6_RawArgHandle(" + av + ")", "void*"});
            }
        }
        vi++;
    }

    bool hasHiddenRetval = false;
    bool sigHasRetvalParam = false;
    for (const auto& p : tlbSig->params) if (p.isRetVal) sigHasRetvalParam = true;
    for (const auto& h : hiddenOuts) if (h.isRetval) hasHiddenRetval = true;
    if (!hasHiddenRetval && sigHasRetvalParam && !hiddenOuts.empty()) {
        hiddenOuts.back().isRetval = true;
    }

    std::string call;
    if (isIVbCollectionIid(comSym->comIidStr) && raw->slot >= 7 && raw->slot <= 11) {
        // C3 内置 Collection 不是 COM 对象；外部 VB6 Collection 是真 COM 对象。
        // 运行时桥按对象种类与 slot 分派，这是编译器内建 Collection 的通用适配。
        call = "vb6_IVbCollectionRawCall(" + recvVar + ", " + std::to_string(raw->slot);
        for (const auto& b : bound) call += ", " + b.pass;
        for (size_t k = bound.size(); k < 4; ++k) call += ", ((void*)0)";
        call += ")";
    } else {
        std::string retC = "HRESULT";
        if (!raw->returnsHresult) {
            retC = raw->returnAbiType.empty() ? "int32_t" : raw->returnAbiType;
        }
        std::string fnType = retC + " (__stdcall *)(void*";
        for (const auto& b : bound) fnType += ", " + b.fnType;
        fnType += ")";
        call = "((" + fnType + ")(*(void***)(void*)" + recvVar + ")[" + std::to_string(raw->slot) + "])("
             + recvVar;
        for (const auto& b : bound) call += ", " + b.pass;
        call += ")";
        call = "(" + call + ")";
    }

    std::string hrCall;
    if (raw->returnsHresult || raw->returnAbiType.empty() || raw->returnAbiType == "int32_t") {
        hrCall = "((int32_t)(" + call + "))";
    } else if (raw->returnAbiType == "void") {
        hrCall = "((void)(" + call + "))";
    } else {
        hrCall = "((" + raw->returnAbiType + ")(" + call + "))";
    }

    if (!postActions.empty()) {
        const std::string hrTmp = "__rvhr" + std::to_string(tempCounter_++);
        c_.addPending("int32_t " + hrTmp + " = 0;");
        std::string seq = "((" + hrTmp + " = ((int32_t)(" + call + "))), ";
        for (const auto& pa : postActions) seq += pa + ", ";
        seq += hrTmp + ")";
        hrCall = seq;
    }

    const HiddenOut* hiddenRet = nullptr;
    for (const auto& h : hiddenOuts) if (h.isRetval) hiddenRet = &h;

    const std::string checkCall = "vb6_RawComCheckHr(" + hrCall + ", L\"" + checkStr + "\")";

    if (hiddenRet) {
        std::string val;
        const RawTypeInfo& ti = hiddenRet->ti;
        if (ti.isVariantPtr()) {
            val = hiddenRet->var;
        } else if (ti.isRecord && !ti.isToken()) {
            val = hiddenRet->var;
        } else if (ti.isRecord && ti.isToken()) {
            val = "(int64_t)(" + hiddenRet->var + ")";
        } else if (rawTypeIsInterfaceOut(ti) || rawTypeIsPointerOut(ti)) {
            if (tlbSig->returnType == Vb6Type::Currency) {
                // blade-461: propget [out,retval] CY/hyper —— 槽交回 8 字节定点, 折成 VB Currency 值。
                val = "vb6_CurrencyUnscale(" + hiddenRet->var + ")";
            } else if (tlbSig->returnType == Vb6Type::Long) {
                val = "(int32_t)(intptr_t)(" + hiddenRet->var + ")";
            } else {
                val = "(void*)(" + hiddenRet->var + ")";
            }
        } else if (ti.isDouble()) {
            val = "(double)(" + hiddenRet->var + ")";
        } else if (ti.isFloat()) {
            val = "(float)(" + hiddenRet->var + ")";
        } else if (ti.isU64() || ti.isI64()) {
            val = "(int64_t)(" + hiddenRet->var + ")";
        } else {
            val = "(int32_t)(" + hiddenRet->var + ")";
        }
        if (raw->returnsHresult)
            resultExpr = "((" + checkCall + ", " + val + "))";
        else
            resultExpr = "(" + val + ")";
        if (ti.isInterface) {
            // 由 TypeLib 记录的同 IID 声明接口符号（非 ABI 投影）作为链式访问的接收者类型。
            std::string compName = abiIface.symbolName;
            for (const auto& kv : *rawVtableAbis_) {
                if (kv.second.name == ti.base || kv.second.symbolName == ti.base) {
                    compName = kv.second.symbolName;
                    break;
                }
            }
            if (compName.empty()) compName = ti.base;
            const Symbol* retSym = symTab_.lookupModule(Symbol::toLower(compName));
            if (!retSym) retSym = symTab_.lookupModule(Symbol::toLower(ti.base));
            if (retSym && retSym->kind == SymbolKind::ComInterface) {
                lastRawResultIface_ = retSym;
                lastRawResultExpr_ = resultExpr;
            }
        }
        return true;
    }

    if (raw->returnsHresult && tlbSig->returnType == Vb6Type::Void) {
        resultExpr = "(void)" + checkCall;
        return true;
    }
    resultExpr = hrCall;
    return true;
}

bool CCodeGen::emitRawVtablePropPutStmt(const Symbol* comSym, const std::string& objExpr,
                                        const std::string& memberName,
                                        Expr& valueNode) {
    if (!isRawVtableSymbol(comSym)) return false;
    ComSigView sv = comSigViewOf(comSym, memberName);
    if (!sv.found || !sv.sig) return false;
    const int32_t putSlot = sv.isGet ? sv.sig->vtableIndex + 1 : sv.sig->vtableIndex;
    const auto itAbi = rawVtableAbis_->find(normalizeRawIid(comSym->comIidStr));
    if (itAbi == rawVtableAbis_->end() || !itAbi->second.findSlot(putSlot)) return false;

    std::string expr;
    Symbol::ComMethodSig putSig;
    putSig.vtableIndex = putSlot;
    putSig.returnType = Vb6Type::Void;
    ParameterInfo pv;
    pv.name = "Value";
    pv.type = Vb6Type::Variant;
    pv.isByVal = true;
    putSig.params.push_back(pv);
    if (!emitRawVtableCallExpr(comSym, objExpr, memberName, &putSig,
                               std::vector<Expr*>{&valueNode}, expr)) return false;
    c_.emitLine(expr + ";  /* raw vtable property put */");
    return true;
}

} // namespace vb6c3