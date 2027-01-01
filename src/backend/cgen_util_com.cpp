#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <regex>
#include "common/host_pseudo.hpp"

namespace vb6c3 {

// --- cgen_util_com.cpp: COM 值解析 + 打包标记 + 类字段名规范化 ---


// ============================================================
// COM辅助 (P6.2)
// ============================================================

// 账 #255: 「一个 COM 调用的结果被当**对象引用**用」这一问的唯一点。
//
// 这些调用交回的是 VARIANT 指针 (calloc 出来的包装)，不是对象本身；直接 (void*) 硬转
// 得到的是 VARIANT 结构体的地址，于是 `With 集合(1) : .Width = …` 的接收者谁都认不出
// (RTL 侧一路 fall through 到 `vb6_ComSetProp: property "Width" not found`)，写在虚空里。
// Set 那一路早就做了这件事 (改名成 vb6_ComCallObject，内部 Unpack+Free)；With 那一路
// 只认「表达式是 VARIANT **值**」那一档 (Fix 090e / 092j)，漏了「VARIANT* 指针」这一档。
//
// vb6_ComCallObject / vb6_ComGetObjectProp 交回的已经是对象，不在清单里 (再套一层就错)。
// ByDispid 那一路没有一体化出口，只能就地 Unpack —— 那条 VARIANT* 的释放缺口与本刀无关，
// 今天同样在漏 (没有把它交给任何 VarFree)。
std::string CCodeGen::comObjectRefFromCallExpr(const std::string& expr) {
    auto top = [&expr](const char* head) {
        return expr.compare(0, std::char_traits<char>::length(head), head) == 0;
    };
    if (top("vb6_ComCall(")) {
        return "vb6_ComCallObject" + expr.substr(std::char_traits<char>::length("vb6_ComCall"));
    }
    if (top("vb6_ComCallByDispid(") || top("vb6_ComGetProp(")) {
        return "vb6_ComUnpackObject(" + expr + ")";
    }
    // Fix 223: 后期绑定 COM 调用/属性读被包成 VARIANT 值 (Fix 219 的 late-bound 读形态
    // `vb6_VariantFromComResult(vb6_ComCall(...))` / `(vb6_ComGetProp(...))`)。With 目标是
    // 具体类指针 (vb6_cls_X*) 或 Set 属性取对象时, 要的是**对象指针**而非 VARIANT 盒,
    // 故剥掉外层盒子、递归处理内层拿到解包成对象指针的形态:
    //   vb6_VariantFromComResult(vb6_ComCall(a, L"Item", ...))
    //     → 内层 vb6_ComCall(...) → vb6_ComCallObject(a, L"Item", ...)   (正确对象指针)
    //   vb6_VariantFromComResult(vb6_ComGetProp(o, L"m"))
    //     → 内层 vb6_ComGetProp(...) → vb6_ComUnpackObject(vb6_ComGetProp(o, L"m"))
    // 修复前: 此分支不识别该前缀 → 原样返回 → 调用方只补 (vb6_cls_X*) 强转, 把
    // vb6_VARIANT 结构体值当指针 → C2440 "无法从 vb6_VARIANT 转换为 vb6_cls_X *"
    // (CoolBar.c:1547 `With Me.Bands(i)` 等, 约 50 处; Set 属性取对象同款)。
    if (top("vb6_VariantFromComResult(")) {
        std::string inner = expr.substr(std::char_traits<char>::length("vb6_VariantFromComResult("));
        // 剥掉开头的 "vb6_VariantFromComResult(" 后, 末尾多一个闭合 VARIANT 盒的右括号需摘除。
        if (!inner.empty() && inner.back() == ')') {
            inner.pop_back();
            // 内层可能仍以 vb6_VariantFromComResult( 嵌套 (多重 late-bound), 递归到底。
            return comObjectRefFromCallExpr(inner);
        }
        // 非 COM 调用形态 (如 vb6_VariantFromComResult(me->x), me->x 已是 VARIANT 值):
        // 直接用 VariantToObjectVal 取对象指针。
        return "vb6_VariantToObjectVal(" + expr + ")";
    }
    return expr;
}

// 账 #305 第二百四十九刀: 上面那一问的**反向**。comObjectRefFromCallExpr 答「结果要当对象用 ⇒
// 换到交回对象的那一枚出口」; 本函数答「结果要当**值**用, 可这一发走的是交回对象的出口 ⇒ 换回
// 按值不丢信息的那一枚」。两条腿同住一处, 因为它们是同一个问题的两个方向, 抄两份必然不同答
// (第二百四十六刀撤条件站那一枚、第二百四十八刀数出七份手抄名单, 都是这一问没有主人的代价)。
//
// 为什么非换不可: 对象出口交回的是 IDispatch 指针, 那枚 VARIANT 结构体**在它内部已经释放**,
// 值语境再把它当 VARIANT* 解引用 = 按垃圾 vt 抄槽; 更要紧的是它对非对象档压根交回 NULL ——
// `IFont.hFont` 这类「声明成句柄档、运行期是 VT_I4」的属性读走 else 分支的
// VariantChangeType(VT_I4 → VT_DISPATCH), 实测 (cscript 同一问句 + .local/k249_probe/vtprobe.c)
// 全部 0x80020005 DISP_E_TYPEMISMATCH ⇒ 属性值整个丢掉, 句柄恒 0。
// 通用出口交回堆上 VARIANT* (所有权归调用方, 正好由 VariantFromComResult 收下), 按目标档提取
// 对 I4/BSTR/R8/DISPATCH 都成立 ⇒ 值语境一律走它。
//
// 三对孪生的实参表逐一对过 (src/rtl/core/vb6com/vb6com.h:62-66 / :128-131 / :151 / :163-166):
//   vb6_ComGetObjectProp(disp, name)              ↔ vb6_ComGetProp(disp, name)
//   vb6_ComCallObject(disp, name, args, argc)     ↔ vb6_ComCall(disp, name, args, argc)
//   vb6_ComGetPropertyObject(disp, name, …)      ↔ vb6_ComGetPropertyVariant(disp, name, …)
// 交回空串 = 这一发不是对象出口, 调用方按原样办。
std::string CCodeGen::comValueTwinForObjectReadExpr(const std::string& cExpr) const {
    static const char* const kTwins[][2] = {
        { "vb6_ComGetObjectProp(", "vb6_ComGetProp(" },
        { "vb6_ComCallObject(", "vb6_ComCall(" },
        { "vb6_ComGetPropertyObject(", "vb6_ComGetPropertyVariant(" },
    };
    for (size_t i = 0; i < sizeof(kTwins) / sizeof(kTwins[0]); ++i) {
        const std::string from(kTwins[i][0]);
        if (cExpr.size() >= from.size() && cExpr.compare(0, from.size(), from) == 0) {
            return std::string(kTwins[i][1]) + cExpr.substr(from.size());
        }
    }
    return std::string();
}

// 账 #245/§B94: comMethods 的唯一读出口 + 两条档位出口（声明见 cgen_helpers.inc）。
CCodeGen::ComSigView CCodeGen::comSigViewOf(const Symbol* comSym,
                                            const std::string& memberName) const {
    ComSigView sv;
    if (!comSym) return sv;
    auto it = comSym->P().comMethods.find(Symbol::toLower(memberName));
    if (it == comSym->P().comMethods.end()) return sv;
    sv.found = true;
    sv.isGet = it->second.isPropertyGet;
    sv.retCType = mapType(it->second.returnType);
    sv.sig = &it->second;
    return sv;
}

// C30-11 后记: 只答「返回类型是不是 Boolean」—— 转调 comSigViewOf, 不另开一条读表路
// (C4 口径: comMethods 只许 comSigViewOf 那一处 find)。
bool CCodeGen::comMemberReturnsBoolean(const Symbol* comSym, const std::string& memberName) const {
    ComSigView sv = comSigViewOf(comSym, memberName);
    return sv.found && sv.sig && sv.sig->returnType == Vb6Type::Boolean;
}

std::string CCodeGen::comGetterExpr(const ComSigView& sv, const std::string& objExpr,
                                    const std::string& memberName) const {
    if (!sv.found || !sv.isGet) return "";   // put/method/未登记 ⇒ 调用方走晚绑定
    return comGetterExprForRetCType(sv.retCType, objExpr, memberName);
}

// 账 #305 新账 #474 (第一百七十八刀): 那张 switch 从此只这一处，**按返回类型**答。
// 多出来的这位读者要的正是「同一档返回类型在本机发的是哪一发」—— 它拿站点已经拼好的那一发
// 与这一问的答案**逐字节比**，相等才把访问路换成视图的直槽 (同型 ⇒ 换算与所有权一字不动)。
std::string CCodeGen::comGetterExprForRetCType(const std::string& retCType,
                                               const std::string& objExpr,
                                               const std::string& memberName) const {
    std::string args = objExpr + ", L\"" + memberName + "\"";
    if (retCType == "BSTR") return "vb6_ComGetStringProp(" + args + ")";
    if (retCType == "int32_t" || retCType == "int16_t") return "vb6_ComGetIntProp(" + args + ")";
    if (retCType == "double" || retCType == "float") return "vb6_ComGetDoubleProp(" + args + ")";
    if (retCType == "void*") return "vb6_ComGetObjectProp(" + args + ")";
    // 类型未知 (Enum→UserDefinedType / 签名压根没读到) ⇒ **不猜目标档**: 交回原生 VARIANT,
    // 让运行期按 VARIANT 自己办。这一档以前有两处各自猜 (一处按 unpackType 猜 Long ⇒ BSTR 属性
    // 发成 vb6_ComGetIntProp，读回是指针宽度当整数用; 一处直接发 StringProp ⇒ 未初始化的
    // returnType 字段落的垃圾值被当成「这是个字符串」当真值用)。
    return "vb6_VariantFromComResult(vb6_ComGetProp(" + args + "))";
}

std::string CCodeGen::comTypedCallExpr(const ComSigView& sv, const std::string& callArgs) const {
    if (sv.found) {
        if (sv.retCType == "BSTR") return "vb6_ComCallBSTR(" + callArgs + ")";
        // C30-11 后记: Boolean 返回单独一档 —— C 侧同是 int32_t, 不按名字分档的话
        // 装箱 (boxToVariant) / CStr / Debug.Print 三站分不出「Boolean」与「Integer」,
        // 实测 `v = fso.FileExists(p)` 的 VarType 是 3(-1) 而不是 11, CStr 答 "-1"。
        if (sv.sig && sv.sig->returnType == Vb6Type::Boolean) return "vb6_ComCallBool(" + callArgs + ")";
        if (sv.retCType == "int32_t" || sv.retCType == "int16_t") return "vb6_ComCallInt(" + callArgs + ")";
        if (sv.retCType == "double" || sv.retCType == "float") return "vb6_ComCallDouble(" + callArgs + ")";
        if (sv.retCType == "void*") return "vb6_ComCallObject(" + callArgs + ")";
    }
    return "vb6_ComCall(" + callArgs + ")";   // 未知返回类型 / 表里没有: 返回 void*
}

// ============================================================
// C30-2: TabStrip 集合链的唯一判形（读/写/类型共用）
// ============================================================
// 判形只认一张表：knownFormControls_ 里类型是 TabStrip 的控件（大小写不敏感）。
// 控件数组元素不认 —— 它的句柄不是一个 `vb6_hwnd_<名>` 标量槽，交回旧路（见注释）。
//
// 为什么判形在 AST 而不是文本：实测 `Tabs` / `SelectedItem` 的 C 面文本在三条读路上
// 长得不一样（`vb6_ComGetObjectProp(hwnd, …)` / `vb6_ComCallObject(hwnd, …)` / 裸槽），
// 按前缀扫会漏；而 AST 里这三个形状是稳定的（下发三行写的就是这个子集）。
bool CCodeGen::tabStripChainViewOf(const Expr* nodeExpr, TabChainView& v) const {
    v = TabChainView();
    if (!nodeExpr || nodeExpr->kind != ASTNodeKind::MemberAccessExpr) return false;
    const auto& node = static_cast<const MemberAccessExpr&>(*nodeExpr);
    if (!node.object) return false;

    const Expr* base = node.object.get();
    Expr* idxArg = nullptr;
    // `<ctrl>.Tabs(a)` 多一层 IndexOrCallExpr；`<ctrl>.Tabs` 与 `<ctrl>.SelectedItem` 没有。
    if (base->kind == ASTNodeKind::IndexOrCallExpr) {
        const auto& call = static_cast<const IndexOrCallExpr&>(*base);
        if (!call.callee) return false;
        if (!call.positional.empty() && call.positional[0] && !call.omittedArgs.count(0))
            idxArg = call.positional[0].get();
        base = call.callee.get();
    }
    if (!base || base->kind != ASTNodeKind::MemberAccessExpr) return false;
    const auto& inner = static_cast<const MemberAccessExpr&>(*base);

    // 根：`<ctrl>` 或 `<ctrlArr>(idx)`。控件数组元素的句柄不是标量槽，
    // 走 `vb6_CtrlArr_GetAt(&vb6_arr_<名>, idx)`—— 与设计期 Init 那段同一口径
    // （cgen_form_ctrl_style_apply.inc 的 TabStrip 块已经这么写了）。
    const Expr* rootObj = inner.object.get();
    Expr* arrIdx = nullptr;
    if (rootObj && rootObj->kind == ASTNodeKind::IndexOrCallExpr) {
        const auto& rootCall = static_cast<const IndexOrCallExpr&>(*rootObj);
        if (!rootCall.callee || rootCall.callee->kind != ASTNodeKind::IdentifierExpr) return false;
        if (rootCall.positional.empty() || !rootCall.positional[0]
            || rootCall.omittedArgs.count(0)) return false;
        arrIdx = const_cast<Expr*>(rootCall.positional[0].get());
        rootObj = rootCall.callee.get();
    }
    if (!rootObj || rootObj->kind != ASTNodeKind::IdentifierExpr) return false;

    const std::string ctrlName = static_cast<const IdentifierExpr&>(*rootObj).name;
    const std::string ctrlLower = Symbol::toLower(ctrlName);
    auto it = knownFormControls_.find(ctrlLower);
    if (it == knownFormControls_.end() || it->second != FrmControlType::TabStrip) return false;
    // 控件数组名不带下标当实例用是 VB6 的错写，不在这里接手
    if (knownControlArrays_.count(ctrlLower) && !arrIdx) return false;

    const std::string sub = Symbol::toLower(inner.memberName);
    const std::string mem = Symbol::toLower(node.memberName);
    if (sub == "tabs") {
        // `Tabs` 本体只有 `.Count`；`Tabs(a)` 什么都行（读侧下面逐枚过滤）。
        if (!idxArg && mem != "count") return false;
    } else if (sub == "selecteditem") {
        if (idxArg) return false;       // SelectedItem 没有下标
    } else {
        return false;
    }
    v.ctrl = ctrlName;
    v.sub = sub;
    v.member = mem;
    v.idxArg = idxArg;
    v.arrIdx = arrIdx;
    return true;
}

std::string CCodeGen::tabStripHwndTextOf(TabChainView& v) {
    auto oit = knownFormControlOriginalNames_.find(Symbol::toLower(v.ctrl));
    const std::string orig = (oit != knownFormControlOriginalNames_.end()) ? oit->second : v.ctrl;
    if (!v.arrIdx) return "vb6_hwnd_" + cIdent(orig);
    emitExpr(*v.arrIdx);
    return "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(orig) + ", " + lastExpr_ + ")";
}

bool CCodeGen::tabStripChainReadExpr(const Expr* nodeExpr, std::string& out) {
    TabChainView v;
    if (!tabStripChainViewOf(nodeExpr, v)) return false;
    const std::string hwnd = tabStripHwndTextOf(v);
    // 当前选中页号（1 基，无选中=0）。RTL 那侧直接就是 TCM_GETCURSEL 的投影。
    const std::string sel = "vb6_TabStrip_GetSelectedIndex((void*)" + hwnd + ")";

    if (v.sub == "selecteditem") {
        if (v.member == "index")   { out = sel; return true; }
        if (v.member == "caption") { out = "vb6_TabStrip_GetTabCaption((void*)" + hwnd + ", " + sel + ")"; return true; }
        if (v.member == "key")     { out = "vb6_TabStrip_GetTabKey((void*)" + hwnd + ", " + sel + ")"; return true; }
        return false;
    }
    // <ctrl>.Tabs.Count
    if (v.member == "count") { out = "vb6_TabStrip_TabsCount((void*)" + hwnd + ")"; return true; }
    if (!v.idxArg) return false;

    // Tabs(a)：数字按下标、字串按 Key（VB6 两种都吃）。
    emitExpr(*v.idxArg);
    const std::string arg = lastExpr_;
    const std::string idx = (inferExprType(*v.idxArg) == Vb6Type::String)
        ? ("vb6_TabStrip_GetTabIndexByKey((void*)" + hwnd + ", (void*)(" + arg + "))")
        : ("((int32_t)(" + arg + "))");

    if (v.member == "caption")  { out = "vb6_TabStrip_GetTabCaption((void*)" + hwnd + ", " + idx + ")"; return true; }
    if (v.member == "key")      { out = "vb6_TabStrip_GetTabKey((void*)" + hwnd + ", " + idx + ")"; return true; }
    if (v.member == "tooltiptext" || v.member == "tooltip")
                                 { out = "vb6_TabStrip_GetTabToolTipText((void*)" + hwnd + ", " + idx + ")"; return true; }
    if (v.member == "index")    { out = idx; return true; }
    if (v.member == "image")    { out = "vb6_TabStrip_GetTabImage((void*)" + hwnd + ", " + idx + ")"; return true; }
    // Tabs(i).Selected 是 VB6 的 Boolean；-1/0 是 VB6 的真值口径（与 Visible 那一族同）。
    if (v.member == "selected") { out = "((" + sel + " == " + idx + ") ? -1 : 0)"; return true; }
    return false;
}

std::string CCodeGen::hoistComRecvTemp(const std::string& objExpr) {
    // 只认「自有链读交回的那一枚」：这两族 RTL 出口把引用**转移**给调用方
    //（§11.126: vb6_ComVarFree 只 free 结构体不碰内容），其余表达式都没有这层责任。
    const bool owns = objExpr.compare(0, 21, "vb6_ComGetObjectProp(") == 0
                   || objExpr.compare(0, 18, "vb6_ComCallObject(") == 0;
    if (!owns) return objExpr;
    // 闸 ①: 文件作用域没有「语句末」可以收回 ⇒ 不提名
    if (!currentProc_) return objExpr;
    // 闸 ②: 声明与收回必须同一层（块内条件那一发声明落在块里、收回落在块外 ⇒ 越界）
    if (c_.indentLevel() != stmtLevel_) return objExpr;
    if (blockCondDepth_ > 0) return objExpr;
    // 闸 ③: 拼串左操作数那一段的子串判据会因提名而翻面 ⇒ 不动
    if (concatLeftDepth_ > 0) return objExpr;
    const std::string tmp = "_rrv" + std::to_string(++comRecvTempSeq_);
    c_.addPending("void* " + tmp + " = " + objExpr + ";");
    ownedTempsToFree_.push_back(OwnedTemp{tmp, c_.indentLevel(), 3});
    return tmp;
}

std::string CCodeGen::variantReceiverToObject(const std::string& objExpr) const {
    // 第382格 (VBMAN ActiveX DLL): 接收者文本本身就是一枚 **VARIANT 值** ——
    // `vb6_VariantFromComResult(vb6_ComGetProp(...))` 这一族链式读（`Dic(k).Item("Entry").Item(v)`
    // 的外层）。下面那套判据只认**槽**（裸名 / me->x / (*x)），算好的值到这里原样返回，
    // 于是 `vb6_ComCall(<整只 VARIANT>, ...)` → C2172「实参不是指针」(VBMAN 实测 10 条)。
    // 值已经算好，只差取对象那一层；口径仍是唯一出口 vb6_VariantToObjectVal。
    if (objExpr.rfind("vb6_VariantFromComResult(", 0) == 0
        || objExpr.rfind("vb6_VariantFromStackVARIANT(", 0) == 0) {
        return "vb6_VariantToObjectVal(" + objExpr + ")";
    }
    // 只认「裸名字」与它的两种 deref 形态 (`(*x)` = ByRef 形参读值, `me->x` = 类成员)。
    // 其余都是已经算好的对象表达式 (vb6_ComCallObject(...) 那一族), 那里没有槽要解。
    std::string name = objExpr;
    bool viaMe = false;
    if (name.size() > 4 && name.compare(0, 2, "(*") == 0 && name.back() == ')')
        name = name.substr(2, name.size() - 3);
    if (name.rfind("me->", 0) == 0) { name = name.substr(4); viaMe = true; }
    const std::string low = Symbol::toLower(name);
    if (low.empty() || !(std::isalpha((unsigned char)low[0]) || low[0] == '_')) return objExpr;
    for (char ch : low)
        if (!(std::isalnum((unsigned char)ch) || ch == '_')) return objExpr;

    bool isVar = false;
    const Symbol* s = viaMe ? symTab_.lookupModule(low) : symTab_.lookup(low);
    if (!s) s = symTab_.lookupModule(low);
    if (!s) s = symTab_.lookup(low);
    if (s) {
        // 槽身份只认**符号表里的 VB 类型**, 且必须不是「有类型名的槽」:
        // `As IK3138` / `As K165Iface` 这类接口（或类）视槽在 C 侧是
        // vb6_ivref_<I>* / 结构体, 包成 Variant 取对象就是 C2440/C2223。
        // k3138 (`Private m_iv As IK3138`) 与 k165 (`Dim mv As K165Iface`) 都是
        // 撞名/簿记里的扁名字表把它们当成了 Variant。
        const bool typedSlot = !s->variableTypeName.empty() || !s->srcTypeName.empty();
        const bool sameModule = s->sourceModule.empty() || moduleName_.empty()
                             || Symbol::toLower(s->sourceModule) == Symbol::toLower(moduleName_);
        if (s->kind == SymbolKind::Variable && s->type == Vb6Type::Variant
            && !typedSlot && sameModule)
            isVar = true;
    } else {
        // 符号表里查不到才退回发码簿记 (knownVariantVars_ 是扁平名字表, 只能当补强)。
        isVar = knownVariantVars_.count(low) > 0;
    }
    if (!isVar) return objExpr;
    return "vb6_VariantToObjectVal(" + objExpr + ")";
}

std::string CCodeGen::resolveComValue(const std::string& unpackType) {
    // P24-07: 早期绑定 — 利用签名returnType选择正确的解包函数
    if (!isComMarker_) return lastExpr_;

    std::string objExpr = std::move(comObjExpr_);
    std::string memberName = std::move(comMemberName_);
    // 账 042: Variant 槽当接收者时先取对象指针 (口径见 variantReceiverToObject)。
    objExpr = variantReceiverToObject(objExpr);

    // 空 memberName = 「对象值已就绪」标记 (自类型过程调用作链中接收者:
    // frmMain.RibbonBar().FindTab(...) 的内层)。没有成员要解 —— 直接把对象
    // 表达式交回去, 复位旗标; 外层 (generic_access 的链式分支) 会拿它当接收者
    // 重新立标记。若不设这道闸, "函数名"会被当成员名再解一层
    // (GetObjectProp(调用, L"RibbonBar") ⇒ 运行期必错)。
    if (memberName.empty()) {
        isComMarker_ = false;
        return lastExpr_ = objExpr;
    }

    // 账 #299 第二十一刀: 这里原来还有一份 `Toolbar1.Buttons` 的抄本 (C29-5b 当时只
    // 有这一处)。现在由下面 memberCollectionObjectExpr 那一处统一答 —— 那条同样排在
    // P24-07 的 early-bound 决策之前，顺序与原意一致。

    // P20-44: OLE 拖放的 **DataObject 形参**成员 —— `Data.GetText` 等。
    // 处理器形参 `void** Data` 不是 IDispatch, 掉 COM 派发运行期必炸/答错。
    // **必须放在 early-bound 分支之前**: DataObject 是 COM 类, early-bound 会先
    // 命中并发 ComGetStringProp (实测踩过, 拦截放后面根本到不了)。
    // DataObject 指针 = *Data, 所以 RTL 调用首参是 `(void*)(*Data)`。
    {
        std::string ddLower = Symbol::toLower(objExpr);
        auto* ddSym = symTab_.lookup(ddLower);
        // **形参**的 `As <类型>` 原文记在 srcTypeName (tB B08c 那条), 变量声明才记
        // variableTypeName —— 两边都看, 否则处理器形参永远判不中 (实测踩过)。
        if (ddSym && !ddSym->srcTypeName.empty()
            && Symbol::toLower(ddSym->srcTypeName) == "dataobject") {
            std::string memDD = Symbol::toLower(memberName);
            std::string ddArg = dataObjectArgExpr(objExpr);
            if (memDD == "gettext")      { lastExpr_ = "vb6_oleDD_GetText(" + ddArg + ")"; isComMarker_ = false; return lastExpr_; }
            if (memDD == "getfilecount") { lastExpr_ = "vb6_oleDD_GetFileCount(" + ddArg + ")"; isComMarker_ = false; return lastExpr_; }
        }
    }

    // 账 #278 §B124: recordset 那两格直译 (认 `vb6_Data_FieldValueStr(` / `vb6_Data_Self(`
    // 前缀) 撤掉 —— 发射者先没了，前缀判据恒假。`.RecordCount` / `.BOF` 这些标量成员
    // 今天由 memberobj 的真 IDispatch 应答，成员类型走既有的 COM 型别表
    // (`vb6_ComGetIntProp` / `vb6_ComGetStringProp`，九形探针量过)。

    // 账 #299 第二十一刀: 成员集合的创建式只由 memberCollectionObjectExpr 一处答
    // (这张表以前在本函数里各写一遍，四族一套、Panels 那一族根本没有)。
    // 位置留在原来那几段的地方: 必须排在 P20-39 / P20-40 两段 recognizer **之前** ——
    // 那两段管链上更外层的成员 (ListImages.Count / Panels(i).Width)，本段先把**集合本身**
    // 立起来；两边按成员名匹配，六个集合名与那两段的成员名互不相交，所以顺序不敏感。
    {
        std::string collObj = memberCollectionObjectExpr(objExpr, memberName);
        if (!collObj.empty()) {
            lastExpr_ = collObj;
            isComMarker_ = false;
            return lastExpr_;
        }
    }
    // C29-OLE: `OLE1.Object` → 嵌入对象的 IDispatch (真 OLE 容器)。
    // 其它属性 (Class/OLEType/SizeMode…) 走属性表 (cgen_util_ctrl.cpp), 不在这拦。
    if (Symbol::toLower(memberName) == "object") {
        std::string ocBare = oleConNameOfExpr(objExpr);
        if (!ocBare.empty()) {
            lastExpr_ = "vb6_OleCon_GetObject((void*)vb6_hwnd_" + ocBare + ")";
            isComMarker_ = false;
            return lastExpr_;
        }
    }

    // P20-39: ImageList 原生复刻 —— 把集合/属性读改道到 RTL。
    // 放在两个 COM 分支**之前**, 否则 Count 会走默认 BSTR 解包、Key 会走 ComCallObject。
    {
        std::string memLower = memberName;
        std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
        std::string slot = imageListSlotVarOfExpr(objExpr);
        if (slot.empty()) { }
        else if (memLower == "count") {
            lastExpr_ = "vb6_GetImageListCount((void*)" + slot + ")";
            isComMarker_ = false;
            return lastExpr_;
        } else {
            // ListImages(i).Key / .Index: 从 Item 的第一个实参里抠下标 (只支持字面量)
            std::string num;
            std::string argTxt;   // Item 的实参原文, 下标/Key 两路都要用, 提到外层留着
            size_t ia = objExpr.find("L\"Item\", (void*[]){");
            if (ia != std::string::npos) {
                size_t open = ia + strlen("L\"Item\", (void*[]){");
                size_t close = objExpr.find('}', open);
                argTxt = objExpr.substr(open, close - open);
                // 形如 "vb6_ComPackInt(1)" 或直接的 "1": 抠 '(' 之后到 ')' / ',' 之前
                size_t lp = argTxt.find('(');
                if (lp != std::string::npos) {
                    size_t end = argTxt.find_first_of("),", lp + 1);
                    num = (end == std::string::npos) ? argTxt.substr(lp + 1)
                                                     : argTxt.substr(lp + 1, end - lp - 1);
                } else {
                    num = argTxt;
                }
                bool isNum = !num.empty();
                for (char c : num) if (!isdigit((unsigned char)c)) { isNum = false; break; }
                if (!isNum) num.clear();
            }
            // `ListImages("SomeKey")` 是 VB6 的按 Key 取项, 实参是宽字符串不是下标。
            // 同一条 Item 实参两种形态都得认, 否则掉回假 IDispatch 路径。
            std::string keyLit;
            if (num.empty()) {
                size_t qs = argTxt.find("L\"");
                if (qs != std::string::npos) {
                    size_t qe = argTxt.find('"', qs + 2);
                    if (qe != std::string::npos) {
                        keyLit = argTxt.substr(qs + 2, qe - qs - 2);
                        // 转义引号收尾 (VB6 `""` 在 C 里就是 `\"`)
                        if (!keyLit.empty() && keyLit.back() == '\\') keyLit.pop_back();
                    }
                }
            }
            if (!num.empty() && memLower == "key") {
                lastExpr_ = "vb6_GetImageListKeyAt((void*)" + slot + ", " + num + ")";
                isComMarker_ = false;
                return lastExpr_;
            }
            if (!num.empty() && memLower == "index") {   // ListImage.Index (1 基)
                lastExpr_ = "vb6_ImageListIndexAt((void*)" + slot + ", " + num + ")";
                isComMarker_ = false;
                return lastExpr_;
            }
            if (!keyLit.empty() && memLower == "key") {
                lastExpr_ = "vb6_GetImageListKeyByKey((void*)" + slot
                          + ", (const wchar_t*)(vb6_BSTR_FromStr(L\"" + keyLit + "\")))";
                isComMarker_ = false;
                return lastExpr_;
            }
            if (!keyLit.empty() && memLower == "index") {
                lastExpr_ = "vb6_ImageListIndexByKey((void*)" + slot
                          + ", (const wchar_t*)(vb6_BSTR_FromStr(L\"" + keyLit + "\")))";
                isComMarker_ = false;
                return lastExpr_;
            }
        }
    }

    // P20-40: StatusBar 原生复刻 —— Panels.Count 与 Panels(i).成员 改道到 RTL。
    // 与上面 ImageList 分支同一套手法, 只是槽是 HWND、下标要从 Item 实参里抠。
    {
        std::string memLower = memberName;
        std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
        std::string hwnd = statusBarHwndVarOfExpr(objExpr);
        if (!hwnd.empty()) {
            if (memLower == "count") {
                lastExpr_ = "vb6_StatusBar_GetPanelsCount((void*)" + hwnd + ")";
                isComMarker_ = false;
                return lastExpr_;
            }
            // 抠 Item 的实参: 字面量下标, 或 `Panels("Key")` 那种宽字符串 Key。
            // 注意没有独立的 `L"Item"` 层 —— Panels 被生成器当**默认成员**, 索引跟着
            // 它那一层的 `(void*[]){…}` 走, 所以按参数包抠再剥 vb6_ComPackInt(...)。
            std::string idx;
            std::string keyLit;
            const std::string kArr = "(void*[]){";
            size_t ia = objExpr.find(kArr);
            if (ia != std::string::npos) {
                size_t open = ia + kArr.size();
                size_t close = objExpr.find('}', open);
                if (close != std::string::npos) {
                    std::string argTxt = objExpr.substr(open, close - open);
                    size_t lp = argTxt.find('(');
                    if (lp != std::string::npos) {
                        size_t end = argTxt.find_first_of("),", lp + 1);
                        idx = (end == std::string::npos) ? argTxt.substr(lp + 1)
                                                         : argTxt.substr(lp + 1, end - lp - 1);
                    } else {
                        idx = argTxt;
                    }
                    bool isNum = !idx.empty();
                    for (char c : idx) if (!isdigit((unsigned char)c)) { isNum = false; break; }
                    if (!isNum) idx.clear();
                    if (idx.empty()) {
                        size_t qs = argTxt.find("L\"");
                        if (qs != std::string::npos) {
                            size_t qe = argTxt.find('"', qs + 2);
                            if (qe != std::string::npos)
                                keyLit = argTxt.substr(qs + 2, qe - qs - 2);
                        }
                    }
                }
            }
            auto sbGet = [&](const char* fn) {
                return std::string(fn) + "((void*)" + hwnd + ", " + idx + ")";
            };
            // Key 形态走 *ByKey 两路之一, 没抠出下标就退回按下标那版 (下标为空串时
            // RTL 会越界, 宁可编译期宁可什么都不发也别发坏代码 —— 这里退化成按 Key 查)。
            auto sbFinishByKey = [&](const char* byIdx, const char* byKey) {
                isComMarker_ = false;
                if (!keyLit.empty())
                    lastExpr_ = std::string(byKey) + "((void*)" + hwnd
                              + ", (const wchar_t*)(vb6_BSTR_FromStr(L\"" + keyLit + "\")))";
                else
                    lastExpr_ = std::string(byIdx) + "((void*)" + hwnd + ", " + idx + ")";
                return lastExpr_;
            };
            if (memLower == "key")   { lastExpr_ = sbFinishByKey("vb6_StatusBar_GetPanelKey",
                                                                  "vb6_StatusBar_GetPanelKeyByKey");
                                       isComMarker_ = false; return lastExpr_; }
            if (memLower == "text")  { lastExpr_ = sbFinishByKey("vb6_StatusBar_GetPanelText",
                                                                  "vb6_StatusBar_GetPanelTextByKey");
                                       isComMarker_ = false; return lastExpr_; }
            // 账 #300: 这两个参数以前写的是**同一个名字**（都由 *ByKey 答）⇒ 数字下标那一形
            // 把整数递进了 `const wchar_t*` 槽, 真跑启动期 AV。数字/键两条各答各的。
            if (memLower == "index") { lastExpr_ = sbFinishByKey("vb6_StatusBar_GetPanelIndex",
                                                                  "vb6_StatusBar_GetPanelIndexByKey");
                                       isComMarker_ = false; return lastExpr_; }
            if (memLower == "width")        { lastExpr_ = sbGet("vb6_StatusBar_GetPanelWidth");
                                              isComMarker_ = false; return lastExpr_; }
            if (memLower == "minwidth")     { lastExpr_ = sbGet("vb6_StatusBar_GetPanelMinWidth");
                                              isComMarker_ = false; return lastExpr_; }
            if (memLower == "autosize")     { lastExpr_ = sbGet("vb6_StatusBar_GetPanelAutoSize");
                                              isComMarker_ = false; return lastExpr_; }
            if (memLower == "style")        { lastExpr_ = sbGet("vb6_StatusBar_GetPanelStyle");
                                              isComMarker_ = false; return lastExpr_; }
            if (memLower == "tooltiptext")  { lastExpr_ = sbGet("vb6_StatusBar_GetPanelToolTip");
                                              isComMarker_ = false; return lastExpr_; }
            // 账 #206 第二格: Panel.Left 与 Width 同源 (都是排版结果的投影)。语料里有两处
            // 按面板定位覆盖层的写法在问它, 而改前全仓 0 个出口。
            if (memLower == "left")         { lastExpr_ = sbGet("vb6_StatusBar_GetPanelLeft");
                                              isComMarker_ = false; return lastExpr_; }
        }
    }

    // C30-2: TabStrip 原生复刻 —— Tabs.Count / Tabs(i).Caption|Key / SelectedItem.Index。
    // objExpr 形如 `vb6_ComGetObjectProp(vb6_hwnd_TabStrip1, L"Tabs")`，带下标的还会跟一段
    // `(void*[]){vb6_ComPackInt(2)}`。tabStripHwndVarOfExpr 按 `vb6_hwnd_<名>` 子串认宿主。
    // ⚠ 必先判 L"Tabs"/L"SelectedItem"：TabStrip 的标量属性（MultiRow/ClientWidth/…）
    // 走 cgen_util_ctrl 的读表，这里若也认会两头打架（且分不出 Tabs(i).Index 与控件 Index）。
    {
        std::string memLower = memberName;
        std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
        std::string hwnd = tabStripHwndVarOfExpr(objExpr);
        const bool chainSel  = objExpr.find("L\"SelectedItem\"") != std::string::npos;
        const bool chainTabs = objExpr.find("L\"Tabs\"") != std::string::npos;
        if (!hwnd.empty() && (chainSel || chainTabs)) {
            // SelectedItem.Index：VB6 口径 = 当前选中页号（1 基），无选中页时为 0。
            // 这里不回退到 TCM_GETCURSEL 之外的东西 —— RTL 那侧已经就是它的直接投影。
            if (chainSel && memLower == "index") {
                lastExpr_ = "vb6_TabStrip_GetSelectedIndex((void*)" + hwnd + ")";
                isComMarker_ = false;
                return lastExpr_;
            }
            if (chainTabs) {
                if (memLower == "count") {
                    lastExpr_ = "vb6_TabStrip_TabsCount((void*)" + hwnd + ")";
                    isComMarker_ = false;
                    return lastExpr_;
                }
                // Tabs(i) / Tabs("Key") 的实参从参数包里抠（helper 一处答，pack 路径共用）。
                std::string keyLit;
                std::string idx = tabStripTabIndexArgOfExpr(objExpr, &keyLit);
                if (!keyLit.empty() && idx.empty()) {
                    idx = "vb6_TabStrip_GetTabIndexByKey((void*)" + hwnd
                        + ", (void*)(vb6_BSTR_FromStr(L\"" + keyLit + "\")))";
                }
                if (!idx.empty()) {
                    if (memLower == "caption") {
                        lastExpr_ = "vb6_TabStrip_GetTabCaption((void*)" + hwnd + ", " + idx + ")";
                        isComMarker_ = false;
                        return lastExpr_;
                    }
                    if (memLower == "key") {
                        lastExpr_ = "vb6_TabStrip_GetTabKey((void*)" + hwnd + ", " + idx + ")";
                        isComMarker_ = false;
                        return lastExpr_;
                    }
                    if (memLower == "index") {
                        // Tabs(i).Index 就是那个 i 本身（1 基），不需要问 RTL。
                        lastExpr_ = "((int32_t)(" + idx + "))";
                        isComMarker_ = false;
                        return lastExpr_;
                    }
                }
            }
        }
    }

    // P24-07: 早期绑定推断 — 利用TypeLib签名的returnType决策
    if (isEarlyBoundCom_ && earlyBoundSym_) {
        const Symbol* rawComSym = earlyBoundSym_;
        if (isRawVtableSymbol(rawComSym)) {
            ComSigView svRaw = comSigViewOf(rawComSym, memberName);
            std::string rawGet;
            bool rawNoArg = svRaw.isGet;
            if (!rawNoArg && svRaw.found && svRaw.sig) {
                rawNoArg = true;
                for (const auto& pR : svRaw.sig->params) {
                    if (!pR.isRetVal) { rawNoArg = false; break; }
                }
            }
            if (rawNoArg && emitRawVtableGetterExpr(rawComSym, objExpr, memberName, svRaw.sig, rawGet)) {
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                isComMarker_ = false;
                lastExpr_ = rawGet;
                return lastExpr_;
            }
        }
        isEarlyBoundCom_ = false;
        const Symbol* comSym = earlyBoundSym_;
        earlyBoundSym_ = nullptr;
        // 账 #245/§B94: 读表与档位选择都收在 comSigViewOf/comGetterExpr —— 只有确认的属性
        // getter 才按签名走带类型出口，put/method 那份签名一律不当属性读来解包。
        std::string getter = comGetterExpr(comSigViewOf(comSym, memberName), objExpr, memberName);
        if (!getter.empty()) {
            lastExpr_ = getter;
            isComMarker_ = false;
            return lastExpr_;
        }
    }
    isEarlyBoundCom_ = false;
    isComMarker_ = false;

    // 账 #305 §11.132: 接收者本身是「自有链读交回的那一枚」⇒ 先落成临时量，语句末收回。
    // 位置在**所有 recognizer 之后**：提了名会把 `L"Tabs"` / `vb6_hwnd_X` 这些线索带走。
    objExpr = hoistComRecvTemp(objExpr);

    std::string getPropArgs = objExpr + ", L\"" + memberName + "\"";

    // 账 #305 §11.140 (第一百五十八刀): 成员**声明为浮点档**、目标又是数值档 ⇒ 读口发 DoubleProp。
    //
    // 撞见的形态 (`.temp/k159/p1`, `Property Get D() As Double` = 1.5):
    //     n = o.D  →  vb6_ChkLong(vb6_FltToLng(vb6_ComGetIntProp(o, L"D")))
    // 读口按目标档 (Long) 发 IntProp，RTL 内 `VariantChangeType(…, VT_I4)` **当场截断**
    // (1.5 → 1)；consumer 那侧的 FltToLng 再圆也圆不回来 —— 真 VB6 是 CInt(1.5) = **2**。
    // 截断发生在读口，所以只能由读口让路：浮点档一律交回 double，取整留给 consumer
    // (与 §11.137 "已是 BSTR 的不再折" 同一个方向 —— 谁的型别谁说话)。
    // Variant/Object/LongPtr 三档不接管：它们要的不是数值宽度，改了就是另一种病。
    std::string unpackEff = unpackType;
    if (unpackEff == "Int" || unpackEff == "Long" || unpackEff == "Boolean"
        || unpackEff == "Double" || unpackEff == "Single") {
        const Symbol* ms140 = symTab_.lookupModule(memberName);
        if (ms140 && (ms140->type == Vb6Type::Double || ms140->type == Vb6Type::Single
                      || ms140->type == Vb6Type::Currency || ms140->type == Vb6Type::Date)) {
            unpackEff = "Double";
        }
        // 声明为 **String** 的成员不在这条里：读口若改成 BSTR，consumer 各站并不会折数
        // (实测 `n = o.S` 变成 `vb6_ChkLong(<BSTR>)` —— 指针当整数，运行期报 6)。
        // 那一族要 consumer 侧配合，另开一刀。
    }

    if (unpackEff == "BSTR") {
        lastExpr_ = "vb6_ComGetStringProp(" + getPropArgs + ")";
    } else if (unpackEff == "LongPtr") {
        lastExpr_ = "vb6_ComGetLongPtrProp(" + getPropArgs + ")";
    } else if (unpackEff == "Int" || unpackEff == "Long" || unpackEff == "Boolean") {
        lastExpr_ = "vb6_ComGetIntProp(" + getPropArgs + ")";
    } else if (unpackEff == "Double" || unpackEff == "Single") {
        lastExpr_ = "vb6_ComGetDoubleProp(" + getPropArgs + ")";
    } else if (unpackEff == "Object") {
        lastExpr_ = "vb6_ComGetObjectProp(" + getPropArgs + ")";
    } else if (unpackEff == "Variant") {
        // P24-02: COM属性返回原生VARIANT(如dic.Keys/dic.Items返回SAFEARRAY)
        lastExpr_ = "vb6_VariantFromComResult(vb6_ComCall(" + objExpr + ", L\"" + memberName + "\", NULL, 0))";
    } else {
        // 默认: BSTR解封 (最通用, COM VARIANT → BSTR自动转换)
        lastExpr_ = "vb6_ComGetStringProp(" + getPropArgs + ")";
    }
    // 账 #305 新账 #474 站F (第一百七十八刀): 上面那一档是**按目标**答的晚绑定；接收者是一枚
    // legacy 接口视图时它把值结构体塞进 helper 首枚 `void*` 槽 = cl C2172 (With 内外同红)。
    // 只问一次、形状交回视图那一族的主人；不同型 (含对象档/带实参的属性) 一律保留本处那一发。
    {
        std::string viewRead = legacyViewGetterReadExpr(objExpr, memberName, lastExpr_);
        if (viewRead.empty()) {
            // 账 #305 第二百一十刀 S1: 同一个接收者的**新式**那一档（视图 = `vb6_ivref_<I>*` 薄指针）
            // 从前整条没问 ⇒ VbEclipse 实测 70 处属性读把视图当 IDispatch 交出去，编得过、跑起来恒 0。
            viewRead = ivrefViewGetterReadExpr(objExpr, memberName, lastExpr_);
        }
        if (!viewRead.empty()) lastExpr_ = viewRead;
    }
    return lastExpr_;
}


// Fix 092m: 目标类字段类型 → COM 解包类型 hint (见 cgen.hpp 声明注释).
// 从当前模块作用域的 Class 符号 (跨模块 external Class 已由 driver 拷贝该表) 取
// memberFieldTypes[字段名] 并映射; 任何缺失都回退 "BSTR" (comGetStringProp 最通用,
// 与 Fix 092m 之前的默认行为一致, 不引入回归).
std::string CCodeGen::classFieldComUnpackHint(const std::string& className,
                                              const std::string& memberName) const {
    // Fix 110g: RTL 宿主 Font 结构 (vb6_ComIface_Font / vb6_cls_StdFont, 见
    // rtl/core/vb6rtl/vb6rtl_userctl.h) 不在符号表里 —— `With UserControl.Font`
    // 的字段写 (Charts 2020 各 UserControl 的 Property Set Font) 走本 helper 时
    // 全部回退 "BSTR" → `.Size = vb6_ComGetStringProp(...)` 把 wchar_t* 赋给
    // float (C2440), `.Bold` 同理. 按该结构的真实成员类型给出解包类型.
    {
        const std::string cls = Symbol::toLower(className);
        if (cls == "stdfont" || cls == "font" || cls == "vb6_cls_stdfont"
            || cls == "vb6_comiface_font") {
            const std::string fld = Symbol::toLower(memberName);
            if (fld == "name") return "BSTR";
            if (fld == "size") return "Double";
            if (fld == "bold" || fld == "italic" || fld == "underline"
                || fld == "strikethrough" || fld == "weight" || fld == "charset") {
                return "Long";
            }
        }
    }
    if (className.empty() || !symTab_.moduleScope()) return "BSTR";
    const std::string want = Symbol::toLower(className);
    const std::string fld = Symbol::toLower(memberName);
    for (const auto& kv : symTab_.moduleScope()->symbols()) {
        const Symbol* cs = kv.second.get();
        if (!cs || cs->kind != SymbolKind::Class) continue;
        if (Symbol::toLower(cs->name) != want) continue;
        auto it = cs->P().memberFieldTypes.find(fld);
        if (it == cs->P().memberFieldTypes.end()) return "BSTR";
        const std::string tn = Symbol::toLower(it->second);
        if (tn == "string") return "BSTR";
        if (tn == "long" || tn == "integer" || tn == "boolean" || tn == "byte") return "Long";
        if (tn == "single" || tn == "double" || tn == "date" || tn == "currency") return "Double";
        if (tn == "object") return "Object";
        if (tn == "variant" || tn == "var") return "Variant";
        // 命名类型 (项目类/UDT) → 对象解包; 未知名字回退 BSTR
        return symTab_.lookup(it->second) ? "Object" : "BSTR";
    }
    return "BSTR";
}


// Fix 092p: 类数据字段名规范化 (见 cgen.hpp 声明注释).
std::string CCodeGen::canonicalClassFieldName(const std::string& className,
                                              const std::string& memberName) const {
    if (className.empty() || !symTab_.moduleScope()) return memberName;
    const std::string want = Symbol::toLower(className);
    const std::string fld = Symbol::toLower(memberName);
    for (const auto& kv : symTab_.moduleScope()->symbols()) {
        const Symbol* cs = kv.second.get();
        if (!cs || cs->kind != SymbolKind::Class) continue;
        if (Symbol::toLower(cs->name) != want
            && Symbol::toLower(cs->sourceModule) != want) continue;
        auto it = cs->P().memberFieldNames.find(fld);
        return (it != cs->P().memberFieldNames.end()) ? it->second : memberName;
    }
    return memberName;
}


// 成员名规范化 (旧 Fix <vbeclipse> 的独立小表并入本表): RTL 符号名是手写约定
// (vb6_UserControl_hDC), VB6 源码拼写可以不同 (`UserControl.hDc`), 而 C 大小写
// 敏感 → C2065 (ucButton.ctl:64 / ucCaption.ctl:119 / ucTab.ctl:92 实测写 hDc)。
// 表中无此项 (非宿主伪对象 / 本表刻意不收的成员) 时原样返回。
std::string CCodeGen::canonicalHostPseudoMember(const std::string& pseudoObj,
                                                const std::string& memberName) const {
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    return r ? std::string(r->rtl) : memberName;
}

// 账 #278 §B120: 宿主伪成员的 RTL 全局符号 `vb6_<对象>_<成员>` **只在这里装配一次**。
// 从前这句在三处各拼一遍 (With 块 / 赋值 / 裸名)，每抄一次就多一个权威：第十刀修掉的
// `vb6_PropertyPage_hwnd` 就是其中一份抄错大小写的 (RTL 两枚都定义了，所以它编得过，只是编向
// 另一枚全局)。对象那一段与成员那一段现在都出自那张表；表里没有这一行时按源码成员名发
// (与改前逐字节一致，不新增也不撤销任何 C2065)。名字不是宿主伪对象时交回空串 —— 三个调用点
// 都先过了 hostPseudoIsObject 那道闸，空串意味着接线错了，不是运行期会遇到的输入。
std::string CCodeGen::hostPseudoRtlSymbol(const std::string& pseudoObj,
                                          const std::string& memberName) const {
    std::string objSym;
    if (!hostPseudoObjectSymbol(pseudoObj, objSym)) return std::string();
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    /* 账 #305 第373刀: `UserControl.ContainedControls` 是**实例绑定**的集合 —— 它答的是
       "这一枚 UC 里装了哪些子控件", 而表里那一行的旧答复 (进程级单例) formHwnd 恒 0,
       真正取子控件时由 vb6_uc_controlsForm 回落到 vb6_ucCurrent。

       病: 四份 .ctl 的 `Property Get ContainedControls` 体都是
       `Set ContainedControls = UserControl.ContainedControls`; 另一对象 (CbrBand, 普通 .cls)
       调 `ShadowCoolBar.ContainedControls` 时 vb6_ucCurrent 是**调用方**的实例 ⇒ 集合按
       别人的宿主窗口收集 ⇒ CbrBand.Child 按名找不到 Command4/CheckBoxW1 (ComCtlsDemo 两个
       band 的子控件不显示)。探针与机制见 ai/probes/c2197_propset/README.md 第373刀。

       所以这一格不走 `vb6_<对象>_<成员>` 那条契约, 而是把**接收者**递进 RTL:
       RTL 侧 vb6_UC_ContainedControls(void* self) 从 self 派生归属窗口 (uc_controls.c),
       self 给不出窗口时才回落 vb6_ucCurrent (与改前一字不差的老口径)。
       `me` 的可得性: 本符号只在 .ctl/.pag 的实例方法体内被引用 —— 与同一份产物开头
       vb6_UserControl_ScaleWidth 那批 `#define ... ((void*)me)` 同一个前提。 */
    if (r && hostPseudoLower(r->obj) == "usercontrol"
        && hostPseudoLower(r->name) == "containedcontrols") {
        return "vb6_UC_ContainedControls((void*)me)";
    }
    // VB6: Windowless UserControl 的 UserControl.hWnd 返回 0；C3 的 UC 实现上恒有宿主子窗。
    // 源码读走 visible 码头（按 desc->windowless 判），RTL/生成码内部仍用 vb6_UserControl_hWnd。
    if (r && hostPseudoLower(r->obj) == "usercontrol"
        && hostPseudoLower(r->name) == "hwnd") {
        return "vb6_UC_VisibleHwnd()";
    }
    return "vb6_" + objSym + "_" + cIdent(r ? r->rtl : memberName);
}

// 账 #305 第二百六十一刀「甲」: With 接收者是宿主伪对象时, 体内成员有两档的答案
// 住在**宿主伪对象通道**而不是晚绑定 —— 但发码侧以前一律打 COM 标记, 那张表压根没被问到。
// 这两句就是「哪两档该改道」的唯一答案, 由 `visit(WithMemberExpr&)` 消费。
//
// ① `.Extender` → Extender 那一档的**对象地址**。运行期认这个地址的是
//    `vb6_UC_IsExtender` (只比 `&vb6_UserControl_Extender` 一枚), 晚绑定出口据此把成员
//    读写岔进 `vb6_UC_ExtenderField` 那条 per-instance 通道 ⇒ 折成地址以后,
//    `With UserControl` 里的 `.Extender.Width` 与 `With UserControl.Extender` 里的
//    `.Width` 落进**同一个答复** (写侧 Fix 294 一直在发这枚地址, 读侧以前发的是
//    `vb6_ComGetObjectProp(宿主句柄, L"Extender")` —— 宿主模型答不出 Extender ⇒ NULL,
//    262 刀量到 18 条 GetProp "Extender" 与 5 条下游的 ComCall "Move" 全在这一格)。
//    ⚠ 刻意不含 Ambient: `vb6_UserControl_Ambient` 也是结构体值, 但**没有任何出口认它的
//    地址** ⇒ 折成地址只是把「宿主模型答不出」换成「晚绑定出口答不出」(还会新计一条
//    LATEBIND_MISS), 换个地方漏而已。那条缺口单独记在台账, 本刀不掩。
bool CCodeGen::hostPseudoExtenderObjExpr(const std::string& pseudoObj,
                                         const std::string& memberName,
                                         std::string& outExpr) const {
    outExpr.clear();
    if (pseudoObj.empty()) return false;
    if (!hostPseudoFind(pseudoObj, memberName)) return false;
    const std::string sym = hostPseudoRtlSymbol(pseudoObj, memberName);
    if (sym != "vb6_UserControl_Extender") return false;
    outExpr = "(&" + sym + ")";
    return true;
}

// ② ScaleX / ScaleY → RTL 那两枚**不吃接收者**的换算入口 (`vb6_UserControl_ScaleX/Y`
//    是 `_Generic` 宏, 转手到 `vb6_ScaleUnitX/Y` —— 账 #196 第三条把它收成四处接收者
//    共用的唯一实现)。这一档以前发成 `vb6_ComCall(宿主句柄, L"ScaleY", …)`, 而宿主模型
//    的 Call 表里没有 ScaleX/ScaleY 那两行 ⇒ 262 刀量到 ScaleX ×2 + ScaleY ×5, 全回 0。
//    与控件那半 (账 #196/#192 的 `controlScaleMethod`) 同一形状: 交**裸名** +
//    **清空 pendingChainObj_** —— 换算不吃接收者, 只吃那两个显式的 from/to 参数
//    (留着 this 反而会被调用点前置成第一个实参)。
//    ⚠ 名单只有这两枚, 不是「凡是 HPF_BARE|HPF_METHOD 都改道」: 同档还有
//    AsyncRead / PropertyChanged / SelectedControls 三行, 它们没有实测缺口, 而
//    AsyncRead 的 VB6 实参是 5 格、RTL 声明是 4 格 —— 改道会把一条静默空转换成
//    cl C2198 硬错误 (不对称的红, 本线踩过)。那三行留给「RTL 形参表 arity」那一账。
bool CCodeGen::hostPseudoScaleCall(const std::string& pseudoObj,
                                   const std::string& memberName,
                                   std::string& outCallee) const {
    outCallee.clear();
    if (pseudoObj.empty()) return false;
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    if (!r || !(r->flags & HPF_METHOD)) return false;
    const std::string n = hostPseudoLower(r->name);
    if (n != "scalex" && n != "scaley") return false;
    outCallee = hostPseudoRtlSymbol(pseudoObj, memberName);
    return !outCallee.empty();
}

// Fix 296 / 4a: `Extender.<成员>` 作**右值**时的实例感知读入口 —— 写侧 (3a) 的镜像。
//
// 通道 (vb6_UC_ExtenderField) 已经改指 `vb6_UCRec.ext*`, 而读侧发的一直是裸全局
// `vb6_Extender_X` —— push/pop 把它同步着, 于是 getter 读到的是副本而不是当前实例记录。
// ComCtlsDemo 实测 333 处 Property Get 返回槽走的是这枚副本。
//
// 闸门照 3a 的形状: 判**发射符号的前缀**, 不判 hostPseudoBareName(它不覆盖 Extender
// 成员, 拿它当闸门会静默一个都匹配不到 —— 3a 的第一版就这么踩过, 生成码 bare=9 new=0)。
// 符号后缀正是表里那一行的 rtl 列 (hostPseudoRtlSymbol 拼的就是它), 故按 rtl 反查,
// 而不是按 VB6 拼写反查 —— `vb6_Default` 那行 name/rtl 本来就是两种拼法。
//
// 两个入口而不是一个: 读要参与算术与字符串表达式, void* getter 会逼每个调用点写强制转换。
// 数值/字符串的选择只问表里那一行的类型 (kind 约定 0=BSTR / 2=int16 / 3=int32, 见
// vb6_UC_ExtenderField); `Unknown` 的行 (对象成员 Container/DragIcon、方法行
// Drag/SetFocus/ZOrder) 刻意原样返回 —— 两个入口都不递对象与句柄, 硬换会把 void* 槽
// 接成 int32_t。Container/DragIcon 属另一笔账, 本轮不碰。
std::string CCodeGen::extenderMemberReadExpr(const std::string& rtlSymbol) const {
    if (rtlSymbol.rfind("vb6_Extender_", 0) != 0) return rtlSymbol;
    const std::string suffix = rtlSymbol.substr(std::string("vb6_Extender_").size());
    if (suffix.empty()) return rtlSymbol;
    for (const HostPseudoRow& r : kHostPseudoRows) {
        if (hostPseudoLower(r.obj) != "extender") continue;
        if (hostPseudoLower(r.rtl) != hostPseudoLower(suffix)) continue;
        /* Fix 296 / 3b 最后一格: 表里 type=Unknown 的行分**两种**, 不能只看 type ——
           Drag/SetFocus/ZOrder 是 HPF_METHOD, 是**调用**不是读 (换过去会发成一个没人
           接收的 getter 调用); Container/DragIcon 才是对象成员, 换道到对象入口。
           少了这道方法行闸, 三个方法会跟着对象成员一起被换掉。 */
        if (r.flags & HPF_METHOD) return rtlSymbol;
        const char* dock296;
        if (r.type == Vb6Type::String)          dock296 = "vb6_UC_GetExtenderMemberStr";
        else if (r.type == Vb6Type::Unknown)    dock296 = "vb6_UC_GetExtenderMemberObj";
        else                                    dock296 = "vb6_UC_GetExtenderMemberNum";
        return std::string(dock296) + "(L\"" + escapeWideCString(r.rtl) + "\")";
    }
    return rtlSymbol;
}

// "这个名字是不是宿主伪对象"由那张表答 (这一句从前在发码侧抄了五份)。
bool CCodeGen::hostPseudoIsObject(const std::string& name) const {
    return hostPseudoObjectKnown(name);
}
// 账 #305 第二百九十二刀: With 体内的属性写能否走"直接赋值 RTL 全局"那一档。
// 判据与理由都写在 host_pseudo.hpp 的 hostPseudoHasScalarRow 上。
bool CCodeGen::hostPseudoHasScalarRow(const std::string& pseudoObj,
                                      const std::string& memberName) const {
    return vb6c3::hostPseudoHasScalarRow(pseudoObj, memberName);
}

// 裸名能不能解析成宿主伪成员 (.ctl/.pag 里直接写 hDC / ScaleWidth / Changed …)。
bool CCodeGen::hostPseudoBareName(const std::string& pseudoObj,
                                  const std::string& memberName,
                                  std::string& outRtlName) const {
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    if (!r || !(r->flags & HPF_BARE)) return false;
    outRtlName = r->rtl;
    return true;
}

// b938: 裸 LHS 标识符改写成宿主伪成员的总闸门 — 与 IdentifierExpr 发码的门同口径。
// 特别要保住本模块自己的属性/返回槽（`Property Get Picture` 里的 `Set Picture = m_P`），
// 不能被刚登记进表的 UserControl.Picture 抢走；同时照 Fix 110u 抹掉别类外泄成员。
bool CCodeGen::designerBareHostPseudoTarget(const std::string& bareLower,
                                             std::string& outRtlSymbol) const {
    if (!isDesignerModule_ || knownLocalVars_.count(bareLower)) return false;
    const std::string hostObj = isPropertyPageDesigner_ ? "PropertyPage" : "UserControl";
    std::string rtlBare;
    if (!hostPseudoBareName(hostObj, bareLower, rtlBare)) return false;
    // currentReturnVar_ 只在本过程是 Function/PropertyGet 时非空，与发码侧返回槽同口径。
    if (currentProc_ && !currentReturnVar_.empty()
        && Symbol::toLower(currentProc_->name) == bareLower) {
        return false;
    }
    Symbol* sym = symTab_.lookupModule(bareLower);
    if (sym && sym->isExternal && !sym->sourceModule.empty()
        && Symbol::toLower(sym->sourceModule) != Symbol::toLower(moduleName_)) {
        Symbol* srcModSym = symTab_.lookupModule(sym->sourceModule);
        if (srcModSym && srcModSym->kind == SymbolKind::Class) sym = nullptr;
    }
    if (sym) return false;
    outRtlSymbol = hostPseudoRtlSymbol(hostObj, bareLower);
    return true;
}

// .ctl/.pag 里**裸写**的宿主伪对象方法 (Cls / Refresh / OLEDrag / Size …)。
// 表里这些行只带 HPF_METHOD —— 裸名那一路 (hostPseudoBareName) 要求 HPF_BARE,
// 于是旧代码落到"发射裸标识符"兜底 ⇒ `Cls()` ⇒ LNK2019 `_Cls`
// (ucTreeView ucTreeViewPlus.ctl:1408 `Cls`)。名字仍出自同一张表, 不另抄清单。
bool CCodeGen::hostPseudoMethodRtlName(const std::string& pseudoObj,
                                       const std::string& memberName,
                                       std::string& outRtlName) const {
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    if (!r || !(r->flags & HPF_METHOD) || (r->flags & HPF_BARE)) return false;
    outRtlName = r->rtl;
    return true;
}

// 按值读时的类型答案。requireBare=true 用于**裸名**那一路 —— 必须与发射侧同口径
// (都认 HPF_BARE), 否则类型 oracle 会给一个发射时根本解析不出宿主符号的名字,
// 那正是"两条路答不一样"的起源。方法成员与对象成员 (Unknown) 一律不答。
bool CCodeGen::hostPseudoValueType(const std::string& pseudoObj,
                                   const std::string& memberName,
                                   Vb6Type& outType, bool requireBare) const {
    const HostPseudoRow* r = hostPseudoFind(pseudoObj, memberName);
    if (!r) return false;
    if (requireBare && !(r->flags & HPF_BARE)) return false;
    if (r->flags & HPF_METHOD) return false;
    if (r->type == Vb6Type::Unknown) return false;
    outType = r->type;
    return true;
}

// 赋值时 RHS 是 Variant 要不要先拆成数值。口径 = 目标槽是**整数** (Long/Boolean):
// 指针/对象成员 (LongPtr/Unknown) 不拆, 与改动前那份名单一致 —— 今天往 hDC/hWnd
// 这类句柄槽写 Variant 的写法在 VB6 里并不存在, 拆成 int32 反而会把指针截断。
// 字符串成员也不拆 (BSTR 槽直传)。
bool CCodeGen::hostPseudoIsNumeric(const std::string& pseudoObj,
                                   const std::string& memberName) const {
    Vb6Type t = Vb6Type::Unknown;
    if (!hostPseudoValueType(pseudoObj, memberName, t, false)) return false;
    return t == Vb6Type::Long || t == Vb6Type::Boolean
        || t == Vb6Type::Integer || t == Vb6Type::Byte;
}


// Fix 093a: 当前类是否声明了同名成员字段 — 裸标识符赋值 (`field = value`) 时,
// 本类字段优先于从全局符号表捡到的外部同名 Property Let/Set (VB6 里同一类中
// 字段与属性不可能同名). 典型: cClientCallback.cls 的 `recvBuffer = data`
// (recvBuffer 是本类 Public 字段) 被误命中 cWinsock 的 Property Let RecvBuffer,
// 生成 vb6_cWinsock_prop_let_recvBuffer((void*)me, ...) → LNK2019.
bool CCodeGen::isOwnClassField(const std::string& memberName) const {
    if (!isClassModule_ || moduleName_.empty() || !symTab_.moduleScope()) return false;
    const std::string want = Symbol::toLower(moduleName_);
    const std::string fld = Symbol::toLower(memberName);
    for (const auto& kv : symTab_.moduleScope()->symbols()) {
        const Symbol* cs = kv.second.get();
        if (!cs || cs->kind != SymbolKind::Class) continue;
        if (Symbol::toLower(cs->name) != want
            && Symbol::toLower(cs->sourceModule) != want) continue;
        return cs->P().memberFieldNames.count(fld) > 0;
    }
    return false;
}


// Fix 093a: 类成员(方法/属性)名规范化 — VB6 大小写不敏感, 类内声明与调用点拼写
// 可能不同 (类里声明 `Count` 而调用点写 `count`; 或类里是 `test` 调用点写 `Test`),
// 而 C 符号大小写敏感: 生成的函数名与类定义不一致 → LNK2019. 以 Class 符号
// memberNames 中的声明拼写为准 (与 cIdent 规范化类名同理). 表中无此项时原样返回.
std::string CCodeGen::canonicalClassMemberName(const std::string& className,
                                               const std::string& memberName) const {
    if (className.empty() || !symTab_.moduleScope()) return memberName;
    const std::string want = Symbol::toLower(className);
    const std::string mem = Symbol::toLower(memberName);
    // 先问真实过程符号: Class 符号的 memberNames 同时收录设计期扩展属性
    // (如 UserControl 的 `BeginProperty TABFONT` 全大写), 同一成员大小写
    // 可能有两条; 过程定义符号的拼写才是生成函数名用的那一个。
    for (const auto& kv : symTab_.moduleScope()->symbols()) {
        const Symbol* ps = kv.second.get();
        if (!ps || ps->lowerName != mem) continue;
        if (ps->kind != SymbolKind::Sub && ps->kind != SymbolKind::Function
            && !isPropertyKind(ps->kind)) continue;
        const bool sameClass = ps->isExternal
            ? (Symbol::toLower(ps->sourceModule) == want)
            : (!isClassModule_ ? false : Symbol::toLower(moduleName_) == want);
        if (sameClass) return ps->name;
    }
    for (const auto& kv : symTab_.moduleScope()->symbols()) {
        const Symbol* cs = kv.second.get();
        if (!cs || cs->kind != SymbolKind::Class) continue;
        if (Symbol::toLower(cs->name) != want
            && Symbol::toLower(cs->sourceModule) != want) continue;
        for (const auto& mn : cs->P().memberNames) {
            if (Symbol::toLower(mn) == mem) return mn;
        }
        return memberName;
    }
    return memberName;
}


std::string CCodeGen::comPackExpr(Expr& expr) {
    if (std::getenv("C3_DBG_ST") && expr.kind == ASTNodeKind::IdentifierExpr
        && (Symbol::toLower(static_cast<IdentifierExpr&>(expr).name) == "propertygridtheme"
            || Symbol::toLower(static_cast<IdentifierExpr&>(expr).name) == "taskpaneltheme")) {
        std::cerr << "[ST-PACK2] " << static_cast<IdentifierExpr&>(expr).name << std::endl;
    }    // Fix <vbeclipse>: **UDT (Type ... End Type) 实参**必须走字节数组编组。
    // `m_Rect As RECT` 传给 COM 方法时, inferExprType 推不出标量类型 → 落
    // default 分支 → vb6_ComPackInt(me->m_Rect) → C2440 "无法从 vb6_type_RECT
    // 转换为 int32_t" (ucSplitBar.ctl:149 `.SplitterMouseDown UserControl.hWnd,
    // m_Rect, x, y`)。
    //
    // 判据用 inferUdtTypeOfExpr (而非 inferExprType): 它查 knownUdtVars_ 与 UDT
    // 成员表, 能认出 "这是一个 UDT 结构体值"。
    //
    // ⚠ 这里只返回**函数名** (本函数的契约), 实参由各调用点自己拼 —— 所以走
    // 宏: vb6_ComPackUdt(x) 内部自己做 &x 与 sizeof(x)。先前试图在返回串里嵌
    // 实参 (lastExprOrSelf_) 是错的方向: 那样 10+ 个调用点会各拼一次实参。
    if (inferUdtTypeOfExpr(expr).rfind("vb6_type_", 0) == 0) return "vb6_ComPackUdt";

    // Fix 110p: 标识符的 C 层跟踪集合优先于 inferExprType. 声明为 Collection/Object
    // 的变量 (C 类型 void*) 会被 inferExprType 误判为 Double → 生成
    // vb6_ComPackDouble(void*) → C2440. 实测 Charts 2020 Form2.frm 524:
    //   ucTreeMaps1.AddLineSeries vbNullString, vbBlue, Value, Lables
    //   (Value / Lables As Collection) → vb6_ComPackDouble(Value) 等.
    if (expr.kind == ASTNodeKind::IdentifierExpr) {
        auto& id = static_cast<IdentifierExpr&>(expr);
        std::string lower = id.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        // 账 #256: 裸控件名在发码那条路上会被**折成默认属性读数**（一枚标量/BSTR），
        // 而 inferExprType 与 knownObjectVars_ 对这个名字都答 Object ⇒ 以前一路走到
        // 下面的 ComPackObject：`vb6_ComPackObject(vb6_GetControlText(...))` 把 BSTR 当
        // IDispatch 装进 VT_DISPATCH，栈上 VARIANT 收尾无条件 Release ⇒ 按 BSTR 头几字节
        // 解 vtable = 0xC0000005（实测 `coll.Add txtA, "k1"`，探针 .build/p256 两架构同崩）。
        // 现在打包与折叠问同一条出口 ctrlDefaultPropOf ⇒ 装箱档跟着**实际交出的值**走。
        // 这一问必须排在下面那串"已知变量型"之前：控件名同时登记在 knownObjectVars_ 里
        // （实测：把它放在那串之后，这一格一条都不变）。反过来的担心是"局部变量与控件同名"
        // —— knownFormControls_ 只由 .frm 的控件清单填，永远不含用户变量；真同名的话
        // 发码走的是变量那条路，而打包会按默认属性的型装 ⇒ 编译期 C2440 响，不会静默错值。
        // 刻意只接管能明确映射的那几型：Picture（PictureBox / Image 的默认属性）在 defaultPropType
        // 里答 Unknown ⇒ 继续走今天那条 ComPackObject 路（那本来就是个对象，装箱成对象是对的），
        // 本刀不动它。
        {
            CtrlDefaultProp fold256 = ctrlDefaultPropOf(lower);
            if (fold256.folds) {
                // 折叠值那六档 → 晚绑定打包器: 问**唯一**那一问 (comPackFnForDefaultPropType),
                // 不在这里自己 switch 一份 (答案与 UC 默认属性写那一腿必须一致)。
                std::string packFold = comPackFnForDefaultPropType(fold256.valueType);
                if (!packFold.empty()) return packFold;
            }
        }
        // 账 #305 §B159 (第五十刀): **数组本体当 COM 实参** —— 这一问必须排在下面那串「已知变量型」
        // 之前, 因为模块级数组同时登记在 knownLongVars_/knownBstrVars_ 里, 按它们打包交出去的是
        // 描述符**指针**的标量档。实测 (探针 .build/k50probe, Scripting.Dictionary 写后读回,
        // x64/x86 两台同形):
        //   mL() As Long      -> vt=3 "Long"    (指针折进 int32, x64 连高位都丢)
        //   mBy() As Byte     -> vt=3 "Long"
        //   mFx(1 To 3) As Long -> vt=3 "Long"
        //   mSt() As String   -> vt=8 "String"  (描述符指针被当 BSTR 交给 SysAllocString = 越界读)
        // 而 VB6 交的是 8192|元素码 的一枚真 SAFEARRAY。改交 vb6_ComPackValue(载体指针): _Generic 认
        // vb6_SafeArray1D* 那一档 (第四十六刀的载体出口, 标签问描述符自己), 真数组由
        // vb6_VariantPackBorrow 的数组臂现造。局部动态数组今天已经落 ComPackValue, 实测读数
        // 0/"Empty" —— 它缺的是运行期那一臂, 不是这里的分派。
        // ⚠ 只接管**声明成一维**的载体: vb6_VariantFromValue 那张 _Generic 没有 vb6_SafeArrayND*
        //   那一档, 二维载体进去会落 default = vb6_VariantObject ⇒ 对端 Release 一枚描述符 = 野 Release
        //   堆损坏 (账 #256 §B85 同形)。那一格归 §B151, 补法是给 _Generic 加 ND 档, 不是在这里绕。
        if (isArrayCarrierArgName(lower, id.name)) {
            auto it50 = arrayDimCounts_.find(lower);
            if (it50 != arrayDimCounts_.end() && it50->second <= 1) return "vb6_ComPackValue";
        }
        // 账 #305 第三百三十九刀: 跨模块注入的**标量全局** (Definitions.bas 的
        // , 消费侧 frmMain) —— 前端在消费模块
        // 没解析到 (警告 VB3001), 该名又不在任何 known*Vars_ 表里 ⇒ inferExprType
        // 答 Object ⇒ 发 vb6_ComPackObject(int32 全局) ⇒ 运行期对整数 AddRef ⇒
        // 0xD 处 AV (GUISample CommandBars_Update 事件里的
        //  实测)。
        // 按符号声明 的类型名打包。
        {
            Symbol* cmSym339 = symTab_.lookupModule(id.name);
            if (!cmSym339) cmSym339 = symTab_.lookup(id.name);
            if (std::getenv("C3_DBG_ST")) { if (cmSym339) std::cerr << "[ST-PACK3] " << id.name << " kind=" << (int)cmSym339->kind << " vtn=[" << cmSym339->variableTypeName << "] type=" << (int)cmSym339->type << std::endl; else std::cerr << "[ST-PACK3] " << id.name << " NOSYM" << std::endl; }
            if (cmSym339 && cmSym339->kind == SymbolKind::Variable
                && !cmSym339->variableTypeName.empty() && !cmSym339->isArray) {
                const std::string vt339 = Symbol::toLower(cmSym339->variableTypeName);
                if (vt339 == "longptr") return "vb6_ComPackLongPtr";
                if (vt339 == "long" || vt339 == "integer" || vt339 == "byte"
                    || vt339 == "boolean") return "vb6_ComPackInt";
                // typelib 枚举 (As XTPPropertyGridVisualTheme) —— VB6 枚举一律是
                // 32 位值; 符号 type 被填成 Object (枚举类型名在前端不可解析), 但
                // 声明侧 C 类型是 int32_t (Definitions.h extern int32_t)。查得到
                // EnumType/枚举成员符号即按 Long 打包。
                {
                    Symbol* enSym339 = lookupModuleDotted(cmSym339->variableTypeName);
                    if (!enSym339) enSym339 = symTab_.lookupModule(cmSym339->variableTypeName);
                    if (!enSym339) enSym339 = symTab_.lookup(cmSym339->variableTypeName);
                    if (std::getenv("C3_DBG_ST")) { std::cerr << "[ST-PACK4] enum " << cmSym339->variableTypeName << " -> " << (enSym339 ? (int)enSym339->kind : -1) << std::endl; }
                    if (enSym339 && enSym339->kind == SymbolKind::EnumType) return "vb6_ComPackInt";
                }
                if (vt339 == "double" || vt339 == "single" || vt339 == "currency") return "vb6_ComPackDouble";
                if (vt339 == "string") return "vb6_ComPackBSTR";
            }

        // 第十九刀 (b720): **窗体默认实例当晚绑定实参** —— 必须按对象打包。
        // 发码站 (cgen_expr_ident_symbol.inc:59) 对窗体名交出的是
        // `vb6_form_hwnd_<F>()`, 一枚**裸 HWND** (void*)。而 inferExprType 对窗体名
        // 答 Variant (符号表里它是 Module 不是 Variable, 也不在任何 known*Vars_ 里)
        // ⇒ 这里选 vb6_ComPackValue ⇒ 宏转 vb6_VariantFromValue 的 _Generic 落
        // default = vb6_VariantObject ⇒ vt=VT_DISPATCH、pdispVal=裸 HWND,
        // **不包宿主包装器**。接收者是宿主对象时 ComCallRcv 走宿主分岔, 收尾
        // ComDropPackedHostArgs 只认 Vb6HostWrap (vb6_UC_IsHostWrap), 认不得裸 HWND
        // ⇒ 落 ComDropPackedOne 的 VariantClear ⇒ OLEAUT32 拿 HWND 当 vtable
        // 解引用 = 0xC0000005。
        // 实测 PhotoDemon Interface.bas:1246 `dialogForm.Show dialogModality, FormMain`
        // (probe 冒烟 48178934968: arg1 vt=9 ptr=000400B6 isHostWrap=0 isHostObj=1,
        //  av read target=0x400b6 与 FormMain.hWnd 逐位相同; POST-Show 未打印)。
        // 判据问**既有单一权威** knownFormModuleNames_ —— 与发码站、Unload/Load
        // 实参守卫 (cgen_expr_call_arg_variant.inc:672) 同一张表, 不新造表;
        // 守卫逐字镜像发码站 (含 lower != knownFormName_ 那一半)。
        // 改交 vb6_ComPackObject: 它对宿主对象现造 Vb6HostWrap (真 IDispatch),
        // 收尾认得 ⇒ 只 free 结构体, 与 ShowCustomPopup 的 parentForm 同形。
        if (knownFormModuleNames_.count(lower) && lower != knownFormName_)
            return "vb6_ComPackObject";

        // Fix 110v: knownVariantVars_ 先于 knownObjectVars_ 判定. `Dim Value As Variant`
        // 的局部变量在 For Each 语境下同时被登记进 knownObjectVars_ (旧代码把
        // For-Each 元素一律当对象), 使 Variant 变量走 vb6_ComPackObject →
        // C2172 "实参不是指针" (Form2.c 375: NewCollection.Add Value).
        // vb6_ComPackValue 是 _Generic 路由宏 (VARIANT→identity / void*→Object),
        // 对两种情况都正确, 因此优先它是安全的.
        if (knownVariantVars_.count(lower)) return "vb6_ComPackValue";
        if (knownObjectVars_.count(lower)) return "vb6_ComPackObject";
        if (knownTypedComVars_.count(lower)) return "vb6_ComPackObject";  // Fix 160-com-byref: 早期绑定COM变量也是对象 (void*/接口指针), 按对象打包
        if (knownBstrVars_.count(lower)) return "vb6_ComPackBSTR";
        if (knownDoubleVars_.count(lower)) return "vb6_ComPackDouble";
        if (knownLongPtrVars_.count(lower)) return "vb6_ComPackLongPtr";
        if (knownLongVars_.count(lower)) return "vb6_ComPackInt";
        }
    }
    // ExeComBridge 03: 本工程类的 `New <类>` 实参.
    //   cgen_expr.cpp visit(NewExpr) 对它生成裸实例指针 (vb6_cls_X_New()); 通用
    //   打包 (vb6_ComPackValue → vb6_VariantFromValue) 会把它当 VT_DISPATCH 原样
    //   传出, 对端取值/释放时 AddRef, 结构体首字段被当 vtable → 0xC0000005
    //   (VBMAN_DEMO: .Router.Reg "Demo", New bHello).
    //   改走按类生成的 vb6_ComPack_<类> (先经 __comObj 包装成真 IDispatch 再转
    //   VARIANT, 见 cgen_com.cpp emitClassFactory / RTL vb6_ComPackVB6InstanceRaw).
    //   只作用于本工程类: ComClass 分支走 vb6_NewObject, 拿到的本来就是真
    //   IDispatch, 保持原路径不动 (收窄原则 —— 泛用实参包装改动曾致回归 30→81).
    if (expr.kind == ASTNodeKind::NewExpr) {
        auto& ne = static_cast<NewExpr&>(expr);
        Symbol* neCls = lookupModuleDotted(ne.className);
        if (neCls && neCls->kind == SymbolKind::Class) {
            return "vb6_ComPack_" + cIdent(neCls->name);
        }
    }
    // Fix: Empty/Null 字面量语义上是 Variant 子类型 (VT_EMPTY/VT_NULL),
    // 但 inferExprType 缺省把它们当作 Long (LiteralExpr 分支 return Vb6Type::Long),
    // 于是省略实参 (parser 填 LiteralKind::Empty) 在晚绑定 COM 调用里生成
    // vb6_ComPackInt(vb6_VariantEmpty()) → C2440 (vb6_VARIANT 无法转 int32_t).
    // 例: Charts 2020 ucTreeMaps.ctl `cValues.Add vTemp, , i` 的省略 Key.
    if (expr.kind == ASTNodeKind::LiteralExpr) {
        auto& lit = static_cast<LiteralExpr&>(expr);
        if (lit.literalKind == LiteralKind::Empty || lit.literalKind == LiteralKind::Null)
            return "vb6_ComPackValue";
        // C30-10 第二十九刀：Nothing 必须交 VT_DISPATCH NULL。
        // 不单独接管时它落到默认档 → `vb6_ComPackInt(NULL)`（实测 .build/gapprobe 第 71 行），
        // 对端收到 VT_I4 0 ⇒ 与 Empty / 0 撞成同一个键，而真组件里 Nothing 是独立一类
        // （d.Add Nothing 与 d.Add Empty 两个键都在）。
        if (lit.literalKind == LiteralKind::Nothing)
            return "vb6_ComPackNothing";
    }
    // 根据表达式类型推断应该用的VARIANT封装函数
    Vb6Type vt = inferExprType(expr);
    {
        std::string packForVt = comPackFnForVbType(vt);
        if (!packForVt.empty()) return packForVt;
    }
    // ---- 以下是原 switch 的 default 分支（答不了型时的兜底），一字未改 ----
    // Variant/未知: 尝试用BSTR封装 (运行时会处理转换)
    // 更安全的做法: 检查已知变量类型
    if (expr.kind == ASTNodeKind::IdentifierExpr) {
        auto& id = static_cast<IdentifierExpr&>(expr);
        std::string lower = id.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownObjectVars_.count(lower)) return "vb6_ComPackObject";
        if (knownBstrVars_.count(lower)) return "vb6_ComPackBSTR";
        if (knownDoubleVars_.count(lower)) return "vb6_ComPackDouble";
        if (knownLongPtrVars_.count(lower)) return "vb6_ComPackLongPtr";
        if (knownLongVars_.count(lower)) return "vb6_ComPackInt";
        if (knownVariantVars_.count(lower)) return "vb6_ComPackVariant";
    }
    if (expr.kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<MemberAccessExpr&>(expr);
        if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& objId = static_cast<IdentifierExpr&>(*ma.object);
            std::string objLower = objId.name;
            std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
            if (knownVariantVars_.count(objLower)) return "vb6_ComPackVariant";
        }
    }
    return "vb6_ComPackInt";  // 默认整数封装
}


// 账 #305 §B224 第二半 (第二百三十九刀): 「这一枚实参该不该按引用发」。
// 真 VB6 客户端实测 (ai/probes/bool_string B4: `Dim o As Object` + `o.Bump(x)`，x As Long
// ⇒ x=11)：晚绑定对**带型变量**递的是 VT_BYREF|<该型>，写回直接落到调用方变量上。
// 这里只认三件同时成立：① 发射文本是简单 lvalue (标识符 / `me->` 字段)；② 类型是数值或
// 布尔五档 (按 C 存储宽度分标签 —— Integer/Boolean 都是 2 字节，按 I4 打写回会越界写)；
// ③ 不是数组载体 / Variant / 对象 —— 那几档的写回要动所有权，在册欠项。
//    字符串**在**这一族里（§11.143 第一百六十一刀）：C 侧就是 BSTR 槽，服务端入槽拷一份、
//    出站转移所有权，两个方向都不碰调用方那枚串。
// 返回值 = 完整实参表达式 (空 = 保持改前的按值打包)。
// 若该标识符是**本过程**的 ByRef 形参，C 侧它已经是 T*，直接交指针，不再取一次地址。
// 账 #305 §11.147 (第一百六十五刀) / §11.148 (第一百六十六刀): 「属性读当 ByRef 实参」
// 的读-改-写，**唯一一位主人**。
//
// 真 VB6 不递属性本身 (属性没有地址)，而是「拷进临时量 → 递它的地址 → 调用回来经 Let 写回」。
// 两个发射器问同一句: 晚绑定实参 (comByRefArgExpr → vb6_ComPackXxxRef) 与早绑定实参
// (cgen_expr_call_arg_emit.inc 的复合字面量那一族，`b.Inc b.Tag`)。
// 两条登记道也是同一对 (c_.addPending = 调用前 / c_.addPostLine = 调用后)，
// 所以嵌套表达式里也成立 —— 不像“语句尾巴”那条只能在最外层用。
//
// 判据全部问声明侧，不读发码文本里的注释:
//   ① 文本必须是**单实参**的属性读 vb6_<类>_prop_get_<成员>(<base>)，且成员名与
//      AST 那一枚对得上 (带索引的 Read 属性 base 里带顶格逗号，不在这一族，在册)；
//   ② 该类的同名成员必须**既有 Get 又有 Let** (只读属性写不回去)；型取 Get 的返回型
//      (sym->type，与「Function/PropertyGet 读自己的名字走返回槽」同一条口径)；
//   ③ 打包器要在按引用那一族里 (九档那一张表)。
// String 那一档从 §11.149 起已开 (临时量的 BSTR 归调用方退)；Currency 仍不开 (C 档是
// double 而数组元素那档是 int64_t，表示不一致，在册)。
//
// 账 #305 §11.152 (第一百七十刀): wantCType 不再是「合不上就回 false」，而是
// 「按形参 C 型造临时量 + 两向换算」—— 真 VB6 对型不一致的 ByRef 实参就是拷一枚
// 形参型的临时量、递它的地址、回来再换算写回属性。
std::string narrowArgText(const std::string& expr, const std::string& toC,
                          const std::string& fromC) {
    if (toC == fromC || toC.empty() || fromC.empty()) return expr;
    /* 账 #305 §11.155 (第一百七十二刀): BSTR 也是"可换算的源"。以前这里没有这一臂，
     * `n = "12"` 与属性读那一格都把 BSTR 指针当整数递进 vb6_Chk*（实测：
     * `n = "12"` 直接出 Error 6；Long 属性递 String 形参当场 0xC0000005）。
     * 折数只问 RTL 的 _Generic 家族 —— vb6_CLng / CInt / CDbl / CSByte / CCur /
     * CLngLng 都有 BSTR 臂，解析主人是 vb6_NumVal 那一位 (账 #416)。
     * Byte 那一档没有 BSTR 臂 ⇒ 先折 double 再收宽 (vb6_CByte(double))。 */
    if (fromC == "BSTR") {
        if (toC == "int16_t") return "vb6_CInt(" + expr + ")";
        if (toC == "uint8_t") return "vb6_CByte(vb6_CDbl(" + expr + "))";
        if (toC == "int32_t") return "vb6_CLng(" + expr + ")";
        if (toC == "int64_t") return "vb6_CLngLng(" + expr + ")";
        if (toC == "double")  return "vb6_CDbl(" + expr + ")";
        if (toC == "float")   return "(float)vb6_CSng(" + expr + ")";
        return "((" + toC + ")(" + expr + "))";
    }
    const bool fromFp = (fromC == "float" || fromC == "double");
    const bool fromI64 = (fromC == "int64_t");
    if (toC == "int16_t") {
        if (fromFp)
            return "vb6_ChkInt((int32_t)(vb6_ChkLong(vb6_FltToLng(" + expr + "))))";
        if (fromI64)
            return "vb6_ChkInt((int32_t)(vb6_ChkLong(" + expr + ")))";
        return "vb6_ChkInt((int32_t)(" + expr + "))";
    }
    if (toC == "uint8_t") {
        if (fromFp)
            return "vb6_ChkByte((int32_t)(vb6_ChkLong(vb6_FltToLng(" + expr + "))))";
        if (fromI64)
            return "vb6_ChkByte((int32_t)(vb6_ChkLong(" + expr + ")))";
        return "vb6_ChkByte((int32_t)(" + expr + "))";
    }
    if (toC == "int32_t") {
        if (fromFp) return "vb6_ChkLong(vb6_FltToLng(" + expr + "))";
        return "vb6_ChkLong((int64_t)(" + expr + "))";
    }
    return "((" + toC + ")(" + expr + "))";
}

// 账 #305 §11.155 (第一百七十二刀): 数值 → BSTR 的唯一选档口。
// 为什么不能从 C 型文本选: `int16_t` 既是 Integer 也是 Boolean（CStr 结果一个是
// "12"、一个是 "True"），`uint8_t` 是 Byte、`double` 又盖着 Date 与 Currency。
// 所以出入的都是**声明档**，与 R8/R9 那条口径一致。
static std::string cstrOfVt(const std::string& expr, Vb6Type vt) {
    switch (vt) {
        case Vb6Type::Integer:  return "vb6_CStrLong(" + expr + ")";
        case Vb6Type::Long:     return "vb6_CStrLong(" + expr + ")";
        case Vb6Type::LongLong: return "vb6_CStrLongLong(" + expr + ")";
        case Vb6Type::Byte:     return "vb6_CStrByte(" + expr + ")";
        case Vb6Type::Boolean:  return "vb6_CStrBool(" + expr + ")";
        case Vb6Type::Single:   return "vb6_CStrSingle(" + expr + ")";
        case Vb6Type::Double:   return "vb6_CStrDbl(" + expr + ")";
        // 账 #305 §11.296: Currency 档 —— 之前落 default 把表达式原样交回 (double 当 BSTR)。
        case Vb6Type::Currency: return "vb6_CStrCur(" + expr + ")";
        case Vb6Type::Date:     return "vb6_CStrDate(" + expr + ")";
        default:                return expr;
    }
}

bool CCodeGen::comPropReadWriteArg(Expr& expr, const std::string& argText,
                                   Vb6Type& outVt, std::string& outVar,
                                   const std::string& wantCType, Vb6Type wantVt) {
    outVt = Vb6Type::Unknown;
    outVar.clear();
    /* 只在语句位置那个窗口里登记: 其他上下文没有“调用之后”这个位置，
     * 登记了也没人发那两行 (⇒ C2065)。 */
    if (!comPropWriteWindow_) return false;
    /* 账 #305 §11.150 (第一百六十八刀): 属性读可以**带索引**。VB6 在解析阶段不区分数组索引与
     * 函数调用, `b.Slot(2)` 落的是 IndexOrCallExpr (callee = MemberAccessExpr(b, Slot))，
     * 所以成员名要从 callee 上取。判据其余各条不变。 */
    const MemberAccessExpr* ma = nullptr;
    const std::string* memP = nullptr;
    if (expr.kind == ASTNodeKind::MemberAccessExpr) {
        ma = &static_cast<const MemberAccessExpr&>(expr);
        memP = &ma->memberName;
    } else if (expr.kind == ASTNodeKind::IndexOrCallExpr) {
        auto& ic = static_cast<const IndexOrCallExpr&>(expr);
        if (ic.callee && ic.callee->kind == ASTNodeKind::MemberAccessExpr) {
            ma = &static_cast<const MemberAccessExpr&>(*ic.callee);
            memP = &ma->memberName;
        } else if (ic.callee && ic.callee->kind == ASTNodeKind::WithMemberExpr) {
            /* With 块里的带索引属性: `.Slot(2)` —— callee 是 WithMemberExpr。 */
            memP = &static_cast<const WithMemberExpr&>(*ic.callee).memberName;
        }
    } else if (expr.kind == ASTNodeKind::WithMemberExpr) {
        /* 账 #305 §11.151 (第一百六十九刀): `With b` 里的 `.Tag` 是 WithMemberExpr ——
         * 只有成员名，没有 object 可推型。型名下面从发码文本的名称里取。 */
        memP = &static_cast<const WithMemberExpr&>(expr).memberName;
    }
    if (!memP || memP->empty()) return false;
    if (ma && !ma->object) return false;
    std::string cls = (ma && ma->object) ? inferClassTypeOfExpr(*ma->object) : std::string();
    if (cls.empty() && (expr.kind == ASTNodeKind::WithMemberExpr
                        || (expr.kind == ASTNodeKind::IndexOrCallExpr && !ma))) {
        if (!withObjectInfoStack_.empty()) {
            const WithObjInfo& wi = withObjectInfoStack_.back();
            if (wi.kind == WithObjKind::ClassInstance) cls = wi.className;
        }
    }
    if (cls.empty()) {
        /* 从发码文本里取类名: `vb6_<Cls>_prop_get_<M>`。名字是发射器自己写的，
         * 型依旧问声明侧 —— 与 R8 那条口径一致。 */
        const size_t pg0 = argText.find("_prop_get_");
        if (argText.rfind("vb6_", 0) == 0 && pg0 != std::string::npos && pg0 > 4)
            cls = argText.substr(4, pg0 - 4);
    }
    if (cls.empty()) return false;
    const size_t pgPos = argText.find("_prop_get_");
    const size_t lpPos = argText.find('(');
    if (argText.rfind("vb6_", 0) != 0 || pgPos == std::string::npos
        || lpPos == std::string::npos || pgPos > lpPos
        || argText.empty() || argText.back() != ')') return false;
    const std::string base = argText.substr(lpPos + 1, argText.size() - lpPos - 2);
    if (base.empty()) return false;
    /* 账 #305 §11.150 (第一百六十八刀): 属性读可以**带索引** (`b.Slot(2)`)。
     * 于是实参文本里出现顶层逗号 —— 按括号深度切第一枚作 base, 其余原样当索引参数。
     * base 本身仍只接简单形 (不接括号 / 逗号): 它是 Let 的首参, 再复杂就得先盘算
     * 侧效与应用次序, 不在这一刀。 */
    std::vector<std::string> segs;
    {
        int depth = 0;
        size_t start = 0;
        for (size_t i = 0; i < base.size(); i++) {
            const char ch = base[i];
            if (ch == '(' || ch == '[' || ch == '{') depth++;
            else if (ch == ')' || ch == ']' || ch == '}') depth--;
            else if (ch == ',' && depth == 0) {
                segs.push_back(base.substr(start, i - start));
                start = i + 1;
            }
        }
        if (depth != 0) return false;
        segs.push_back(base.substr(start));
    }
    const std::string baseOnly = segs.front();
    /* 账 #305 §11.151 (第一百六十九刀): base 也接**带一层强转**那形。
     * `With b` 里的 `.Tag` 发的是 `(void*)_vb6_with_0`，不是裸标识符 —— 那是同一只对象，
     * Let 的首参照样能收。判据只放这一种: 一个括号包着的强转 + 后面紧跟不带括号的剩余文本。 */
    {
        std::string bs = baseOnly;
        while (!bs.empty() && (bs.front() == ' ' || bs.front() == '\t')) bs.erase(bs.begin());
        while (!bs.empty() && (bs.back() == ' ' || bs.back() == '\t')) bs.pop_back();
        if (bs.empty()) return false;
        if (bs.front() == '(') {
            int d = 0;
            size_t close = std::string::npos;
            for (size_t i = 0; i < bs.size(); i++) {
                if (bs[i] == '(') d++;
                else if (bs[i] == ')') { d--; if (d == 0) { close = i; break; } }
            }
            if (close == std::string::npos) return false;
            const std::string tail = bs.substr(close + 1);
            if (tail.empty() || tail.find('(') != std::string::npos
                || tail.find(')') != std::string::npos) return false;
        } else if (bs.find('(') != std::string::npos
                   || bs.find(')') != std::string::npos) {
            return false;
        }
    }
    std::string idxArgs;  // 索引参数原样 (已含前导 ", ")
    for (size_t i = 1; i < segs.size(); i++) {
        size_t a = 0, b = segs[i].size();
        while (a < b && (segs[i][a] == ' ' || segs[i][a] == '\t')) a++;
        while (b > a && (segs[i][b - 1] == ' ' || segs[i][b - 1] == '\t')) b--;
        idxArgs += ", " + segs[i].substr(a, b - a);
    }
    bool hasGet = false, hasLet = false;
    bool letValByVal = true, letValByValKnown = false;
    Vb6Type propVt = Vb6Type::Unknown;
    const std::string memL = Symbol::toLower(*memP);
    const std::string clsL = Symbol::toLower(cls);
    if (!symTab_.moduleScope()) return false;
    for (const auto& [k, s] : symTab_.moduleScope()->symbols()) {
        if (!s || s->lowerName != memL) continue;
        const bool match = s->isExternal
            ? Symbol::toLower(s->sourceModule) == clsL
            : (isClassModule_ && Symbol::toLower(moduleName_) == clsL);
        if (!match) continue;
        if (s->kind == SymbolKind::PropertyGet) {
            hasGet = true;
            /* 返回型住 sym->type；载荷里只有 memberReturnTypes（源码原样的型名）。 */
            propVt = s->type;
        } else if (s->kind == SymbolKind::PropertyLet) {
            hasLet = true;
            // 写回调用必须跟随 prop_let_ 末参的声明 ABI：VB6 默认 ByRef 发 T*，
            // 显式 ByVal 发值。B166Box.cls 全 ByVal (传值)，vkBar.cls 的 Let(Value As Double)
            // 默认 ByRef (必须递 &tmp，否则 C2440 double -> double*)。
            if (!s->P().params.empty()) {
                letValByVal = s->P().params.back().isByVal;
                letValByValKnown = true;
            }
        }
    }
    if (!hasGet || !hasLet) return false;
    if (!letValByValKnown) {
        std::vector<ParameterInfo> letSig;
        if (findClassMemberWriteParams(cls, *memP, /*isSet=*/false, letSig)
            && !letSig.empty()) {
            letValByVal = letSig.back().isByVal;
        }
    }
    /* 账 #305 §11.151 (第一百六十九刀): **先算型再登记**。early-bound 调用点只在自己
     * 用得上这枚临时量时才能让它登记 —— 否则台账里多出两行「白写一次」。
     * 账 §11.152 (第一百七十刀): 型不一致不再拒绝，改成「按形参 C 型造临时量 + 两向
     * 换算」（真 VB6 对这一格的语义就是如此）。wantCType 为空 = 晚绑定那一路，
     * 临时量就用属性自己的 C 型（打包器按那个型递）。 */
    /* Currency 仍不开 (宽度: 标量 Currency 的 C 档是 double, 与数组元素那档 int64_t 不是一个
     * 表示 —— 与 §11.146 货币数组元素同一张欠项)。
     * String 从本刀起开 (§11.149), 但要多一行退: prop_get 交回的是新分配的 BSTR
     * (体里是 vb6_BSTR_Assign 拷一份), prop_let 也是拷一份进去 —— 两边都不接手
     * 所有权, 所以这一枚得调用方退, 不退回就是每次调用漏一条串。 */
    if (propVt == Vb6Type::Currency) return false;
    const std::string propC = mapType(propVt);
    const bool conv152 = !wantCType.empty() && wantCType != propC;
    /* §11.155 (第一百七十二刀): 数值属性 → String 形参这一向开了 (以前它落到兜底强转，
     * 发 `BSTR _pb = ((BSTR)(get_N1(b)))` ⇒ 体里一拼串就 0xC0000005)。
     * §11.156 (第一百七十三刀): 反方向 —— String 属性 → **数值**形参 —— 也接。
     * 它要两枚临时量 (BSTR 源 + 数值) 且写回时还得再造一枚 BSTR 给 Let (它归调用方退)；
     * 选 CStr 档必须问形参的声明型 (wantVt)：`int16_t` 盖着 Integer 与 Boolean ——
     * CStr(12) 是 "12"、CStr(True) 是 "True"，C 型文本答不出这一格。
     * 晚绑定调用点答 Unknown ⇒ 不开 (与 R8/R9 同口径: 型只问声明侧)。 */
    const bool fromStr173 = conv152 && propVt == Vb6Type::String &&
                            wantVt != Vb6Type::Unknown;
    if (conv152 && propVt == Vb6Type::String && !fromStr173) return false;
    const bool toBstr155 = conv152 && wantCType == "BSTR";
    const std::string packFn = comByRefPackFnForVbType(propVt);
    if (packFn.empty()) return false;
    const std::string tmp = "_pb" + std::to_string(tempCounter_++);
    std::string letFn = argText.substr(0, lpPos);
    const size_t lpInFn = letFn.find("_prop_get_");
    if (lpInFn == std::string::npos) return false;
    letFn = letFn.substr(0, lpInFn) + "_prop_let_" + letFn.substr(lpInFn + 10);
    std::string declText, setText, relText;
    if (fromStr173) {
        /* 两枚临时量写在**一条 decl 行**上 (台账一格): BSTR 源先接住, 数值由
         * narrowArgText 的 BSTR 臂折 (与赋值站同一个折数主人)。
         * 写回那枚 BSTR 在 setter 里现造现退 —— 它只活到 Let 拷完为止。 */
        const std::string tmpS = tmp + "s";
        declText = "BSTR " + tmpS + " = " + argText + "; " + wantCType + " " + tmp +
                   " = " + narrowArgText(tmpS, wantCType, "BSTR") + ";";
        const std::string bstrArg = letValByVal ? (tmp + "l") : ("&" + tmp + "l");
        setText = "{ BSTR " + tmp + "l = " + cstrOfVt(tmp, wantVt) + "; " + letFn + "(" +
                  baseOnly + idxArgs + ", " + bstrArg + "); vb6_BSTR_Free(" + tmp + "l); }";
        relText = "vb6_BSTR_Free(" + tmpS + ");";
    } else {
        const std::string declC = conv152 ? wantCType : propC;
        const std::string declVal = toBstr155
            ? cstrOfVt(argText, propVt)
            : (conv152 ? narrowArgText(argText, wantCType, propC) : argText);
        const std::string setVal = conv152
            ? (toBstr155 ? narrowArgText(tmp, propC, "BSTR")
                         : narrowArgText(tmp, propC, wantCType))
            : tmp;
        declText = declC + " " + tmp + " = " + declVal + ";";
        // 写回跟随 Property Let 值形参的声明 ABI：ByVal 传值，ByRef 递地址
        // (转换过的标量需要先落一枚 propC 临时量再取址，原值也要 &tmp)。
        const std::string letHead = letFn + "(" + baseOnly + idxArgs + ", ";
        if (letValByVal) {
            setText = letHead + setVal + ");";
        } else if (conv152) {
            setText = "{ " + propC + " " + tmp + "w = " + setVal + "; " + letHead +
                      "&" + tmp + "w); }";
        } else {
            setText = letHead + "&" + tmp + ");";
        }
        relText = (propVt == Vb6Type::String || toBstr155)
            ? "vb6_BSTR_Free(" + tmp + ");" : std::string();
    }
    comPropWrites_.push_back(ComPropWriteBack{declText, setText, relText});
    outVt = propVt;
    outVar = tmp;
    return true;
}

std::string CCodeGen::comByRefArgExpr(Expr& expr, const std::string& argText,
                                      bool allowVariantRef) {
    /* 账 #305 §11.145 (第一百六十三刀): 数组元素与类字段的**数值五档** —— 改前这一族只认裸标识符 /
     * `me->字段` (§11.144 只开了 String 那一档)，`o.Inc arr(i)` / `o.Inc box.N` 一律按值发，
     * 体里的写回落空，`o.SetB flag` 也拿不到 -1。
     * 型不从发码文本读: `int16_t` 既是 Integer 也是 Boolean、`double` 既是 Double 也是 Date，
     * 文本只能当「这是一枚可取址的什么形」的形状证据，档一律问声明侧:
     *   ① 数组元素 `VB6_SA_AT(<C型>, <载体>, <下标>)` → arrayElemTypes_ / 模块符号表
     *      (与 cgen_expr_call_prelude.inc 发这一格时同一条链)；
     *   ② 类字段 → classFieldKind (与 §11.144 的 String 那一问同一个出口)。
     * 其余形一律交回调用点保持按值: 属性读 (vb6_X_prop_get_Y(base))、控件默认属性折叠、
     * 对象成员 (`Db.Rs` 那种 voidptr 链)、数组本体都不在这一族。 */
    if (expr.kind != ASTNodeKind::IdentifierExpr) {
        static const std::regex arrElemRe(
            R"(^VB6_SA_AT\([^,]+,\s*([^,]+),\s*[^;]+\)$)");
        std::smatch am;
        if (std::regex_match(argText, am, arrElemRe)) {
            std::string carrier = am[1].str();
            while (!carrier.empty() && carrier.back() == ' ') carrier.pop_back();
            if (carrier.rfind("me->", 0) == 0) carrier = carrier.substr(4);
            if (carrier.size() > 4 && carrier[0] == '(' && carrier[1] == '*'
                && carrier.back() == ')') {
                carrier = carrier.substr(2, carrier.size() - 3);
            }
            Vb6Type et = Vb6Type::Unknown;
            auto itA = arrayElemTypes_.find(Symbol::toLower(carrier));
            if (itA != arrayElemTypes_.end()) {
                et = itA->second;
            } else if (const Symbol* sa = symTab_.lookupModule(carrier)) {
                if (sa->kind == SymbolKind::Variable && sa->isArray) et = sa->type;
            }
            /* 账 #305 §11.146 (第一百六十四刀): **货币数组元素不许按引用** —— 这一格不是
             * 「漏开一档」，是两边表示不一致: 标量 Currency 的 C 档是 double (值语义,
             * Fix 126), 而数组元素档是 int64_t (cgen_expr_array.cpp 的 mapSaElemCType)。
             * 按 CurRef 递过去 ⇒ 服务端按值语义写回一枚 double 到 int64 槽，读出来
             * 就是位模式垃圾 (实测 .temp/k165: 4608308318706860032)。在册欠项:
             * 「货币数组元素与标量不一个表示」，那一刀要把 vb6_sa_currency 的存法
             * 与 VB6_SA_AT 的元素档一起改，不在本刀偷开一档。 */
            if (et == Vb6Type::Currency) return "";
            const std::string fnA = comByRefPackFnForVbType(et);
            if (!fnA.empty()) return fnA + "(&" + argText + ")";
            return "";
        }
        /* 账 #305 §11.147..§11.151: 属性读当 ByRef 实参 —— 读-改-写。
         * 这一问排在三形 (成员访问 / 带索引属性 / With 成员) 之前 —— 形由主人自己认。 */
        {
            Vb6Type propVtP = Vb6Type::Unknown;
            std::string propVarP;
            if (comPropReadWriteArg(expr, argText, propVtP, propVarP)) {
                const std::string fnP = comByRefPackFnForVbType(propVtP);
                if (!fnP.empty()) return fnP + "(&" + propVarP + ")";
            }
        }
        std::string clsField;  // 非空 = 宿主类名 (成员那两问之一已命中)
        Vb6Type fieldVt = Vb6Type::Unknown;
        /* 账 #305 §11.150 (第一百六十八刀): `b.Slot(2)` 落的是 IndexOrCallExpr
         * (callee = MemberAccessExpr)，属性那一问也得认这形 —— 否则带索引的属性读
         * 一个都进不来。 */
        const MemberAccessExpr* maP = nullptr;
        if (expr.kind == ASTNodeKind::MemberAccessExpr) {
            maP = &static_cast<const MemberAccessExpr&>(expr);
        } else if (expr.kind == ASTNodeKind::IndexOrCallExpr) {
            auto& ic = static_cast<const IndexOrCallExpr&>(expr);
            if (ic.callee && ic.callee->kind == ASTNodeKind::MemberAccessExpr)
                maP = &static_cast<const MemberAccessExpr&>(*ic.callee);
        }
        if (maP) {
            const MemberAccessExpr& ma = *maP;
            const std::string cls = ma.object ? inferClassTypeOfExpr(*ma.object) : std::string();
            /* 账 §11.147..§11.151: 属性那一问已提到上面统一问（主人自己认形）。 */
            if (!cls.empty() && !ma.memberName.empty()
                && resolveClassMemberCall(cls, ma.memberName).empty()) {
                const Vb6Type ft = classFieldKind(cls, ma.memberName);
                if (ft != Vb6Type::Unknown) { clsField = cls; fieldVt = ft; }
            }
        } else if (expr.kind == ASTNodeKind::WithMemberExpr && !withObjectInfoStack_.empty()) {
            const WithObjInfo& wi = withObjectInfoStack_.back();
            const std::string& wm = static_cast<const WithMemberExpr&>(expr).memberName;
            if (wi.kind == WithObjKind::ClassInstance && !wi.className.empty()
                && resolveClassMemberCall(wi.className, wm).empty()) {
                const Vb6Type ft = classFieldKind(wi.className, wm);
                if (ft != Vb6Type::Unknown) { clsField = wi.className; fieldVt = ft; }
            }
        }
        if (!clsField.empty()) {
            const std::string fnF = comByRefPackFnForVbType(fieldVt);
            if (!fnF.empty()) return fnF + "(&(" + argText + "))";
        }
        return "";
    }
    auto& id = static_cast<const IdentifierExpr&>(expr);
    std::string lower = Symbol::toLower(id.name);
    // 富贵竹 FIX-011 (账 #610 第341刀): Variant 实参从「直接放弃 → 按值打包 →
    // [out] Variant 写回被丢」改为 —— **只在调用点已确知形参非 ByVal (有 TypeLib
    // 签名) 时**发 vb6_ComPackVariantRef (VT_BYREF|VT_VARIANT, 服务端直写调用方槽);
    // 晚绑定无签名那一路 (allowVariantRef=false) 仍按值, 避免把纯入参也变成可写。
    // 上游实测影响面: GetBoundingBox / GetXData 一族 92 处, 读出参再按 (0)/(1) 取值
    // 此前一律拿到 Empty (Empty(0)-Empty(0)=0 不抛错, On Error 也不跳)。
    bool isVariantArg = knownVariantVars_.count(lower) != 0;
    if (knownObjectVars_.count(lower)) return "";
    // 常量 (Const / Enum 成员) 在 C 侧是 `#define 文本`, `&CONST` 是 C2101 "constant &"
    // (ucTreeView ucScrollbar.c:2612/2617 `vb6_ComPackIntRef(&VALUE_DEF)` 实证);
    // 常量天然不能被写回, 保持按值打包。
    if (const Symbol* cs = symTab_.lookup(id.name)) {
        if (cs->kind == SymbolKind::Constant || cs->kind == SymbolKind::EnumMember) return "";
    }
    if (isArrayCarrierArgName(lower, id.name)) return "";
    // 文本必须是简单左值: 裸标识符 (局部/模块级/类字段 → me->字段) 才算。
    static const std::regex lvRe("^(?:[A-Za-z_][A-Za-z0-9_]*|me->[A-Za-z_][A-Za-z0-9_]*)$");
    if (!std::regex_match(argText, lvRe)) return "";
    bool isByRefParam = false;
    if (currentProc_ && argText.find("me->") != 0) {
        for (auto& p : currentProc_->P().params) {
            if (Symbol::toLower(p.name) == lower && !p.isByVal && !p.isParamArray) {
                isByRefParam = true;
                break;
            }
        }
    }
    if (isVariantArg) {
        if (!allowVariantRef) return "";
        return "vb6_ComPackVariantRef(" + (isByRefParam ? argText : "&" + argText) + ")";
    }
    std::string fn;
    // Integer 必须问专属表: inferExprType 对 Integer 局部/形参答 Long (VB6 表达式提升)，
    // 而 C 存储只有 2 字节 —— 按 I4 打写回会越界写 4 字节。
    Vb6Type refVt = knownIntVars_.count(lower) ? Vb6Type::Integer : inferExprType(expr);
    fn = comByRefPackFnForVbType(refVt);
    if (fn.empty()) return "";
    return fn + "(" + (isByRefParam ? argText : "&" + argText) + ")";
}

// 账 #256: Vb6Type → 打包函数名，comPackExpr 的类型分支与「裸控件名折成默认属性」那条
// 折叠共用这一张映射（折叠那边只问 String/Integer/Long/Boolean/Single/Double 六档）。
// 空串 = 这一型在这里答不了，交回调用方兜底 —— 与改前 switch 的 default 分支同一语义。
namespace {
// 账 #305 第一百八十一刀：「VB 型 ↔ 晚绑定打包器」这一张配对表**只住这里** —— 正向
// (comPackFnForVbType) 与反向 (comVbTypeForPackFn) 都从它出，配对与 RTL 那 8 枚原型一致
// (src/rtl/core/vb6com/vb6com.h:75-98 七枚 + src/rtl/core/vb6rtl/vb6rtl_class_com.h:177 一枚)。
// 顺序即反向的口径：Integer 与 Long 同答 ComPackInt ⇒ 反向只回排在前面的 Long
// (Single 与 Double 同理，反向回 Double)。注意：`vb6_ComPackValue` / `vb6_ComPackUdt` 是**宏**
// (vb6rtl_class_com.h:182/:189，都转交 ComPackVariant)，只读原型会把它们漏成「没有档」
// —— 与§B146 那张名单同一件坑；这里把 Value 纳进来（它的实际形式就是 Variant）。
struct ComPackTier { Vb6Type vt; const char* fn; };
const ComPackTier kComPackTiers[] = {
    // b990: 指针/句柄宽实参 (LongPtr / hWnd / hDC / hInstance) 单独一档 —— x64 必须交
    // VT_I8, 不许落默认档 vb6_ComPackInt 截成低 32 位.
    { Vb6Type::LongPtr, "vb6_ComPackLongPtr" },
    { Vb6Type::Long,    "vb6_ComPackInt" },      // int32_t → VARIANT
    { Vb6Type::Integer, "vb6_ComPackInt" },
    { Vb6Type::String,  "vb6_ComPackBSTR" },     // BSTR → VARIANT
    { Vb6Type::Boolean, "vb6_ComPackBool" },     // VB6 Boolean → VARIANT VT_BOOL
    { Vb6Type::Double,  "vb6_ComPackDouble" },   // double → VARIANT
    { Vb6Type::Single,  "vb6_ComPackDouble" },
    // C30-10 第二十九刀：Currency 单独一档（以前没有这一档，CCur(x) 作为实参
    // 落到默认的 vb6_ComPackInt 上被截成整数 —— 实测 .build/gapprobe：
    // `d.Add CCur(1.5), "cur"` 生成 vb6_ComPackInt(vb6_CCur(1.5))，对端收到 VT_I4 1）。
    // builtin 表里 CCur 的返回型就是 Vb6Type::Currency（builtin_funcs.inc:141），
    // 所以这一档一加上，那个实参就从“默认整数封装”回到 VT_CY。
    { Vb6Type::Currency, "vb6_ComPackCur" },
    { Vb6Type::Object,  "vb6_ComPackObject" },   // void* → VARIANT
    { Vb6Type::Variant, "vb6_ComPackValue" },    // Fix 030: _Generic 通用打包宏
};
}  // namespace

std::string CCodeGen::comPackFnForVbType(Vb6Type vt) {
    for (const ComPackTier& e : kComPackTiers) {
        if (e.vt == vt) return e.fn;
    }
    return std::string();   // 这一型在这里答不了，交回调用方兜底
}

// 账 #305 §11.145 (第一百六十三刀): 「VB 型 ↔ **按引用**打包器」这一张配对表只住这里。
// 三个消费点共用: 裸标识符 / 数组元素 / 类字段 —— 以前裸标识符那一支自带一份 switch，
// 另两形要开新档就只能再拄一份，于是同一枚型可能给出两个答案。
// ⚠ 只许接 RTL 真有的六枚 (src/rtl/core/vb6com/vb6com.h 的 *Ref 一族): 没有
//   UI1 (Byte) / CY (Currency) / DATE (Date) / Object 那一档 —— 那几型一律交回按值打包，
//   宁可按值也不按一个错标签写回 (Byte 按 I2 写回是越界写，Date 按 R8 写回是返回值类型错)。
struct ComPackRefTier { Vb6Type vt; const char* fn; };
const ComPackRefTier kComPackRefTiers[] = {
    { Vb6Type::Long,    "vb6_ComPackIntRef" },      // int32_t*
    { Vb6Type::Integer, "vb6_ComPackIntegerRef" },  // int16_t*
    { Vb6Type::Boolean, "vb6_ComPackBoolRef" },     // int16_t* (VT_BOOL)
    { Vb6Type::Single,  "vb6_ComPackSingleRef" },   // float*
    { Vb6Type::Double,  "vb6_ComPackDoubleRef" },   // double*
    // 账 #305 §11.143 (第一百六十一刀): 第六档 —— 字符串 lvalue 在 C 侧就是 BSTR 槽，
    // 直接交地址；所有权那一间归服务端那两臂 (入槽拷一份、出站转移)。
    { Vb6Type::String,  "vb6_ComPackBSTRRef" },     // BSTR*
    // 账 #305 §11.146 (第一百六十四刀): 第七/八/九档 —— Byte / Currency / Date。
    // 三型的 C 存储与 oleaut32 那两格同宽同偏移 (uint8_t / int64_t / double)。
    { Vb6Type::Byte,     "vb6_ComPackByteRef" },     // uint8_t* (VT_UI1)
    { Vb6Type::Currency, "vb6_ComPackCurRef" },      // int64_t* (VT_CY)
    { Vb6Type::Date,     "vb6_ComPackDateRef" },     // double*  (VT_DATE)
};

std::string CCodeGen::comByRefPackFnForVbType(Vb6Type vt) const {
    for (const ComPackRefTier& e : kComPackRefTiers) {
        if (e.vt == vt) return e.fn;
    }
    return std::string();
}

// 账 #256 / 账 #305 (第一百八十一刀补, 第五十六刀): 「一枚**折成默认属性读数**的值该按哪一档
// 装箱」—— 这一问的**答案**是上面那张配对表 (comPackFnForVbType), 但**问它的地方**有两处:
//   ① comPackExpr 的「裸控件名折默认属性」那一支 (读侧交出去的那枚值);
//   ② 工程内 UserControl 默认属性的**写**那一腿 (cgen_util_ctrl.cpp 的 emitUcDefaultPropLet,
//      写进去的那枚值)。
// 两处若各自直接问那张表, 同一枚型可能给出两个打包器名 ⇒ 站点与主人各说一遍
// (第二百四十一刀 V11 把这记成真回归: 走位的第三位消费者绕过了既有权威)。
// 这里把「折叠值只认这六档」这道闸与那张表合成**一问**, 两处都问它。
// ⚠ 形状零改动 (逐字节证): 折叠值那六档两处原本就答得一样; 而 UC 默认成员的返回型
//   (ucDefaultReadPlan) 只放行 Double/Single/Long/Integer/Boolean/String/Date 七档,
//   其中 Date 不在配对表里 ⇒ 两处都答空串 ⇒ 写那一腿照旧交回 comPackExpr 兜底。
std::string CCodeGen::comPackFnForDefaultPropType(Vb6Type vt) {
    switch (vt) {
        case Vb6Type::String: case Vb6Type::Integer: case Vb6Type::Long:
        case Vb6Type::Boolean: case Vb6Type::Single: case Vb6Type::Double:
            return comPackFnForVbType(vt);
        default:
            return std::string();   // 不是折叠值那六档 ⇒ 这一档这里答不了
    }
}

bool CCodeGen::comVbTypeForPackFn(const std::string& packFn, Vb6Type& out) {
    for (const ComPackTier& e : kComPackTiers) {
        if (packFn == e.fn) { out = e.vt; return true; }
    }
    return false;
}


// Fix 177b: coclass 创建点表达式. 见 comProjectImplClass 字段注释与
// driver_crossmod.cpp Fix 177b 块. 返回空串 = 未被遮蔽, 调用方走原 vb6_NewObject.
// 生成的 vb6_ComPack_<类>(vb6_cls_<类>_New()) 返回 void* (堆上 VARIANT*,
// VT_DISPATCH), 与 vb6_NewObject 的返回表示一致, 下游晚绑定路径零改动.
std::string CCodeGen::comNewExprFor(const Symbol* comSym) const {
    if (!comSym) return "";
    // Fix <vbeclipse>-2: 本工程有同名类模块 ⇒ New 出来的必须是**原生**
    // vb6_cls_<工程类>_New(), 与 mapTypeRef 现在对该类型名返回的 vb6_cls_* 变量
    // 类型一致. 判据与 mapTypeRef 同源 (projectClassNameOf, 不是 isExternal:
    // 类型库自动加载注进来的内建 coclass isExternal=false).
    // 例: 工程类 Folder 撞 Shell32 的 coclass Folder → `New Folder` 必须是原生
    // 实例, 否则把原生指针当 VARIANT*/IDispatch 解 → vt=0 → 分发全 "not found".
    const std::string projCls = projectClassNameOf(comSym->name);
    if (!projCls.empty()) {
        return "vb6_cls_" + cIdent(projCls) + "_New()";
    }
    if (comSym->comProjectImplClass.empty()) return "";
    std::string impl = cIdent(comSym->comProjectImplClass);
    return "vb6_ComPack_" + impl + "(vb6_cls_" + impl + "_New())";
}

// C30-9: `As New <COM 类>` 的建对象表达式三档分流（所有自动实例化出口共用）。
//   ① 工程类实现/同名遮蔽 → comNewExprFor（原生工厂，不动）
//   ② 符号里带了 coclass CLSID → vb6_NewObjectClsid(CLSID, 类名)（**这条是本账修的那一格**）
//   ③ 都没有 → 退回旧口径 vb6_NewObject(ProgID)
// 为什么要有 ②：实测本机 HKLM\SOFTWARE\Classes\Wow6432Node 下
// ADODB.Connection / ADODB.Connection.6.0 / ADODB.Recordset 的 ProgID 全没注册，
// 而 CLSID {00000514-...} / {00000535-...} 与 msado15.dll 都在。VB6 编的同一份
// 工程能登（typelib CLSID 直接 CoCreateInstance），我方按 ProgID 查 ⇒
// CLSIDFromProgID 失败 ⇒ 未处理错误 #340 ⇒ conn/rs 恒 NULL ⇒ 登录必失败。
// ② 的**第二枚实参**（源码类名）不是装饰：运行时自带的类（StdFont/PropertyBag/Collection）
// 在我们这套运行时里是宿主模型对象，不是注册表里的组件 —— 只有类名能让 RTL 在 CLSID 之前
// 认出它们。实测 (tests/combyref271): 不传类名时 `New StdFont` 拿到 oleaut32 的真 StdFont,
// `Font.hFont`/`Font.Clone` 是 IFont 的 vtable 成员 ⇒ 晚绑定 not found ⇒ K271/K276 八行判据
// 全变 False，多出两条 [C3_LATEBIND_MISS]。类名取源码里那个（comSym->name），
// 因为内建模型是**按名字**登记的一张表（vb6_NewVb6RuntimeClass）。
std::string CCodeGen::comNewObjectExpr(const Symbol* comSym) const {
    if (!comSym) return "";
    std::string projExpr = comNewExprFor(comSym);
    if (!projExpr.empty()) return projExpr;
    if (!comSym->comClsidStr.empty())
        return "(void*)vb6_NewObjectClsid(L\"" + comSym->comClsidStr + "\", L\"" +
               comSym->name + "\")";
    const std::string& progId = comSym->comProgId.empty() ? comSym->name : comSym->comProgId;
    return "(void*)vb6_NewObject(L\"" + progId + "\")";
}

// P25: 解析COM标记为类型化属性取值, 用于COM调用参数打包
// 当isComMarker_为true时, 根据packFnHint选择对应类型的COM属性取值函数
// 如果isComMarker_为false, 返回空串
std::string CCodeGen::comMarkerValueForWrite(const std::string& packFn,
                                             const std::string& valExpr) {
    if (!isComMarker_) return valExpr;
    std::string hint = "BSTR";
    if (packFn == "vb6_ComPackDouble") hint = "Double";
    else if (packFn == "vb6_ComPackInt") hint = "Long";
    else if (packFn == "vb6_ComPackLongPtr") hint = "LongPtr";
    else if (packFn == "vb6_ComPackBool") hint = "Long";
    else if (packFn == "vb6_ComPackBSTR") hint = "BSTR";
    else if (packFn == "vb6_ComPackObject") hint = "Object";
    else if (packFn == "vb6_ComPackValue") hint = "Variant";
    resolveComValue(hint);
    return lastExpr_;
}

// Fix <vbeclipse> 2026-10-12: 写侧值位「右值整枚是 COM 调用结果」的收口。
//
// 起因 (ComCtlsDemo StatusBar_UserControl_ReadProperties, 页堆下 AV):
//   With New PropertyBag
//       .Contents = PropBag.ReadProperty("InitPanels", 0)
//   发射成
//       vb6_ComSetProp(_vb6_with_2, L"Contents",
//                      vb6_ComPackValue(vb6_ComCall((*PropBag), L"ReadProperty", ...)))
//   于是 vb6_ComPackValue(void*) 的 _Generic 落到 **vb6_VariantObject(void*)** ——
//   把 vb6_ComCall 交回的**堆 VARIANT** 当 IDispatch 去 AddRef, 读它的 `vt` 字段
//   (实测 = 3 = VT_I4) 当 vtable ⇒ 崩在 vb6_ComIsDispatchable 里 (av read target=0x8)。
//   最小复现 (3 行, `--emit-c` 秒出): .temp/tof/t3.bas
//       With inner : .CompareMode = bag.Item("z")
//   同一形态全工程 22 处 (17 处 `/* COM SetProp */` + 5 处 `/* With COM SetProp */`)。
//
// 正解: 这三枚出口的契约是**堆 VARIANT\*** (vb6com_invoke.c: `return (void*)result` /
// `(void*)eres`), 要 Variant 的打包器必须先把所有权交给 vb6_VariantFromComResult
// (它消耗掉那枚指针) 换出 vb6_VARIANT 值, 再打包 —— 这正是 resolveComMarkerForPack
// 早就写下的口径, 只是这几个写侧出口没接。判据前缀与它同源。
// 只接管 ComPackValue / ComPackVariant 两档: 标量档要的是数值, 那条路由 packArgValue
// 的 vb6_VariantToXxx 链负责, 在这里提前拆会把型定死。
std::string CCodeGen::comUnpackForPack(const std::string& packFn,
                                       const std::string& valExpr) const {
    if (packFn != "vb6_ComPackValue" && packFn != "vb6_ComPackVariant") return valExpr;
    if (valExpr.rfind("vb6_ComCall(", 0) == 0
        || valExpr.rfind("vb6_ComCallByDispid(", 0) == 0
        || valExpr.rfind("vb6_ComGetProp(", 0) == 0) {
        return "vb6_VariantFromComResult(" + valExpr + ")";
    }
    return valExpr;
}

// 账 #305 第49刀: COM SetProp 值位「已装箱 VARIANT × 要裸标量的打包器」的窄守卫。
// 谓词 + 改写与 packArgValue 的 §B147 那一格 (本文件 1849 行) 逐字同源: 打包器要裸标量
// (ComPackBool/Int/Double/BSTR)，而 emitExpr 已按 VB6 装箱语义交出整只 vb6_VARIANT 时，
// 改交 vb6_ComPackValue(expr)（_Generic 的 vb6_VARIANT→identity 档）—— 整只槽原样递给对端，
// 不在编译期再选数值档。其它打包器/其它表达式原样 `packFn(expr)` 返回, 分毫不动 → 对今天
// 编得过、走 `packFn(valExpr)` 的 SetProp 是纯 no-op（此组合此前必 C2440，无存活 emit 可靠它）。
std::string CCodeGen::comPackScalarVsVariant(const std::string& packFn,
                                             const std::string& valExpr) const {
    if (isVariantSlot(valExpr, nullptr)
        && (packFn == "vb6_ComPackDouble" || packFn == "vb6_ComPackInt"
            || packFn == "vb6_ComPackBool" || packFn == "vb6_ComPackBSTR")) {
        return "vb6_ComPackValue(" + valExpr + ")";
    }
    return packFn + "(" + valExpr + ")";
}

std::string CCodeGen::packArgValue(const std::string& packFn,
                                   const std::string& expr,
                                   const ASTNode* argAst) const {
    /* b977 (AnimatedChart): 带 BSTR 成员的 UDT 做 COM 实参 / Collection.Add
       快照时走深拷贝打包 —— 裸 vb6_ComPackUdt 只 memcpy 指针，源变量复用后
       快照悬空（AnimatedChart 的 X 轴标签只剩残片）。普通 UDT 仍走原宏。 */
    if (packFn == "vb6_ComPackUdt" && argAst) {
        const std::string udtT = inferUdtTypeOfExpr(*static_cast<const Expr*>(argAst));
        auto itB = udtBstrFields_.find(udtT);
        if (itB != udtBstrFields_.end() && !itB->second.empty()
            && udtT.rfind("vb6_type_", 0) == 0) {
            return "vb6_ComPackUdtOwned(&(" + expr + "), (int32_t)sizeof(" + expr
                   + "), vb6_udtDup_" + udtT.substr(9) + ")";
        }
    }
    // b879: 晚绑定 COM 调用里的「整体动态数组」实参 —— 如 CompositionNodes
    // `node(i).kernel.buffer.render_thumbnail node(i).thumbnail(), ...`。VB6 数组只能按引用
    // 传递，对端是 VB6 工程类时会 Erase/ReDim 并出站回写；必须把载体槽地址包成
    // VT_BYREF|VT_ARRAY（同时兼容本地 1D/ND 描述符与真 SAFEARRAY），不能按标量/值装箱。
    if (argAst && isWholeArrayRef(static_cast<const Expr*>(argAst))) {
        std::string lv = expr;
        const std::string wrappedArr = "vb6_VariantArray((void*)";
        if (lv.rfind(wrappedArr, 0) == 0 && lv.size() > wrappedArr.size()
            && lv.back() == ')') {
            lv = lv.substr(wrappedArr.size(), lv.size() - wrappedArr.size() - 1);
        }
        return "vb6_ComPackArrayRef(&(" + lv + "))";
    }
    // B5: 带型本工程类实例**变量**当晚绑定 COM 实参. 变量槽里是裸 vb6_cls_X*
    // (`Set h = New X` 对 typed 槽发的是 X_New() 的裸指针), 而 ComPackValue 的
    // _Generic 把它当 VT_DISPATCH 原样交出去, 对端 AddRef 时把结构体首字段
    // __comObj 当 vtable ⇒ 0xC0000005 (实测 B5b: `Dim h As bHello: d.Add "x", h`
    // → exit 0xC0000005, 崩在 Add 那一句).
    // 出口**不能**复用 `New` 实参那条 vb6_ComPack_<类>: 那一条经 FromInstance,
    // 把实例销毁权一起交给 VARIANT; 变量还活着, 对端释放后再用就是 UAF.
    // 借用型: FromBorrowedInstance 加一枚引用交给 VARIANT, 宿主销毁权不动.
    // 闸门: "裸标识符 (局部/模块级变量、ByVal 形参)" 或 "ByRef 形参的解引用形态
    // `(*obj)`", 且类型占 coclass 表. 表外类 (§B187 EXE 不登记 / Private) 交回原路.
    // ByRef 传参语义: 晚绑定对端拿到的是**当时的引用** (AddRef 后存进 VARIANT),
    // 不会反向改写宿主槽; 形参自身被 `Set obj = ...` 改写时写的是宿主槽, 与已
    // 交给对端的那枚引用无关 —— 故先解一层再借用打包是安全的 (§B5 同源缺口).
    if (argAst && argAst->kind == ASTNodeKind::IdentifierExpr
        && (packFn == "vb6_ComPackValue" || packFn == "vb6_ComPackObject")) {
        auto& id5 = static_cast<const IdentifierExpr&>(*argAst);
        const std::string lower5 = Symbol::toLower(id5.name);
        const bool bareIdent5 = expr == id5.name && !expr.empty()
            && (std::isalpha((unsigned char)expr[0]) || expr[0] == '_')
            && std::all_of(expr.begin() + 1, expr.end(), [](char ch) {
                   return std::isalnum((unsigned char)ch) || ch == '_'; });
        const bool isByRef5 = knownByRefParams_.count(lower5) > 0;
        const bool derefByRef5 = isByRef5 && expr == "(*" + id5.name + ")";
        if ((bareIdent5 && !isByRef5) || derefByRef5) {
            const std::string cls5 = inferClassTypeOfExpr(*argAst);
            // 账 b756: 借用打包只适用于**裸 vb6_cls_X* 型对象槽**(`Dim h As X`)。
            // 若槽是 Variant/`As Object`(存储是 vb6_VARIANT, 在 knownVariantVars_ 里),
            // 即便 inferClassTypeOfExpr 从 `Set Item = …` 追出了类名, 也不能发
            // `vb6_ComPackVB6InstanceBorrowed(cls, Item)` —— Item 是 vb6_VARIANT 结构体,
            // 交不进 `void* instance` 形参 ⇒ 实测 ComCtlsDemo CbrBands.c:48 error C2172
            // (actual parameter is not a pointer, 22 处)。Variant 槽走常规 ComPackObject
            // 的 _Generic(vb6_VARIANT 分支)本就正确, 这里必须排除。
            if (!cls5.empty() && classHasCoClassDesc(cls5) && !knownVariantVars_.count(lower5))
                return "vb6_ComPackVB6InstanceBorrowed(\"" + cls5 + "\", " + expr + ")";
        }
    }
    // ⚠ 长度字面量必须与整串长度相等 —— `std::string::compare(pos, count, str)` 拿
    // [pos, pos+count) 去比**整条** str, count 小于 str.size() 时恒不相等 (静默恒假)。
    // 这里直接用 rfind(..., 0) 前缀判定, 不数长度。
    const bool isVarValue = expr.rfind("vb6_VariantFromComResult(", 0) == 0
                         || expr.rfind("vb6_VariantFromValue(", 0) == 0;
    // 账 #305 §B147: 槽还有**第三种来源** —— 第三十六/三十七刀的发码改道交回的
    // (vb6_VarAddV/SubV/MulV/DivV(...))，前缀与上面两条都不同，而 cExprIsVariant 认得它。
    // 这一族不接就是硬错误 (实测 Charts 2020 ClsResizer.c(144)/(150):
    // `vb6_ComPackDouble((vb6_VarDivV(...)))` = C2440「无法从 vb6_VARIANT 转换为 double」)。
    // 修法刻意与上面四条**不同**：这里不拆成标量，而是整只 VARIANT 原样交给对端
    // (vb6_ComPackValue 的 _Generic 自带 vb6_VARIANT→identity 那一档) —— 拆成标量等于
    // 又一次在编译期替运行期选数值档，正是 §B145 要消灭的那件事 (实测拆成 Double 会
    // 静默把 Decimal 的 0.1+0.2 交成 0.29999999999999998，而 3.5 交成 3)。
    // 只接管「打包器要标量」那四档；ComPackValue/ComPackVariant/ComPackObject 原样不动。
    if (isVariantSlot(expr, nullptr) && (packFn == "vb6_ComPackDouble" || packFn == "vb6_ComPackInt"  // P1.3: ast 不可得 (expr 为形参)
                                 || packFn == "vb6_ComPackBool" || packFn == "vb6_ComPackBSTR")) {
        return "vb6_ComPackValue(" + expr + ")";
    }
    // 第382格 (VBMAN ActiveX DLL): 对象位收到一枚 **VARIANT 值** 时先取对象指针 ——
    // `vb6_ComPackObject` 的首参是 `void*`, 整只 `vb6_VARIANT` 递过去就是 C2172
    // 「实参不是指针」(cCsv.c:110 实测: `Columns.Add , , , HeadTitleWidth(ii)`,
    // 而 `HeadTitleWidth(ii)` 是工程类 Property Get 交回的 Variant)。
    // 判据问既有唯一出口 isVariantSlot —— 不另立名单; 只接手“对象位”这一档。
    // 第413格: 带 AST 再问一次 —— `(*Dat)` (ByRef Variant 形参的解引用) 在文本上
    // 认不出是槽, 于是 C2172「实参不是指针」(MiddleWare\client 的 cJson.c:78)。
    if (packFn == "vb6_ComPackObject" && (isVarValue || isVariantSlot(expr, static_cast<const Expr*>(argAst)))) {
        return "vb6_ComPackObject(vb6_VariantToObjectVal(" + expr + "))";
    }
    // 第395格: 晚绑定**对象出口**当实参 —— 方法实际答 BSTR 时它交 NULL。实测
    // `Decode(Encode("hello"))`: 内层 Encode 在实参位交 NULL ⇒ Decode 收空串 ⇒ 13。
    // 只接手通用值槽 (ComPackValue): 它本来就是「整只值交给对端」那一档，换成主
    // VARIANT 出口后由 _Generic 的 vb6_VARIANT 分支原样递给对方。对象位 (ComPackObject)
    // 不在此列 —— 那里对象出口本身是对的。
    if (packFn == "vb6_ComPackValue") {
        const std::string v395 = comCallObjectToVariant(expr);
        if (!v395.empty()) return "vb6_ComPackValue(vb6_VariantFromComResult(" + v395 + "))";
    }
    // UDT 按值返回 (函数/类方法) 作 vb6_ComPackUdt 实参: 宏展开要取 &(x)，右值不合法
    // (C2102 "& requires lvalue", 实测 ThumbsEx 的 vb6_ComPackUdt(vb6_mIID_BHID_EnumItems()))。
    // 先物化到 pending 临时量，再按左值打包。
    if (packFn == "vb6_ComPackUdt" && argAst
        && (argAst->kind == ASTNodeKind::IndexOrCallExpr
            || argAst->kind == ASTNodeKind::MemberAccessExpr
            || argAst->kind == ASTNodeKind::IdentifierExpr)) {
        bool rvalue = false;
        if (argAst->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& call = static_cast<const IndexOrCallExpr&>(*argAst);
            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<const IdentifierExpr&>(*call.callee);
                const Symbol* fn = symTab_.lookupModule(id.name);
                if (isZeroArgValueCallable(fn))
                    rvalue = true;
            } else if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                const Symbol* fn = findModuleQualifiedFunction(*call.callee);
                if (isZeroArgValueCallable(fn))
                    rvalue = true;
            }
        } else if (argAst->kind == ASTNodeKind::IdentifierExpr) {
            // VB6 零参 Function 不写括号: `BindToHandler 0&, BHID_EnumItems, ...`
            // 的实参在 AST 里是裸标识符，发码却是函数调用 `vb6_mIID_BHID_EnumItems()`。
            auto& id = static_cast<const IdentifierExpr&>(*argAst);
            const Symbol* fn = symTab_.lookupModule(id.name);
            if (isZeroArgValueCallable(fn))
                rvalue = true;
        } else {
            auto& ma = static_cast<const MemberAccessExpr&>(*argAst);
            const std::string cls = ma.object ? inferClassTypeOfExpr(*ma.object) : std::string();
            if (!cls.empty() && !udtReturnOfClassMember(cls, ma.memberName).empty()) rvalue = true;
        }
        if (rvalue) {
            const std::string udtT = inferUdtTypeOfExpr(*argAst);
            if (udtT.rfind("vb6_type_", 0) == 0) {
                CCodeGen* self = const_cast<CCodeGen*>(this);
                const std::string tmp = "_vb6_udttmp" + std::to_string(self->tempCounter_++);
                self->c_.addPending(udtT + " " + tmp + " = " + expr + ";");
                return "vb6_ComPackUdt(" + tmp + ")";
            }
        }
    }
    if (!isVarValue) return packFn + "(" + expr + ")";
    if (packFn == "vb6_ComPackDouble") return "vb6_ComPackDouble(vb6_VariantToDouble(" + expr + "))";
    if (packFn == "vb6_ComPackInt")    return "vb6_ComPackInt(vb6_VariantToLong(" + expr + "))";
    if (packFn == "vb6_ComPackBool")   return "vb6_ComPackBool(vb6_VariantToBool(" + expr + "))";
    if (packFn == "vb6_ComPackBSTR")   return "vb6_ComPackBSTR(vb6_VariantToString(" + expr + "))";
    return packFn + "(" + expr + ")";
}

std::string CCodeGen::resolveComMarkerForPack(const std::string& packFnHint) {
    // P26: vb6_ComPackVariant / Fix 030: vb6_ComPackValue 需要把 COM 调用返回的
    // VARIANT* 转成 vb6_VARIANT (即使 isComMarker_ 已被消费, lastExpr_ 仍可能是 COM 调用结果).
    // vb6_ComPackValue(vb6_VariantFromComResult(ComCall)) 经 _Generic VariantIdentity 路径
    // 等价于 vb6_ComPackVariant(vb6_VariantFromComResult(ComCall)).
    //
    // 账 #305 第二百六十一刀「甲」(读路径): 这一格以前**没有** `!isComMarker_` 那道闸。
    // 链式成员读 (`With UserControl` 里的 `.Extender.Left`) 在 generic_access 的
    // 链式 COM 检测里把 lastExpr_ 停在**对象**表达式上 (marker 说「还要读 Left」),
    // 于是这一格看见 `vb6_ComGetObjectProp(` 前缀就把**成员整格丢掉**, 交出去的是
    // Extender 对象本体 —— 实测 ComCtlsDemo ComboBoxW/LabelW 那 5 发
    // `.Extender.Move .Extender.Left, .Extender.Top, …` 的四枚实参全打成对象:
    //   vb6_ComPackValue(vb6_VariantFromComResult(vb6_ComGetObjectProp(_vb6_with_3, L"Extender")))
    // 而 `x = .Extender.Left` 那一形 (赋值右值, 不经过这里) 一直是**留着**成员的
    // ⇒ 同一句写在实数位和写在右值位给出两种答案。加上那道闸: marker 在场就往下走,
    // 由下面的属性读出口答。
    // 顺带一句口径: `vb6_ComGetObjectProp(` / `vb6_ComCallObject(` 交回的是 **IDispatch*
    // 本体** (vb6com_wrap.c:126 只认 VT_DISPATCH/VT_UNKNOWN, 且 vb6_ComVarFree 只 free
    // 结构体), 而 vb6_VariantFromComResult 的契约是把入参**当堆上 VARIANT 解引用再 free**
    // —— 拿对象指针喂它是类型混淆 (读 vtable 首字当 vt 标签, 然后把代码地址 free 掉)。
    // 账 (Outlook2013 frmInbox:331): 这里**只许**列交回 VARIANT* 的三个出口。
    // vb6_ComGetObjectProp / vb6_ComCallObject 交回的是 **IDispatch\* 本体**, 把它喂给
    // vb6_VariantFromComResult (= 当堆上 VARIANT 解引用再 free) 是类型混淆 —— 读对象
    // vtable 首字当 vt 标签, 再把代码地址 free 掉。以前这两条前缀也在这张表里, 只因
    // 默认成员调用一律失败 (返回 NULL) 才没炸; 修好默认成员 (vb6_ComCallObjectDefault)
    // 之后对象真的回来了, `GroupsOrder.Add <对象>` 当场把进程打死。
    // 正确形状: 交给 packArgValue 原样打包 —— vb6_ComPackValue 的 _Generic 把 void*
    // 落到 vb6_VariantObject (VT_DISPATCH + AddRef), 正是这里要的语义。
    if ((packFnHint == "vb6_ComPackVariant" || packFnHint == "vb6_ComPackValue")
        && !isComMarker_) {
        if (lastExpr_.find("vb6_ComCall(") == 0 ||
            lastExpr_.find("vb6_ComCallByDispid(") == 0 ||
            lastExpr_.find("vb6_ComGetProp(") == 0) {
            return "vb6_VariantFromComResult(" + lastExpr_ + ")";
        }
    }
    if (!isComMarker_) return "";
    isComMarker_ = false;
    std::string objExpr = std::move(comObjExpr_);
    std::string memName = std::move(comMemberName_);

    // 账 042 (RS3 探针): Variant 槽当接收者 —— 先取对象指针, 否则下面每个出口
    // (ComGetObjectProp / ComCallObject / ComGetProp / ComCall) 收的都是 IDispatch*
    // 而我们给的是整只 vb6_VARIANT → C2172。口径唯一来源: variantReceiverToObject。
    objExpr = variantReceiverToObject(objExpr);

    // P20-44: **DataObject 形参**成员在参数打包路径也要拦 —— Debug.Print 的实参
    // 打包走的就是这里 (resolveComValue 只管"取值语句"那条路)。形参 `As <类型>`
    // 原文记在 srcTypeName, 变量声明才记 variableTypeName。
    {
        std::string ddLower = Symbol::toLower(objExpr);
        auto* ddSym = symTab_.lookup(ddLower);
        if (ddSym && !ddSym->srcTypeName.empty()
            && Symbol::toLower(ddSym->srcTypeName) == "dataobject") {
            std::string memDD = Symbol::toLower(memName);
            std::string ddArg = dataObjectArgExpr(objExpr);
            if (memDD == "gettext")      return "vb6_oleDD_GetText(" + ddArg + ")";
            if (memDD == "getfilecount") return "vb6_oleDD_GetFileCount(" + ddArg + ")";
        }
    }

    // C30-2: TabStrip 的集合链在**实参打包**这条路上也要拦。
    // resolveComValue 只管"取值语句"那一条；拼字符串 / 当实参时走的是本函数，
    // 不断的话 SelectedItem.Index 会发成
    //   vb6_ComGetProp(vb6_ComGetObjectProp(hwnd, L"SelectedItem"), L"Index")
    // ⇒ 运行期 Run-time error 438（实测 .build/probe/verify_tab.ps1 拓到的弹框）。
    {
        std::string memTs = Symbol::toLower(memName);
        std::string hwndTs = tabStripHwndVarOfExpr(objExpr);
        const bool selTs  = objExpr.find("L\"SelectedItem\"") != std::string::npos;
        const bool tabsTs = objExpr.find("L\"Tabs\"") != std::string::npos;
        if (!hwndTs.empty() && selTs && memTs == "index")
            return "vb6_TabStrip_GetSelectedIndex((void*)" + hwndTs + ")";
        if (!hwndTs.empty() && tabsTs && memTs == "count")
            return "vb6_TabStrip_TabsCount((void*)" + hwndTs + ")";
        if (!hwndTs.empty() && tabsTs && (memTs == "caption" || memTs == "key")) {
            std::string keyLit;
            std::string idx = tabStripTabIndexArgOfExpr(objExpr, &keyLit);
            if (!keyLit.empty() && idx.empty())
                idx = "vb6_TabStrip_GetTabIndexByKey((void*)" + hwndTs
                    + ", (void*)(vb6_BSTR_FromStr(L\"" + keyLit + "\")))";
            if (!idx.empty()) {
                return std::string(memTs == "caption" ? "vb6_TabStrip_GetTabCaption"
                                                    : "vb6_TabStrip_GetTabKey")
                     + "((void*)" + hwndTs + ", " + idx + ")";
            }
        }
    }

    // 账 #299 第二十一刀: 同一枚唯一出口 (本函数只管"被当对象/实参用"那一头)。
    {
        std::string collObj = memberCollectionObjectExpr(objExpr, memName);
        if (!collObj.empty()) return collObj;
    }

    // C29-OLE: `OLE1.Object` (被当实参/整体赋值的场合, 如 `Set o = OLE1.Object`)。
    if (Symbol::toLower(memName) == "object") {
        std::string ocBare = oleConNameOfExpr(objExpr);
        if (!ocBare.empty())
            return "vb6_OleCon_GetObject((void*)vb6_hwnd_" + ocBare + ")";
    }

    // 前期绑定: 利用签名确定返回类型
    if (isEarlyBoundCom_ && earlyBoundSym_) {
        const Symbol* rawComSym = earlyBoundSym_;
        if (isRawVtableSymbol(rawComSym)) {
            ComSigView svRaw = comSigViewOf(rawComSym, memName);
            std::string rawGet;
            bool rawNoArg = svRaw.isGet;
            if (!rawNoArg && svRaw.found && svRaw.sig) {
                rawNoArg = true;
                for (const auto& pR : svRaw.sig->params) {
                    if (!pR.isRetVal) { rawNoArg = false; break; }
                }
            }
            if (rawNoArg && emitRawVtableGetterExpr(rawComSym, objExpr, memName, svRaw.sig, rawGet)) {
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                isComMarker_ = false;
                return rawGet;
            }
        }
        isEarlyBoundCom_ = false;
        const Symbol* comSym = earlyBoundSym_;
        earlyBoundSym_ = nullptr;
        std::string getter = comGetterExpr(comSigViewOf(comSym, memName), objExpr, memName);
        if (!getter.empty()) return getter;
    }

    // 后期绑定: 按 packer 反推解封类型 —— 这张表与 comMarkerValueForWrite 同一份口径
    // （Boolean 走 Int 档是 resolveComMarkerForPack 一直以来的答案）。
    if (packFnHint == "vb6_ComPackObject") {
        return "vb6_ComGetObjectProp(" + objExpr + ", L\"" + memName + "\")";
    } else if (packFnHint == "vb6_ComPackBSTR" || packFnHint.empty()) {
        return "vb6_ComGetStringProp(" + objExpr + ", L\"" + memName + "\")";
    } else if (packFnHint == "vb6_ComPackInt") {
        return "vb6_ComGetIntProp(" + objExpr + ", L\"" + memName + "\")";
    } else if (packFnHint == "vb6_ComPackBool") {
        return "vb6_ComGetIntProp(" + objExpr + ", L\"" + memName + "\")";
    } else if (packFnHint == "vb6_ComPackDouble") {
        return "vb6_ComGetDoubleProp(" + objExpr + ", L\"" + memName + "\")";
    }
    // vb6_ComPackVariant / Fix 030 vb6_ComPackValue: 需要把 COM 返回的 VARIANT* 转成 vb6_VARIANT
    if (packFnHint == "vb6_ComPackVariant" || packFnHint == "vb6_ComPackValue") {
        // 账 #305 第二百六十一刀「甲」(读路径, 第二格): 走到这里 marker **一定**在场上
        // (上面 `if (!isComMarker_) return "";` 已经把不在场的都挡掉了), 而 lastExpr_ 停在
        // **对象**表达式上 —— 前面那一格以前在这里也照抄了一遍, 于是链式成员读
        // (`.Extender.Left` 当实参) 在这里又被丢掉一次。这一格的答案只有一种形状:
        // 把这枚 marker 读成属性读, 再交给 VariantFromComResult 收所有权。
        // Fix 143: 裸 marker (实参是 obj.Prop 形态, emitExpr 后 lastExpr_ 停在
        // 对象表达式上) — 不能把对象本身当值打包, 否则
        //   cboThemes.AddItem iTheme.Name → AddItem(iTheme)
        // 列表条目全变成指针值 ("???" 乱码). 按通用路径生成属性读取再转 VARIANT.
        return "vb6_VariantFromComResult(vb6_ComGetProp(" + objExpr + ", L\"" + memName + "\"))";
    }
    return "";
}
} // namespace vb6c3
