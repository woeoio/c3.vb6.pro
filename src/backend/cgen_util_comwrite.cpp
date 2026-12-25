#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_util_comwrite.cpp: COM 左值改写 (链式写 / LValue 重写 / Let 参数打包) ---


// ============================================================
// Fix 090ae: 链式 COM 默认属性索引赋值 (P25b helper, 原内联于 AssignmentStmt)
// VB: dic(a)(b) = v 或  Set dic(a)(b) = v — 多层默认属性/Item 索引写.
// emitExpr(target) 只支持链式读 (生成 vb6_VariantFromComResult(vb6_ComCall(...))
// 的 rvalue, 作为 LHS 触发 C2440). 这里逐层把中间层结果解包为对象
// (vb6_ComCallObject = ComCall+UnpackObject), 对最外层用 vb6_ComSetPropArg.
// AssignmentStmt/SetStmt 共用.
// ============================================================
// C30-2: TabStrip 集合链的**写**侧（`Tabs(i).Caption = …` / `.Key` / `.Image` / `.Selected` /
// `SelectedItem.Index = n`）。
// 改前这五形全部落 `vb6_ComSetProp(vb6_ComCallObject(…), L"Caption", …)` —— 拿 HWND
// 当 IDispatch，编得过、写进去一声不响（实测 .build/probe/p3 的发码基线）。
// 两条 AssignmentStmt / SetStmt 码头各调一道（顺序：在本函数前排不掉的那几条链写之后）。
bool CCodeGen::tryEmitTabStripChainWrite(Expr* targetNode, Expr* valueNode) {
    TabChainView v;
    if (!tabStripChainViewOf(targetNode, v)) return false;
    if (!valueNode) return false;
    const std::string hwnd = tabStripHwndTextOf(v);

    // 值先算（VB6 先求右值；与既有 COM 写一致）
    emitExpr(*valueNode);
    const std::string val = lastExpr_;
    const std::string sel = "vb6_TabStrip_GetSelectedIndex((void*)" + hwnd + ")";

    if (v.sub == "selecteditem") {
        if (v.member == "index") {
            c_.emitLine("vb6_TabStrip_SetSelectedIndex((void*)" + hwnd + ", (int32_t)(" + val + "));"
                        "  /* TabStrip.SelectedItem.Index */");
            return true;
        }
        // SelectedItem.Caption / .Key 写 = 改当前选中那一页的标题/键
        if (v.member == "caption" || v.member == "key") {
            c_.emitLine(std::string(v.member == "caption" ? "vb6_TabStrip_SetTabCaption"
                                                           : "vb6_TabStrip_SetTabKey")
                        + "((void*)" + hwnd + ", " + sel + ", (void*)(" + val + "));"
                          "  /* TabStrip.SelectedItem." + v.member + " */");
            return true;
        }
        return false;
    }
    if (!v.idxArg) return false;
    emitExpr(*v.idxArg);
    const std::string arg = lastExpr_;
    const std::string idx = (inferExprType(*v.idxArg) == Vb6Type::String)
        ? ("vb6_TabStrip_GetTabIndexByKey((void*)" + hwnd + ", (void*)(" + arg + "))")
        : ("((int32_t)(" + arg + "))");

    if (v.member == "caption") {
        c_.emitLine("vb6_TabStrip_SetTabCaption((void*)" + hwnd + ", " + idx
                    + ", (void*)(" + val + "));  /* TabStrip.Tabs(i).Caption */");
        return true;
    }
    if (v.member == "key") {
        c_.emitLine("vb6_TabStrip_SetTabKey((void*)" + hwnd + ", " + idx
                    + ", (void*)(" + val + "));  /* TabStrip.Tabs(i).Key */");
        return true;
    }
    if (v.member == "tooltiptext" || v.member == "tooltip") {
        c_.emitLine("vb6_TabStrip_SetTabToolTipText((void*)" + hwnd + ", " + idx
                    + ", (void*)(" + val + "));  /* TabStrip.Tabs(i).ToolTipText */");
        return true;
    }
    if (v.member == "image") {
        c_.emitLine("vb6_TabStrip_SetTabImage((void*)" + hwnd + ", " + idx
                    + ", (int32_t)(" + val + "));  /* TabStrip.Tabs(i).Image */");
        return true;
    }
    if (v.member == "selected") {
        // True → 选中该页。False **不发**：VB6 的 TabStrip 没有“全不选”这个状态，
        // 照 TCM_SETCURSEL(-1) 写会让原生控件清掉选中，比 VB6 多出一个可观测差异。
        c_.emitLine("if ((" + val + ") != 0) vb6_TabStrip_SetSelectedIndex((void*)" + hwnd
                    + ", " + idx + ");  /* Tabs(i).Selected = True */");
        return true;
    }
    return false;
}

bool CCodeGen::tryEmitChainedComWrite(Expr* targetNode, Expr* valueNode) {
    std::vector<IndexOrCallExpr*> chain;
    Expr* cur = targetNode;
    while (cur && cur->kind == ASTNodeKind::IndexOrCallExpr) {
        chain.push_back(static_cast<IndexOrCallExpr*>(cur));
        cur = static_cast<IndexOrCallExpr*>(cur)->callee.get();
    }
    if (chain.size() < 2 || !cur || cur->kind != ASTNodeKind::IdentifierExpr) {
        return false;
    }
    auto& rootId25 = static_cast<IdentifierExpr&>(*cur);
    std::string rootLower25 = Symbol::toLower(rootId25.name);
    bool rootIsCom25 = knownObjectVars_.count(rootLower25)
                    || knownVariantVars_.count(rootLower25)
                    || knownTypedComVars_.count(rootLower25);
    // Fix 090e: 根也可以是"模块默认成员属性" — PropertyGet 返回 COM 对象
    // (如 cIni.Root 的 VB_UserMemId=0 默认成员, 返回 Dictionary) 时,
    // Root(Section)(Key) = v 与 dic(Section)(Key) = v 同构. emitExpr(Root)
    // 生成 vb6_cIni_prop_get_Root((void*)me) 调用文本作为链起点.
    // 判定: 该返回类型符号带 comDefaultMemberName (Dictionary→Item).
    Symbol* rootRtSym25 = nullptr;  // root 返回的 COM 类型符号 (默认成员名来源)
    if (!rootIsCom25) {
        Symbol* rootSym25 = symTab_.lookupModule(rootId25.name);
        if (rootSym25 && rootSym25->kind == SymbolKind::PropertyGet
            && !rootSym25->variableTypeName.empty()) {
            rootRtSym25 = lookupDotted(rootSym25->variableTypeName);
            if (rootRtSym25 && !rootRtSym25->comDefaultMemberName.empty()) {
                rootIsCom25 = true;
            }
        }
    }
    // Fix 090ae: 根也可以是"当前类的 void* COM 字段" — me->Data 这类 COM 字段
    // (Dim Data As New Dictionary) 的 Data(L)(C) = v 链式写. knownObjectVars_/
    // knownTypedComVars_ 只注册局部/参数, 不含类字段; 类 void* 字段在
    // classVoidFieldMap_ (driver 预扫描, 键=模块名, 集合=字段名小写含 m_ 变体).
    if (!rootIsCom25 && isClassModule_ && classVoidFieldMap_) {
        auto itV90ae = classVoidFieldMap_->find(moduleName_);
        if (itV90ae != classVoidFieldMap_->end()
            && (itV90ae->second.count(rootLower25)
                || itV90ae->second.count("m_" + rootLower25))) {
            rootIsCom25 = true;
        }
    }
    if (!rootIsCom25) return false;

    // 默认成员名: 优先 root 返回类型符号 (Dictionary→Item), 其次类型化 COM
    // 变量注册, 回退 "Item"
    std::string defMem25 = "Item";
    if (rootRtSym25 && !rootRtSym25->comDefaultMemberName.empty()) {
        defMem25 = rootRtSym25->comDefaultMemberRealName;
    } else {
        auto itTyped25 = knownTypedComVars_.find(rootLower25);
        if (itTyped25 != knownTypedComVars_.end()
            && !itTyped25->second->comDefaultMemberName.empty()) {
            defMem25 = itTyped25->second->comDefaultMemberRealName;
        }
    }
    std::string defMemLit25 = "L\"" + defMem25 + "\"";
    // 打包某层索引参数为 (void*[]){pack(a),...} 字符串
    auto packLayer25 = [&](IndexOrCallExpr& ic, std::vector<std::string>& out) -> int32_t {
        for (size_t j = 0; j < ic.positional.size(); j++) {
            std::string packFn25 = comPackExpr(*ic.positional[j]);
            emitExpr(*ic.positional[j]);
            { std::string r25 = resolveComMarkerForPack(packFn25); if (!r25.empty()) lastExpr_ = r25; }
            out.push_back(packArgValue(packFn25, lastExpr_, ic.positional[j].get()));
        }
        return (int32_t)ic.positional.size();
    };
    emitExpr(*cur);  // 根对象表达式 (COM 变量 / me->Field / PropertyGet 调用)
    std::string accExpr25 = std::move(lastExpr_);
    // chain[0]=最外层索引, chain[last]=最内层索引. 先按最内→外取对象,
    // 即逆序遍历 chain 深度层 (除最外层), 每层取默认成员对象
    for (int32_t i = (int32_t)chain.size() - 1; i >= 1; i--) {
        std::vector<std::string> packedMid;
        int32_t argcMid = packLayer25(*chain[i], packedMid);
        std::string arrMid = "(void*[]){";
        for (size_t k = 0; k < packedMid.size(); k++) {
            if (k > 0) arrMid += ", ";
            arrMid += packedMid[k];
        }
        arrMid += "}";
        accExpr25 = "vb6_ComCallObject(" + accExpr25 + ", " + defMemLit25
                  + ", " + arrMid + ", " + std::to_string(argcMid) + ")";
    }
    // 最外层: 带索引属性 Put
    std::vector<std::string> packedOut25;
    int32_t argcOut25 = packLayer25(*chain[0], packedOut25);
    std::string arrOut25 = "(void*[]){";
    for (size_t k = 0; k < packedOut25.size(); k++) {
        if (k > 0) arrOut25 += ", ";
        arrOut25 += packedOut25[k];
    }
    arrOut25 += "}";
    emitExpr(*valueNode);
    std::string valExpr25 = std::move(lastExpr_);
    std::string packVal25 = comPackExpr(*valueNode);
    // Fix <vbeclipse>: 实参本身是 COM 属性读 (`.RefId` / `.Ratio` 这类 With 块内
    // 成员) 时, emitExpr 只留下接收者对象表达式, 成员名还挂在 comMemberName_ 上。
    // 不消费就整体丢失 —— 生成的 vb6_ComPackBSTR(_vb6_with_1) 把接收者当值打包,
    // 而 frmViewSnapshot.frm:106-107
    //   li.SubItems(1) = .RefId   → vb6_ComPackBSTR(vb6_VariantFromComResult(vb6_ComCall(_vb6_with_1, L"RefId", NULL, 0)))
    // 的实参已是 vb6_VARIANT 结构体, 与 packer 期望的 const wchar_t* / double 不匹配
    // → C2440 (4 处: 181/182/205/206)。
    // 与 cgen_assign_com_prop.inc 同名 Fix 110i 同一处理: 账 #260 把那张「packer →
    // 解封类型」的表收进 comMarkerValueForWrite 一处，这里是它的消费点之一（另一处
    // 消费点漏了在 With 那一支，就是本账）。
    valExpr25 = comMarkerValueForWrite(packVal25, valExpr25);
    c_.emitLine("vb6_ComSetPropArg(" + accExpr25 + ", " + defMemLit25 + ", "
                + arrOut25 + ", " + std::to_string(argcOut25) + ", "
                + packVal25 + "(" + valExpr25 + "));  /* COM chained default-prop assign (P25b) */");
    return true;
}


// ============================================================
// Fix 010r-16: COM/Property-Get 左值重写辅助函数实现
// ============================================================
bool CCodeGen::tryRewriteCOMLvalue(const std::string& target, const std::string& value,
                                   Expr* valueExpr, bool isSet) {
    if (target.empty()) return false;

    // 第383格 (VBMAN ActiveX DLL): 晚绑定 Set 的左值文本被包了一层
    // `vb6_VariantFromComResult(...)`，于是下面 Pattern A/C/D2 的前缀判据全部落空，
    // 兜到「取引用 + 退旧值」三步，对**调用结果**取址赋值 ⇒
    //   C2102「& 要求左值」+ C2440「void* → vb6_VARIANT」
    // （cHttpServerRouter.c:36 实测：`Set Dic(N).Item(RouteName) = Item`）。
    // Pattern A 本来就是为这一形写的（「Set dict.Item(k) = v」），只需把这层
    // 纯传递的装箱包装剥掉；内层文本原样下传，其余判据一字不改。
    {
        static const std::string kWrap383 = "vb6_VariantFromComResult(";
        if (target.rfind(kWrap383, 0) == 0 && target.back() == ')') {
            int depth383 = 0;
            size_t end383 = std::string::npos;
            for (size_t i383 = kWrap383.size() - 1; i383 < target.size(); i383++) {
                if (target[i383] == '(') depth383++;
                else if (target[i383] == ')') {
                    depth383--;
                    if (depth383 == 0) { end383 = i383; break; }
                }
            }
            if (end383 == target.size() - 1) {
                const std::string inner383 = target.substr(
                    kWrap383.size(), target.size() - kWrap383.size() - 1);
                if (inner383.rfind("vb6_ComCall(", 0) == 0
                    || inner383.rfind("vb6_ComCallByDispid(", 0) == 0) {
                    return tryRewriteCOMLvalue(inner383, value, valueExpr, isSet);
                }
            }
        }
    }

    // 工具 lambda: 在 target 中查找首个顶层括号 (跳过嵌套括号), 返回 '(' 与 ')'
    // 的位置; 找不到返回 npos.
    auto findCallParens = [](const std::string& s, size_t startAt) -> std::pair<size_t, size_t> {
        size_t openPos = std::string::npos;
        for (size_t i = startAt; i < s.size(); ++i) {
            if (s[i] == '(') { openPos = i; break; }
        }
        if (openPos == std::string::npos) return {std::string::npos, std::string::npos};
        int depth = 0;
        for (size_t i = openPos; i < s.size(); ++i) {
            if (s[i] == '(') depth++;
            else if (s[i] == ')') {
                depth--;
                if (depth == 0) return {openPos, i};
            }
        }
        return {std::string::npos, std::string::npos};
    };
    // 工具 lambda: 按顶层逗号分割调用实参 (跳过括号/方括号/花括号内的逗号), 每段 trim.
    auto splitTopLevelArgs = [](const std::string& s) -> std::vector<std::string> {
        std::vector<std::string> out;
        if (s.empty()) return out;
        int depth = 0;
        size_t start = 0;
        for (size_t i = 0; i < s.size(); ++i) {
            char ch = s[i];
            if (ch == '(' || ch == '[' || ch == '{') { depth++; }
            else if (ch == ')' || ch == ']' || ch == '}') { if (depth > 0) depth--; }
            else if (ch == ',' && depth == 0) {
                out.push_back(s.substr(start, i - start));
                start = i + 1;
            }
        }
        out.push_back(s.substr(start));
        for (auto& seg : out) {
            size_t b = seg.find_first_not_of(" \t");
            if (b == std::string::npos) { seg.clear(); continue; }
            size_t e = seg.find_last_not_of(" \t");
            seg = seg.substr(b, e - b + 1);
        }
        return out;
    };

    // ---- P20-42: SSTab 索引属性的写 ----
    // 读侧 (cgen_expr_call_callee_member.inc) 已把 `SSTab1.TabCaption(0)` 改道成
    // vb6_SSTab_GetTabCaption(hwnd, 0) —— 它既不是左值, 也不带 vb6_ComCall 前缀,
    // 下面的 Pattern A 匹配不到。所以这里把 Get 换回对应的 Set, 原样带上实参。
    // value 不加 comPack: RTL 的 Set 形参是 void* bstr / int32_t, 直接给原表达式
    // (字符串侧此时已经是 vb6_BSTR_FromStr(...))。
    {
        static const char* kTsGet[3] = { "vb6_SSTab_GetTabCaption(", "vb6_SSTab_GetTabVisible(",
                                         "vb6_SSTab_GetTabToolTipText(" };
        static const char* kTsSet[3] = { "vb6_SSTab_SetTabCaption(", "vb6_SSTab_SetTabVisible(",
                                         "vb6_SSTab_SetTabToolTipText(" };
        for (int tsI = 0; tsI < 3; tsI++) {
            std::string getPfx = kTsGet[tsI];
            if (target.compare(0, getPfx.size(), getPfx) != 0) continue;
            size_t tsOpen = target.find('(');
            size_t tsClose = target.rfind(')');
            if (tsOpen == std::string::npos || tsClose == std::string::npos
                || tsClose < tsOpen) continue;
            std::string tsArgs = target.substr(tsOpen + 1, tsClose - tsOpen - 1);
            c_.emitLine(std::string(kTsSet[tsI]) + tsArgs + ", " + value
                        + ");  /* SSTab indexed prop assignment */");
            return true;
        }
    }

    // ---- C30-6: MSHFlexGrid / MSFlexGrid 的带下标属性写 ----
    // 读侧 (cgen_expr_call_callee_member.inc) 已经发成 vb6_MshFlexGrid_GetXxx(hwnd, …)，
    // 它既不是左值也不带 vb6_ComCall 前缀，Pattern A 匹配不到。这里只换函数名，
    // 实参原样带（含两参的 TextMatrix(r,c)）—— RTL 的 Set 尾参收 const void*（字符串）
    // 或 int32_t（数值），所以 value 不要再包 comPack。
    {
        static const char* kFgGet[6] = {
            "vb6_MshFlexGrid_GetText(", "vb6_MshFlexGrid_GetTextMatrix(",
            "vb6_MshFlexGrid_GetTextArray(", "vb6_MshFlexGrid_GetColWidth(",
            "vb6_MshFlexGrid_GetRowHeight(", "vb6_MshFlexGrid_GetColAlignment(" };
        static const char* kFgSet[6] = {
            "vb6_MshFlexGrid_SetText(", "vb6_MshFlexGrid_SetTextMatrix(",
            "vb6_MshFlexGrid_SetTextArray(", "vb6_MshFlexGrid_SetColWidth(",
            "vb6_MshFlexGrid_SetRowHeight(", "vb6_MshFlexGrid_SetColAlignment(" };
        for (int fgI = 0; fgI < 6; fgI++) {
            std::string getPfx = kFgGet[fgI];
            if (target.compare(0, getPfx.size(), getPfx) != 0) continue;
            size_t fgOpen = target.find('(');
            size_t fgClose = target.rfind(')');
            if (fgOpen == std::string::npos || fgClose == std::string::npos
                || fgClose < fgOpen) continue;
            std::string fgArgs = target.substr(fgOpen + 1, fgClose - fgOpen - 1);
            c_.emitLine(std::string(kFgSet[fgI]) + fgArgs + ", " + value
                        + ");  /* MSHFlexGrid indexed prop assignment */");
            return true;
        }
    }

    // ---- Pattern A: vb6_ComCall(obj, L"Item", args, n) = value ----
    // vb6_ComCall 返回 VARIANT*, 不是左值. 改走 vb6_ComSetPropArg (内部
    // DISPATCH_PROPERTYPUT|PUTREF).
    if (target.find("vb6_ComCall") == 0) {
        auto parens = findCallParens(target, 0);
        if (parens.first != std::string::npos && parens.second != std::string::npos) {
            std::string callArgs = target.substr(parens.first + 1,
                                                 parens.second - parens.first - 1);
            std::string packFn = valueExpr ? comPackExpr(*valueExpr) : "vb6_ComPackVariant";
            std::string tag = isSet ? "Set" : "Let";
            // 第386格: 按类生成的完整打包调用（`vb6_ComPack_<类>(实例)`）不能被当成
            // "打包器名字" 再套一层 —— 它自己就交回堆 VARIANT*（见 cgen_com.cpp
            // emitClassFactory），与 vb6_ComPackValue/Variant/Object 那一族同名不同义。
            const bool classFactoryPack385 = packFn.rfind("vb6_ComPack_", 0) == 0;
            // 第385格: Set 进对象位（`Set d.Item("k") = o`）的值必须按**对象**打包。
            // 此前不管 Set/Let 都走 comPackExpr，工程类实例交 `vb6_ComPackValue(o)` ——
            // 裸 `vb6_cls_X*` 被当 VT_DISPATCH 原样递出，对端 AddRef 时把结构体首字段
            // `__comObj` 当 vtable ⇒ 0xC0000005（探针实测）. 改走 packArgValue 那条
            // **借用打包**出口（`vb6_ComPackVB6InstanceBorrowed`，与 `d.Add "x", o` 同一条）。
            // 第386格: `Set d.Item("k") = New X` 是**另一种**对象值 —— comPackExpr 已经
            // 答出按类生成的 `vb6_ComPack_X(...)`（经 __comObj 包装成真 IDispatch，且
            // 把实例销毁权一起交给 VARIANT）。它的返回值就是本函数要的那枚堆 VARIANT*,
            // 再套一层 ComPackObject 等于把**裸实例指针**当 IDispatch 递出去 ⇒ 同一处 AV
            // （探针 P2 实测）。所以只对"单值打包器"换档：`vb6_ComPack_<类>` 这一族
            // （`vb6_ComPack_` 前缀，下划线紧跟 Pack）原样直发。
            const std::string packed = valueExpr
                ? packArgValue(classFactoryPack385 ? packFn
                                                   : (isSet ? "vb6_ComPackObject" : packFn),
                               value, valueExpr)
                : (packFn + "(" + value + ")");
            c_.emitLine("vb6_ComSetPropArg(" + callArgs + ", " + packed +
                        ");  /* COM Item assignment (Pattern A, " + tag + ") */");
            return true;
        }
    }

    // ---- Pattern F: vb6_ComGetStringProp(obj, L"Prop") = value ----
    // With-block ClassInstance member: 当 Property 在跨模块符号表里找不到时,
    // codegen 会走 "vb6_ComGetStringProp(_vb6_with_X, L\"Prop\")" 路径; 但读路径
    // 产生的 wchar_t* 不是左值, 赋值触发 C2106. 改走 vb6_ComSetProp.
    // 另外也匹配 vb6_ComGetIntProp / vb6_ComGetDoubleProp / vb6_ComGetObjectProp.
    const std::vector<std::string> comGetFns = {
        "vb6_ComGetStringProp", "vb6_ComGetIntProp", "vb6_ComGetDoubleProp",
        "vb6_ComGetObjectProp", "vb6_ComGetProp"
    };
    // 晚绑定读先被包进 VARIANT 盒: `vb6_VariantFromComResult(vb6_ComGetProp(...))`
    // (类型未知的 COM 属性读: 见 comGetterExprForRetCType 的兜底档). 盒子同样不是
    // 左值 —— `Variant 数组(i).Value = False` 这类晚绑定属性写会发成
    //   vb6_VariantFromComResult(vb6_ComGetProp(...)) = ...
    // ⇒ C2106 (UserControls.c). 剥掉盒子后按 Pattern F 改写成 ComSetProp。
    std::string fTarget = target;
    static const std::string kVarBox = "vb6_VariantFromComResult(";
    while (fTarget.size() > kVarBox.size() + 1 && fTarget.compare(0, kVarBox.size(), kVarBox) == 0
           && fTarget.back() == ')') {
        fTarget = fTarget.substr(kVarBox.size(), fTarget.size() - kVarBox.size() - 1);
    }
    for (const auto& fnName : comGetFns) {
        if (fTarget.find(fnName) == 0) {
            auto parens = findCallParens(fTarget, 0);
            if (parens.first != std::string::npos && parens.second != std::string::npos) {
                std::string callArgs = fTarget.substr(parens.first + 1,
                                                      parens.second - parens.first - 1);
                // isSet=true => 对象引用语义, 用 PackObject (DISPATCH_PROPERTYPUTREF)
                // isSet=false => Let 语义, 用 comPackExpr 推断
                std::string packFn = isSet ? "vb6_ComPackObject"
                                  : (valueExpr ? comPackExpr(*valueExpr) : "vb6_ComPackVariant");
                std::string tag = isSet ? "Set" : "Let";
                c_.emitLine("vb6_ComSetProp(" + callArgs + ", " + packFn + "(" + value +
                            "));  /* COM prop assignment (Pattern F, " + tag + ") */");
                return true;
            }
        }
    }

    // ---- Pattern C/D2: vb6_X_prop_get_Y(args) = value ----
    // Property Get 用作 LHS. 改写为 prop_let_Y(args, value) (Let) 或
    // prop_set_Y(args, value) (Set).
    // Fix 084i: 也匹配 prop_set_/prop_let_ 前缀 — 当属性只有 PropertySet
    // (无 Get) 时 emitExpr 直接生成 vb6_cX_prop_set_Y(obj) 单参数形式,
    // 追加 value 参数改写成完整调用, 避免 prop_set_(obj) = value 左值错误.
    {
        const char* verbs[] = {"prop_get_", "prop_set_", "prop_let_"};
        size_t pgPos = std::string::npos;
        std::string matchedVerb;
        for (const char* v : verbs) {
            size_t p = target.find(v);
            if (p != std::string::npos) { pgPos = p; matchedVerb = v; break; }
        }
        if (pgPos != std::string::npos) {
            auto parens = findCallParens(target, pgPos);
            if (parens.first != std::string::npos && parens.second != std::string::npos) {
                // 账 #191-b: prop_get_ 那一段**后面还挂着一层成员** —— VB6 的
                //   ucChartBar1(i).Font.Size = Me.ScaleHeight / 15 / 50
                // 改写到这里时 target 已是 `vb6_ucChartBar_prop_get_Font(recv).Size`。
                // 下面那段是字符串级改写, 它只取 prop_get_ 那一段、尾巴整段丢掉,
                // 于是发成 prop_let_Font(recv, <double>): 成员名没了, 值实参的槽还是
                // vb6_ComIface_Font* (实测 Form2.c 471-477 四条 C2440, 工程直接编不过)。
                // VB6 语义是「取回那枚对象, 再对它做一层写」, 而 StdFont 本身是真
                // IDispatch ⇒ 交回 vb6_ComSetProp, 对象实参用**直发的 prop_get_**
                // (不是宿主窗口的 ComGetObjectProp —— UC 不可分发时那条恒 NULL,
                //  正是 #191 要治的那一半)。
                std::string tail191 = target.substr(parens.second + 1);
                {
                    size_t b191 = tail191.find_first_not_of(" \t");
                    if (b191 != std::string::npos) {
                        size_t e191 = tail191.find_last_not_of(" \t");
                        tail191 = tail191.substr(b191, e191 - b191 + 1);
                    } else tail191.clear();
                }
                if (!tail191.empty()) {
                    std::string sub191;
                    if (tail191.rfind("->", 0) == 0) sub191 = tail191.substr(2);
                    else if (tail191[0] == '.') sub191 = tail191.substr(1);
                    bool simple191 = !sub191.empty();
                    for (char ch : sub191) {
                        if (!isalnum(static_cast<unsigned char>(ch)) && ch != '_') {
                            simple191 = false;
                            break;
                        }
                    }
                    // 认不得的尾巴 (再往下的索引/更深一层) 交回通用路径: 那会发成非法
                    // 左值, 让 cl 当场翻红 —— 比静默丢掉成员名好。
                    if (!simple191) return false;
                    std::string packFn191 = isSet ? "vb6_ComPackObject"
                                        : (valueExpr ? comPackExpr(*valueExpr)
                                                     : "vb6_ComPackVariant");
                    c_.emitLine("vb6_ComSetProp(" + target.substr(0, parens.second + 1)
                                + ", L\"" + sub191 + "\", " + packFn191 + "(" + value
                                + "));  /* COM SetProp through prop_get_ object (Pattern C-tail) */");
                    return true;
                }
                std::string prefix = target.substr(0, pgPos);              // vb6_cX_
                std::string afterPg = target.substr(pgPos + matchedVerb.size(),
                                                    parens.first - (pgPos + matchedVerb.size()));
                std::string argsStr = target.substr(parens.first + 1,
                                                    parens.second - parens.first - 1);
                std::string newVerbs = (matchedVerb != "prop_get_") ? matchedVerb
                                      : (isSet ? "prop_set_" : "prop_let_");
                // Fix 270: **Set 方向必须重新裁决动词**, 不能沿用 emitExpr 交回的那一个。
                // emitExpr 把 LHS 当**读**上下文发射; 「Property Let 与 Property Set 同名
                // 并存」时它按 Let 胜出 (findClassMemberCallParams 的优先级), 于是
                // Set 语句的改写目标被钉成 prop_let_。
                //   实测 ComCtlsDemo CoolBar.ctl:2010
                //     Friend Property Let FBandChild(ByVal ID As Long, ByVal Value As Object)
                //       Set Me.FBandChild(ID) = Value      ' ← 本意是调 Property Set
                //     Friend Property Set FBandChild(...)  ' ← 真实实现
                //   ⇒ 发成 vb6_CoolBar_prop_let_FBandChild(me, ID, Value) —— 调回自己,
                //     无限递归 → 栈溢出 0xC00000FD (点 Command2 即退出)。
                // 判据与下方 Fix rev9 / Fix 268 同一把尺: 该类在该**写方向**确有访问器时,
                // 无条件用对应动词。查不到 (类名取不到 / 成员名经 cIdent 变形 / 该类只有
                // 另一个方向的访问器) 才退回上面那一行 —— 与改前逐字等价。
                // 只动 isSet 这一侧: Let 语句的动词沿用旧行为, 不新增回归面。
                if (isSet && newVerbs == "prop_let_" && prefix.rfind("vb6_", 0) == 0
                    && !afterPg.empty() && afterPg.find('(') == std::string::npos) {
                    std::string cls270 = prefix.substr(4);   // 去 "vb6_" → "cXx_"
                    if (!cls270.empty() && cls270.back() == '_') cls270.pop_back();
                    std::vector<ParameterInfo> sig270;
                    if (!cls270.empty()
                        && findClassMemberWriteParams(cls270, afterPg, /*isSet=*/true,
                                                      sig270)
                        && !sig270.empty()) {
                        newVerbs = "prop_set_";
                    }
                }
                // Fix <vbeclipse> rev9: **Property Set 的值槽是 ByRef 对象/类形参**
                // (C 侧 `void**` / `vb6_cls_X**`) 时, 值实参必须交付**槽地址**,
                // 不能交付对象指针本身。
                //
                // 根因: 定义侧 (makeParamCType) 对 `!isByVal` 一律加 `*`, 于是
                //   View.cls:77  Public Property Set View(ByRef NewView As Object)
                //     → void vb6_View_prop_set_View(vb6_cls_View* me, void** NewView)
                //     → 函数体 `Set m_View = NewView` 落成 me->m_View = (*NewView)
                //   ucPerspective.ctl:1398  Public Sub AddView(ByVal ViewId As String,
                //                                        ByRef View As Object)
                //     → void vb6_ucPerspective_AddView(..., void** View)
                // 而 Pattern C/D2 是**字符串级**改写: 它把 RHS 的 C 文本原样拼上去。
                // RHS 标识符 `View` 在 AddView 体内 emitExpr 出的是右值 `(*View)`
                // (读那个 ByRef 槽里的对象指针), 于是拼成
                //     vb6_View_prop_set_View(_vb6_with_32, (*View));
                // 被调方再解一层 → 拿**对象指针**当槽地址去读 → av read target=0x0
                // (x86 实测: `mov edx,[ecx]` / ecx=0), 崩在 Form_Load 里,
                // 整个 IDE 起不来。x64 上同一处更早地变成栈溢出/跳飞 (Long 存指针
                // + 手搓机器码的 MagneticWnd 把它放大成 24 帧重复的垃圾栈)。
                //
                // 为什么不能像 Let 那样"看着像右值就包": 判据必须落在**被调方槽的
                // C 类型**上 (makeParamCType 的 `!isByVal → +*`), 与改写目标是不是
                // prop_let_ 无关 —— `Property Set Icon(ByVal NewIcon As Picture)`
                // (cgen_setlet_set_prop.inc Fix 166 同款) 的槽是单指针, 包了就是
                // 传"指针的指针", 反而坏。
                //
                // 与 cgen_setlet_set_prop.inc:301-342 (Set Property 路径) 同款包装:
                // 那条路径早就包了 `&(void*){...}`, 只有本条 (With 块内 ClassInstance
                // 成员经 prop_get_ 改写) 漏了, 于是同一工程两种写法产出两种码。
                bool wrapSetSlotAddr9 = false;
                if (isSet && prefix.rfind("vb6_", 0) == 0 && !afterPg.empty()
                    && afterPg.find('(') == std::string::npos) {
                    std::string clsRev9 = prefix.substr(4);   // 去 "vb6_" → "cXx_"
                    if (!clsRev9.empty() && clsRev9.back() == '_') clsRev9.pop_back();
                    std::vector<ParameterInfo> setSigRev9;
                    if (!clsRev9.empty()
                        && findClassMemberWriteParams(clsRev9, afterPg, /*isSet=*/true,
                                                       setSigRev9)
                        && !setSigRev9.empty()) {
                        const ParameterInfo& valP9 = setSigRev9.back();
                        // 槽的 C 类型 = mapTypeRef(asType) (+'*' 当 !isByVal, 见
                        // makeParamCType)。只有"对象/类指针的指针"才要槽地址; 标量
                        // ByRef (int32_t* / BSTR*) 与 ByVal 对象 (单指针) 都不在此列。
                        // 走 mapTypeRef 而不是手列类型名 —— 定义侧也是它, 两边不会
                        // 各说一套 (同 cParamClassPtrType 的设计理由)。
                        const std::string vt9 =
                            cTypeForDeclaredTypeName(valP9.typeRefName);
                        const bool isObjPtrSlot9 =
                            !valP9.isByVal
                            && (vt9 == "void*" || vt9.compare(0, 8, "vb6_cls_") == 0
                                || vt9.compare(0, 10, "vb6_ivref_") == 0
                                || vt9.compare(0, 13, "vb6_ComIface_") == 0);
                        if (isObjPtrSlot9) {
                            // RHS 已是槽地址 (&x) / 复合字面量 (&(T){..}) / ComPack
                            // 结果 / NULL ⇒ 原样交付, 别套第二层。
                            // b907: NULL/0 是空对象指针，不是槽地址 —— ByRef 对象槽
                            // 必须收 &(void*){NULL}，否则 setter 解引用 (*NewPic) 崩在 0。
                            const bool alreadyAddr9 =
                                value.empty() || (value[0] == '&')
                                || value.rfind("vb6_ComPack", 0) == 0;
                            if (!alreadyAddr9) wrapSetSlotAddr9 = true;
                        }
                    }
                }
                // Fix 090w: Property Let 末参 As Variant (cJson.Item Dat As Variant
                // ByRef / cCsv.Value ByVal Dat As Variant / cHttpServerCookieAttr.Expires
                // Let(v As Variant) — Get 无参) — 值实参 (vb6_Now() double / 666 int /
                // BSTR) 需打包成 vb6_VARIANT, 否则 Pattern C/D2 裸拼 → C2440
                // "double/int/BSTR → vb6_VARIANT(/ *)". 仅当改写目标是 prop_let_/
                // prop_set_ 且 **Let/Set 方向**末形参解析为 Variant 时打包 —
                // findClassMemberCallParams 按 Get > Function > Sub > Let > Set 优先,
                // 对 Get 有参/无参而 Let 末参才是 value 的属性 (Item(key),
                // Expires) 会取错方向, 故直接查 PropertyLet/PropertySet 符号.
                // 账 #305 第一百九十七刀: 值槽那一档由 writeValArgForParamSlot 一处回答
                // (下面 Fix 090w/156-B 的 Let 臂与 Fix 268 的 Set 臂都调它)。Fix <vbeclipse>
                // rev9 的「ByRef 对象槽交槽地址」改在两臂**之后**套 —— 先答值档、再决定要不要
                // 取址, 两问不再互相覆盖 (旧序里 Fix 268 一旦装箱就把 rev9 的 &(...) 整个丢掉)。
                std::string valArg = value;
                // Fix 159-A: 保存 Property Let 的**写方向**形参表, 供拼接值实参时
                // 定位 Value 的真实槽位 (见本函数尾部 newCall 构造).
                std::vector<ParameterInfo> letSig159;
                if (!isSet && newVerbs.find("prop_get_") == std::string::npos
                    && prefix.rfind("vb6_", 0) == 0 && !afterPg.empty()
                    && afterPg.find('(') == std::string::npos) {
                    std::string cls90w = prefix.substr(4);  // 去 "vb6_" → "cCsv_"
                    if (!cls90w.empty() && cls90w.back() == '_') cls90w.pop_back();
                    // Fix 091a: 写方向参数查找 (Phase A 模块作用域 Let 符号;
                    // Phase B Class 符号 memberLetParams — 覆盖 item$pl 等跨模块
                    // storageKey 冲突场景, 此时读方向 memberParams 只有 Get 的
                    // [key] 会取错方向).
                    const ParameterInfo* lastP90w = nullptr;
                    std::vector<ParameterInfo> writeP90w;
                    bool writeDirResolved90w = false;   // Fix 156-B
                    if (findClassMemberWriteParams(cls90w, afterPg, isSet, writeP90w)
                        && !writeP90w.empty()) {
                        lastP90w = &writeP90w.back();
                        writeDirResolved90w = true;
                        letSig159 = writeP90w;   // Fix 159-A
                    } else {
                        // fallback: 写方向也查不到时沿用旧 findClassMemberCallParams
                        // (Get 优先 — 可能取到 Get 方向参数, 此时保守不打包)
                        std::vector<ParameterInfo> letParams90w;
                        bool letBuiltin90w = false;
                        if (findClassMemberCallParams(cls90w, afterPg, letParams90w,
                                                      letBuiltin90w)
                            && !letParams90w.empty()) {
                            lastP90w = &letParams90w.back();
                        }
                    }
                    // Fix 251/156-B/169/159-B/090w 那一整问 (值槽发哪一档) 收进唯一主人
                    // writeValArgForParamSlot —— 账 #305 第一百九十七刀: Set 臂 (Fix 268)
                    // 是同一条问句的第二位消费者，判据不能再各问一半。
                    if (lastP90w) {
                        valArg = writeValArgForParamSlot(*lastP90w, writeDirResolved90w,
                                                         valueExpr, value);
                    }
                }
                // Fix 268: **Set** 方向的同一格。上面那段找写方向形参表的块被
                // `!isSet` 挡在门外, 于是 `Set X.Prop = <对象>` 的值实参从不装箱 ——
                // 而 `Property Set Prop(ByVal Value As Variant)` 的 C 形参是 vb6_VARIANT
                // ⇒ C2440 "无法从 int 转换为 vb6_VARIANT"。
                //   实测 ComCtlsDemo PagerForm.frm:49 `Set ToolBar1.ImageList = MainForm.ImageList1`
                //   (ToolBar.ctl:1728 `Property Set ImageList(ByVal Value As Variant)`,
                //    PagerForm.c:187)。同工程 VirtualControlsForm.c:221 是同形的
                //   `Set ListView1.SmallIcons = MainForm.ImageList1`, 走的是**另一条**
                //   码头, 交的是 `vb6_VariantFromValue(vb6_form_ctrl_MainForm_ImageList1())`。
                // 只在末形参确为 Variant 槽 (且不是类实例槽, 同 Fix 251/264 口径) 时装箱。
                if (isSet && prefix.rfind("vb6_", 0) == 0 && !afterPg.empty()
                    && afterPg.find('(') == std::string::npos
                    && newVerbs.find("prop_get_") == std::string::npos) {
                    std::string cls268 = prefix.substr(4);
                    if (!cls268.empty() && cls268.back() == '_') cls268.pop_back();
                    std::vector<ParameterInfo> setP268;
                    if (findClassMemberWriteParams(cls268, afterPg, true, setP268)
                        && !setP268.empty()) {
                        valArg = writeValArgForParamSlot(setP268.back(), true,
                                                         valueExpr, value);
                    }
                }
                // Fix <vbeclipse> rev9 (账 #305 第一百九十七刀搬到这里): ByRef 对象/类槽
                // 交的是**槽地址**，套在值档答完之后。
                if (wrapSetSlotAddr9) {
                    size_t p9 = valArg.find_first_not_of(" \t\r\n");
                    bool alreadySlotArg = p9 != std::string::npos
                        && (valArg[p9] == '&'
                            || valArg.compare(p9, 10, "vb6_ComPack") == 0);
                    if (!alreadySlotArg) valArg = "&(void*){" + valArg + "}";
                }
                // Fix 090ad: 只写属性 (无 Get, 如 Dictionary.key(OldKey)=NewKey) 的 LHS
                // target — emitExpr 按 prop_let_/prop_set_ 完整调用生成时 (读上下文
                // fallback 到 Let/Set), 对缺失的 value 形参也 pad 了默认值
                // (vb6_BSTR_Empty()), 例如 prop_let_key(me->m_Dict, OldKey,
                // vb6_BSTR_Empty()). 若括号实参顶层段数 == 业务形参数+1 (对象+全部
                // 形参含 value), 末段即被 pad 的 value 位 → 丢弃, 由真实 RHS value
                // 拼接补齐, 否则 C2197 参数太多 (Dictionary.c 110/162).
                std::string finalArgs = argsStr;
                bool valuePadDropped159ad = false;   // Fix 159-A: 090ad 弹掉占位 Value 时跳过重排
                if (matchedVerb != "prop_get_" && !argsStr.empty()
                    && prefix.rfind("vb6_", 0) == 0 && !afterPg.empty()
                    && afterPg.find('(') == std::string::npos) {
                    std::string clsCd2 = prefix.substr(4);  // 去 "vb6_" → "cXx_"
                    if (!clsCd2.empty() && clsCd2.back() == '_') clsCd2.pop_back();
                    if (!clsCd2.empty()) {
                        std::vector<ParameterInfo> paramsCd2;
                        bool builtinCd2 = false;
                        if (findClassMemberCallParams(clsCd2, afterPg, paramsCd2, builtinCd2)
                            && !paramsCd2.empty()) {
                            std::vector<std::string> topArgs = splitTopLevelArgs(argsStr);
                            if (topArgs.size() == paramsCd2.size() + 1 && topArgs.size() > 1) {
                                topArgs.pop_back();  // 移除被 pad 的 value 默认值
                                valuePadDropped159ad = true;   // Fix 159-A
                                finalArgs.clear();
                                for (size_t i = 0; i < topArgs.size(); i++) {
                                    if (i) finalArgs += ", ";
                                    finalArgs += topArgs[i];
                                }
                            }
                        }
                    }
                }
                std::string newCall;
                // Fix 159-A: Value 实参槽位修正.
                // VB6 的 Property Let 把被赋的值放在**声明末尾的业务形参** (Cell 的
                // 第 6 个业务参数), 而 C 签名把 Optional 的 `int _has_*` 标志统一追加在
                // 所有业务参数之后 → Value 并非最后一个 C 形参. 本函数此前一律把
                // valArg 直接拼在最后, 于是 Value 落进 _has_Row 槽, 4 个标志整体前移:
                //   VBFlexGrid1.Cell(FlexCellToolTipText, i, j) = "i/j info tip."
                //   → prop_let_Cell(me, 8, i, j, -1, -1, 1, 1, 0, 0, "…")
                //     (签名: me, Setting, Row, Col, RowSel, ColSel, Value, _has_×4)
                //   → MainForm.c 5 处成对 C2440 "int→vb6_VARIANT" + "vb6_VARIANT→int".
                // 修正: 解析到写方向参数表时, 把尾部恰好等于 Optional 形参个数的那几段
                // (即 _has_* 标志) 摘出来, 将 valArg 插到业务参数末尾、标志之前.
                // 严格前置条件 (段数 == 1 + 业务形参数 + Optional 数) 不满足时原样拼接,
                // 保持既有行为 (090ad 已把 pad 出的占位 Value 弹掉的场景即不满足).
                bool spliced159 = false;
                if (!finalArgs.empty() && letSig159.size() >= 2 && !valuePadDropped159ad) {
                    std::vector<std::string> seg159 = splitTopLevelArgs(finalArgs);
                    size_t nBiz159 = letSig159.size();   // 含末位 Value (其槽位待本处填)
                    size_t optCnt159 = 0;
                    for (const auto& p : letSig159) {
                        if (p.isOptional && !p.isParamArray) optCnt159++;
                    }
                    // finalArgs = [obj] + (业务形参 - Value) + _has_* 标志
                    size_t nFlag159 = (seg159.size() > nBiz159 - 1)
                                          ? (seg159.size() - nBiz159) : 0;
                    bool flagsLookSimple159 = nFlag159 > 0;
                    for (size_t i = seg159.size() - nFlag159;
                         i < seg159.size() && flagsLookSimple159; i++) {
                        for (char ch : seg159[i]) {
                            if (!isdigit(static_cast<unsigned char>(ch)) && ch != '-') {
                                flagsLookSimple159 = false;
                                break;
                            }
                        }
                    }
                    if (nFlag159 > 0 && nFlag159 == optCnt159 && flagsLookSimple159
                        && seg159.size() == (nBiz159 - 1) + nFlag159 + 1) {
                        std::string head159, tail159;
                        for (size_t i = 0; i + nFlag159 < seg159.size(); i++) {
                            if (i) head159 += ", ";
                            head159 += seg159[i];
                        }
                        for (size_t i = seg159.size() - nFlag159;
                             i < seg159.size(); i++) {
                            if (!tail159.empty()) tail159 += ", ";
                            tail159 += seg159[i];
                        }
                        newCall = prefix + newVerbs + afterPg + "(" + head159
                                + ", " + valArg + ", " + tail159 + ")";
                        spliced159 = true;
                    }
                }
                if (!spliced159) {
                    if (finalArgs.empty()) {
                        newCall = prefix + newVerbs + afterPg + "(" + valArg + ")";
                    } else {
                        newCall = prefix + newVerbs + afterPg + "(" + finalArgs + ", " + valArg + ")";
                    }
                }
                std::string tag = isSet ? "Set" : "Let";
                c_.emitLine(newCall + ";  /* Property " + tag + " via prop_get_ rewrite (Pattern C/D2) */");
                return true;
            }
        }
    }

    return false;
}


// ============================================================
// Fix 090w/090x: Property Let/Set 值实参打包 (声明见 cgen.hpp)
// ============================================================
std::string CCodeGen::packLetValueArg(const ParameterInfo& lastP, Expr* valueExpr,
                                      const std::string& val) {
    // ucSlider (Proyecto1.vbp): 形参写的是工程内 Public Enum (`As PictureAlignmentH`) 时,
    // 符号层只留下枚举名、语义档折成 Variant, 但 C 形参是 int32_t; 照 Variant 装箱会
    // 发 vb6_VariantFromValue(1) ⇒ C2440 (vb6_VARIANT → int32_t, PropPagLP.c 281/282).
    // 枚举在 C 侧一律按 Long 槽装配.
    if (lastP.type == Vb6Type::Variant && !lastP.typeRefName.empty()) {
        Symbol* esP = symTab_.lookup(lastP.typeRefName);
        if (!esP) esP = symTab_.lookupModule(lastP.typeRefName);
        if (esP && esP->kind == SymbolKind::EnumType) {
            if (lastP.isByVal) return "(int32_t)(" + val + ")";
            return "(&(int32_t){(" + val + ")})";
        }
    }
    // b907: 属性 Let/Set 的类实例/字体/控件接口形参默认 ByRef (C 侧 T**)。
    // 所有走 packLetValueArg 的站 (With 块、090h、With direct 等) 此前对 class 档
    // 只在默认分支原样返回：`With Item: .Font = UserControl.Font` 发成
    // prop_let_Font(item, vb6_UserControl_Font) ⇒ 被调方 `(*Font)` 把 Font 结构体
    // 首字 (Name BSTR) 当字体指针存进 tFont，随后 DrawItem 读坏地址 0x610054。
    // 与 Pattern C/D2 的 writeValArgForParamSlot 同口径: 先换对象出口, 再包临时槽地址。
    std::string clsPtr = cParamClassPtrType(lastP);
    if (clsPtr.empty() && !lastP.typeRefName.empty()) {
        std::string t = cTypeForDeclaredTypeName(lastP.typeRefName);
        if (t.compare(0, 13, "vb6_ComIface_") == 0) clsPtr = t;
    }
    if (!clsPtr.empty()) {
        std::string inner = deliverToClassSlot(clsPtr, val, valueExpr);
        if (!lastP.isByVal) {
            size_t p0 = inner.find_first_not_of(" \t\r\n");
            bool alreadySlot = p0 != std::string::npos
                && (inner[p0] == '&'
                    || inner.compare(p0, 10, "vb6_ComPack") == 0);
            if (!alreadySlot) inner = "&(" + clsPtr + "){" + inner + "}";
        }
        return inner;
    }
    if (lastP.type != Vb6Type::Variant) {
        // Fix 185: ByRef 值类型形参 (Property Let v As String/Boolean/Long/...)
        // 的 C 侧是 <T>* (BSTR* / int16_t* / int32_t*) — VB6 默认 ByRef.
        // 原先实参只传"值", 被调用方把该值当地址解引用: BSTR 值被当 BSTR* 使用
        // 时读到字符串头 4 字节当指针 → 非确定 0xC0000005 / 堆破坏
        // (cHttpServerSvr.c prop_let_WebRoot; cHttpServer.c CookieAttr.Path/HttpOnly
        //  /SameSite, m_oServer_ConnectionRequest). 用 C99 标量复合字面量取临时
        // 对象地址, 同时兼容非常量左值实参 (常量 (-1)、函数返回值
        // vb6_BSTR_FromStr(L"/")、prop_get_xxx()). 未列出的类型 (Object/UDT/
        // 数组/Date/Currency) 保持原样, 不改变既有行为.
        // Fix 249: **按值具体类型形参 ← Variant 实参 → 解箱**。VB6 在这一步做隐式
        //   转换, C 侧原样把整只 `vb6_VARIANT` 递进 BSTR/int16_t/float 形参 ⇒ C2440。
        //   实测 ComCtlsDemo RichTextBoxForm.frm:
        //     With CommonDialog1
        //         .FontName = RichTextBox1.SelFontName
        //         .FontBold = RichTextBox1.SelBold
        //         .FontSize = RichTextBox1.SelFontSize
        //     End With
        //   而 RichTextBox.ctl:2802/3097/3140 这三个属性声明都是
        //   `Property Get …() As Variant` ⇒ 生成的 C 返回 vb6_VARIANT ⇒
        //   vb6_CommonDialog_prop_let_FontName(_vb6_with_6, vb6_RichTextBox_prop_get_SelFontName(x))
        //   ⇒ C2440 vb6_VARIANT→BSTR / →int16_t / →float (RichTextBoxForm.c 400/405/410/
        //   417/422/429/436/443 共 8 条)。
        //   解箱档位与 cgen_expr_call_arg_variant.inc 的 Fix 092q/090r/049b 同口径
        //   (Long 档含 Integer/Byte/Boolean, Double 档含 Single/Date/Currency)。
        if (lastP.isByVal) {
            // Fix 091x (C2440 void*→float/double): 裸晚绑定读 (vb6_ComCall 结果) 也是
            // Variant 载体, 必须与本 switch 同口径解箱 —— 否则原样递进 float/int32_t
            // 形参 ⇒ 'function': cannot convert from 'void *' to 'float'.
            // 实测 PhotoDemon 每个 UserControl 的 UserControl_ReadProperties:
            //   `With PropBag` 里 `FontSize = .ReadProperty("FontSize", 10)`
            //   ⇒ vb6_pdDropDown_prop_let_FontSize(me, vb6_ComCall(...))
            //   (pdDropDown.c 985/986, pdSlider.c 1114…, 共 30 + 13 条)。
            const bool comRes091x = val.rfind("vb6_ComCall(", 0) == 0
                || val.rfind("vb6_ComCallByDispid(", 0) == 0
                || val.rfind("vb6_ComGetProp(", 0) == 0;
            if (!comRes091x && !isVariantSlot(val, nullptr)) return val;  // P1.3: ast 不可得 (val 为形参)
            const std::string varVal091x = comRes091x
                ? ("vb6_VariantFromComResult(" + val + ")") : val;
            switch (lastP.type) {
                case Vb6Type::String:
                    return "vb6_VariantToString(" + varVal091x + ")";
                case Vb6Type::Integer:
                    return "(int16_t)vb6_VariantToLong(" + varVal091x + ")";
                case Vb6Type::Boolean:
                    // VB6 的 Boolean 只有 -1/0; 共享 Integer 那一档会把 1 原样存下。
                    return "(int16_t)vb6_CBool((double)vb6_VariantToLong(" + varVal091x + "))";
                case Vb6Type::Long:
                    return "vb6_VariantToLong(" + varVal091x + ")";
                case Vb6Type::Byte:
                    return "(uint8_t)vb6_VariantToLong(" + varVal091x + ")";
                case Vb6Type::Single:
                    return "(float)vb6_VariantToDouble(" + varVal091x + ")";
                case Vb6Type::Double:
                case Vb6Type::Date:
                case Vb6Type::Currency:
                    return "vb6_VariantToDouble(" + varVal091x + ")";
                default:
                    return val;
            }
        }
        // 账 §56.59（C2440 桶 A 续）: ByRef 标量形参收到裸晚绑定结果
        // (`vb6_ComCall(...)` / `vb6_ComGetProp(...)`，C 侧是 void* 堆 VARIANT) 时
        // 也先按变体解箱，再取复合字面量地址。PhotoDemon pdResize.c 1061/1062、
        // pdHyperlink.c 976：`BoolProp = .ReadProperty("...", 0)` 旧发
        // `vb6_CBool((double)(vb6_ComCall(...)))` ⇒ void*→double C2440。
        // String 那一档仍走上方的 wrapToBSTR 口径（不在本分支重复）。
        const bool comResRef = val.rfind("vb6_ComCall(", 0) == 0
            || val.rfind("vb6_ComCallByDispid(", 0) == 0
            || val.rfind("vb6_ComGetProp(", 0) == 0;
        if (comResRef) {
            const std::string rvRef = "vb6_VariantFromComResult(" + val + ")";
            switch (lastP.type) {
                case Vb6Type::Integer:
                    return "(&(int16_t){((int16_t)vb6_VariantToLong(" + rvRef + "))})";
                case Vb6Type::Boolean:
                    return "(&(int16_t){((int16_t)vb6_CBool((double)vb6_VariantToLong("
                         + rvRef + ")))})";
                case Vb6Type::Long:
                    return "(&(int32_t){(vb6_VariantToLong(" + rvRef + "))})";
                case Vb6Type::Byte:
                    return "(&(uint8_t){((uint8_t)vb6_VariantToLong(" + rvRef + "))})";
                case Vb6Type::Single:
                    return "(&(float){((float)vb6_VariantToDouble(" + rvRef + "))})";
                case Vb6Type::Double:
                case Vb6Type::Date:
                case Vb6Type::Currency:
                    return "(&(double){(vb6_VariantToDouble(" + rvRef + "))})";
                default:
                    break;
            }
        }
        switch (lastP.type) {
            case Vb6Type::String:
                // 账 §56.70: ByRef String 收到**裸晚绑定结果**时，val 是堆上的 VARIANT 指针，
                // 直接 `(&(BSTR){...})` 等于把 VARIANT 结构体当 BSTR 交给被调方 ——
                // 被调方 SysStringLen 读结构体前 4 字节当长度（实测 0x745f000 量级），
                // 接着 InStr 的 memcmp 逐字前进到未映射页 = 0xC0000005。
                // 实证 (PhotoDemon pdTitle.ctl:138 `Property Let Caption(ByRef newCaption)`
                // 体里 `InStr(1, newCaption, "&")`): 设计期属性包重放时崩在 vb6_TextFind。
                // 先按变体解箱再交给 BSTR 槽，与标量那一档同口径。
                if (comResRef) {
                    return "(&(BSTR){(vb6_VariantToString(vb6_VariantFromComResult(" + val + ")))})";
                }
                if (valueExpr && isVariantSlot(val, nullptr)) {  // P1.3: ast 不可得 (val 为形参)
                    return "(&(BSTR){(" + wrapToBSTR(val, *valueExpr) + ")})";
                }
                return "(&(BSTR){(" + val + ")})";
            case Vb6Type::Integer:
                return "(&(int16_t){(" + val + ")})";
            case Vb6Type::Boolean:
                // VB6 的 Boolean 真值恒为 -1 (算术里直接参与运算, 例: `Seek + 2 + .isTransparent`),
                // 与 Integer 共用一格会把 1 原样递进去 ⇒ 位置多推 2 字节。
                return "(&(int16_t){(vb6_CBool((double)(" + val + "))) })";
            case Vb6Type::Long:
                return "(&(int32_t){(" + val + ")})";
            case Vb6Type::Byte:
                return "(&(uint8_t){(" + val + ")})";
            case Vb6Type::Single:
                return "(&(float){(" + val + ")})";
            case Vb6Type::Double:
            case Vb6Type::Date:      // mapType: double
            case Vb6Type::Currency:  // mapType: double（Fix 126 值语义）
                return "(&(double){(" + val + ")})";
            // 账 §11.286 续: **指针宽度的标量档** —— VB6 的 `LongPtr`（以及 C3 的
            // LongLong / U* 族）在 C 形参里同样是 `<T>*`（默认 ByRef），这里不给
            // 复合字面量就等于把**值**当地址递进去，被调方一解引用就 AV。
            // 实测 cTaskDialog.vbp：`Property Let IconMain(lIcon As LongPtr)` /
            // `Property Let ParenthWnd(hWnd As LongPtr)` ⇒ 调用点发
            // `prop_let_IconMain(_vb6_with_0, -3)`，点击按钮当场 0xC0000005（崩在
            // 函数头 0x29 字节处的 `me->m_Icon = (*lIcon);`）。
            case Vb6Type::LongPtr:
                return "(&(intptr_t){((intptr_t)(" + val + "))})";
            case Vb6Type::LongLong:
                return "(&(int64_t){((int64_t)(" + val + "))})";
            case Vb6Type::ULongLong:
                return "(&(uint64_t){((uint64_t)(" + val + "))})";
            case Vb6Type::ULong:
                return "(&(uint32_t){((uint32_t)(" + val + "))})";
            case Vb6Type::UInteger:
                return "(&(uint16_t){((uint16_t)(" + val + "))})";
            case Vb6Type::SByte:
                return "(&(int8_t){((int8_t)(" + val + "))})";
            default:
                return val;
        }
    }
    // 装箱走 boxToVariant 这一权威 (按 VB 声明类型选档, 未知才让 C 的 _Generic 猜)
    if (lastP.isByVal) return boxToVariant(valueExpr, val);
    // ByRef Variant 形参需要可寻址的 vb6_VARIANT*.
    // (&(vb6_VARIANT){vb6_VariantFromValue(x)}) 是非法 C (结构体复合字面量
    // 不能用另一个结构值初始化 → C2440 "vb6_VARIANT→vb6_vartype"), 必须按实参
    // VB 类型字段式构造 (与 cgen_expr M22 ByRef Variant 参数分支一致).
    Vb6Type vtT = valueExpr ? inferExprType(*valueExpr) : Vb6Type::Variant;
    // 账 #305 第五百零二刀: RHS 是 COM 成员对象读 (With .Icon = IMG.ListImages.Item(i).Picture) 时,
    // val 是 vb6_ComGetObjectProp/vb6_ComCallObject 交回的拥有型 IDispatch*/IPicture*, 必须按 VT_DISPATCH 交付,
    // 不能继续掉进 default 的 BSTR 兜底 (运行期把 IDispatch 当 BSTR → AV)。
    if (val.rfind("vb6_ComGetObjectProp(", 0) == 0
        || val.rfind("vb6_ComCallObject(", 0) == 0) {
        return "(&(vb6_VARIANT){.vt=VT_DISPATCH, .pdispVal=(IDispatch*)" + val + "})";
    }
    // 账 #305 第五百零二刀续: 局部 StdPicture/IPictureDisp 变量 (局部符号表不可达，
    // inferExprType 答 Variant) 交给 ByRef Variant 属性形参时，旧 default 会按
    // {.vt=VT_BSTR, .bstrVal=<IPicture*>} 兜底 —— 被调方 Let 拷贝把图片指针当
    // BSTR 解引用 → 0xC0000005 (b914: it.Icon = p，p 为 LoadPicture 的 StdPicture)。
    // 对象实参在 Variant 里是 VT_DISPATCH (与上面 COM 对象读那一档同口径)。
    if (vtT == Vb6Type::Object) {
        return "(&(vb6_VARIANT){.vt=VT_DISPATCH, .pdispVal=(IDispatch*)" + val + "})";
    }
    if (valueExpr && valueExpr->kind == ASTNodeKind::IdentifierExpr) {
        const std::string objNm = Symbol::toLower(
            static_cast<IdentifierExpr*>(valueExpr)->name);
        if (knownPictureVars_.count(objNm)) {
            return "(&(vb6_VARIANT){.vt=VT_DISPATCH, .pdispVal=(IDispatch*)" + val + "})";
        }
    }
    switch (vtT) {
        case Vb6Type::String:
            return "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=" + val + "})";
        case Vb6Type::Long:
        case Vb6Type::Integer:
            return "(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(" + val + ")})";
        case Vb6Type::Byte:
            return "(&(vb6_VARIANT){.vt=VT_UI1, .bVal=(uint8_t)(" + val + ")})";
        case Vb6Type::Double:
        case Vb6Type::Single:
        case Vb6Type::Date:
        case Vb6Type::Currency:
        case Vb6Type::Decimal:
            return "(&(vb6_VARIANT){.vt=VT_R8, .dblVal=(double)(" + val + ")})";
        case Vb6Type::Boolean:
            return "(&(vb6_VARIANT){.vt=VT_BOOL, .boolVal=(int16_t)(" + val + ")})";
        default:
            // 与 M22 default 分支对齐: 变体表达式提取 BSTR, 其余未知按 BSTR 兜底
            // 账 #305 §B171 (第六十二刀): 可寻址的那一档先走 —— 实参本身就是一枚类里的
            //   Variant 槽时交**槽的地址** (VB6 的 ByRef 语义, 与 cgen_expr_call_arg_emit.inc
            //   的 UDT 槽那一格同一条)。次序反了就会掉进下面那条 vb6_VariantToString:
            //   串值照样对, 但数值槽被静默压成串、回写整个丢 (实测读数在台账)。
            if (cExprIsVariantSlotFieldRead(val)) return "&(" + val + ")";
            if (isVariantSlot(val, nullptr)) {  // P1.3: ast 不可得 (val 为形参)
                return "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString("
                       + val + ")})";
            }
            return "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=" + val + "})";
    }
}

// 账 #305 第一百九十七刀 (<vbeclipse> 族②): 「Pattern C/D2 那一发属性写的值槽该发哪一档」
// 的唯一主人。这一条问句原先住着两半，而且两半都只问**语义** Vb6Type、谁都没问**槽的 C 型**：
//   · Let 臂 (Fix 090w/156-B/169/159-B) 带着那张解箱表；
//   · Set 臂 (Fix 268) 只有一条 `type == Variant ⇒ 装箱`。
// 两个方向的漏各打出一处真红（同一条 cl 报错、同一个参数位）：
//   ① 多装 —— ucButton.ctl:196 `Public Property Set Picture(ByVal New_Picture As Picture)`
//     的语义档被折成 Variant (声明名只剩 typeRefName)，C 槽却是 void*，Fix 268 照样装箱
//     ⇒ vb6_VariantFromValue(vb6_ComCallObject(...)) 递给 void* ⇒ cl C2172「实参不是指针:
//     参数 2」(VbEclipse ucButton.c:361；第一百九十六刀后该工程只剩这一条)。
//   ② 少装 —— 类体内裸写自己的对象属性 (`Set Pic = GetV()`，夹具 tests/k3122_own_prop_set)
//     槽是 void*、RHS 是整只 vb6_VARIANT，那张解箱表明明答得出 vb6_VariantToObjectVal，
//     只因整块被 `!isSet` 挡在门外而没问 ⇒ 同一声 C2172 (两架构真编译实测)。
// 三档按定义侧那份映射排（与 cParamClassPtrType / cParamLateSlotType 同一把尺）：
//   ① 槽收类实例/薄指针 ⇒ 原样不动 —— 那一族的实参归腿⑤ (cgen_expr_call_arg_emit.inc)；
//   ② 槽**真是 vb6_VARIANT** ⇒ 装箱 (packLetValueArg)；
//   ③ 槽是具体 C 型而 RHS 是整只槽 ⇒ 按下面那张解箱表提取，RHS 不是槽时一概原样。
// 写方向解析失败 (writeDirResolved=false) 时③不许动：090w 的 fallback 拿的是 Get 方向的末
// 形参，按它提取语义就错 (Fix 156-B 原话)。
std::string CCodeGen::writeValArgForParamSlot(const ParameterInfo& lastP,
                                              bool writeDirResolved,
                                              Expr* valueExpr,
                                              const std::string& value) {
    // 槽的 C 型：typeRefName 为空 = 符号层只有 Vb6Type 没有声明名 (内在类型那一族)，
    // 此时不介入，维持按语义档的旧答案。
    const std::string slotC = lastP.typeRefName.empty()
        ? std::string() : cTypeForDeclaredTypeName(lastP.typeRefName);
    // ① 类实例 / 薄指针槽
    // b907: Pattern C/D2 是把 RHS 文本原样拼进 prop_let_/prop_set_ 调用，不经过
    // 普通实参站的 deliverToClassSlot/取址。这里补上同一组两步:
    //   · RHS 是 vb6_ComCall(...)（堆 VARIANT*）→ 换对象出口 vb6_ComCallObject(...);
    //   · 形参是默认 ByRef 类槽（C 侧 T**）→ 包成 &(T){对象} 临时槽地址。
    std::string clsPtr = cParamClassPtrType(lastP);
    if (clsPtr.empty() && !lastP.typeRefName.empty()) {
        std::string t = cTypeForDeclaredTypeName(lastP.typeRefName);
        if (t.compare(0, 13, "vb6_ComIface_") == 0) clsPtr = t;
    }
    if (!clsPtr.empty()) {
        std::string inner = deliverToClassSlot(clsPtr, value, valueExpr);
        if (!lastP.isByVal) {
            size_t p0 = inner.find_first_not_of(" \t\r\n");
            bool alreadySlot = p0 != std::string::npos
                && (inner[p0] == '&'
                    || inner.compare(p0, 10, "vb6_ComPack") == 0);
            if (!alreadySlot) inner = "&(" + clsPtr + "){" + inner + "}";
        }
        return inner;
    }
    // ② 装箱只许在槽真是 vb6_VARIANT 时发生。同一条守卫在实参那一站早有先例：
    //    cgen_expr_call_arg_variant.inc 的 Fix <vbeclipse> 「判据看 mapTypeRef 那份 C 类型
    //    是不是 vb6_VARIANT，不是才不装」。
    if (lastP.type == Vb6Type::Variant
        && (slotC.empty() || slotC == "vb6_VARIANT")) {
        return packLetValueArg(lastP, valueExpr, value);
    }
    const bool slotIsLateObj = (slotC == "void*");
    if (!writeDirResolved || lastP.type == Vb6Type::Empty) return value;
    // ④ ByRef 具体标量槽：`Property Let ResizeWidth(newWidth As Double)`（VB6 默认 ByRef）
    //    ⇒ C 形参是 <T>*，而这里递的是值 ⇒ cl C2440「cannot convert from 'double' to
    //    'double *'」（整编 pdResize.c:1226/1227），枚举/整数槽则只是 C4047/C4133
    //    （pdResize.c:1223/1224 的 UnitOfMeasurement/UnitOfResolution）。
    //    **取址必须在下面 ③ 解箱之后**：`With .GetDouble("width", …)` 交回的是
    //    裸 `vb6_ComCall(...)`（VARIANT*），先取址会得到 `&(double){void*}` 仍 C2440
    //    （本机子集实测）。所以这里只算出"按哪个 C 标量档解箱"，两个出口都交
    //    packLetValueArg 的 Fix 185 表（C99 复合字面量临时量），它同时负责 String 的
    //    BSTR 形态。工程内 Public Enum 形参在语义档是 Variant + typeRefName，
    //    C 侧按 Long 槽装配（见 packLetValueArg 开头）。
    //    只在写方向解析成功时进来：Get 方向的末形参不是值槽，按它取址会错。
    Vb6Type byrefBaseType = Vb6Type::Empty;
    if (!lastP.isByVal && lastP.type != Vb6Type::Object
        && lastP.type != Vb6Type::Empty && lastP.type != Vb6Type::Null
        && !(static_cast<uint16_t>(lastP.type)
             & static_cast<uint16_t>(Vb6Type::Array))) {
        if (lastP.type == Vb6Type::Variant) {
            if (!lastP.typeRefName.empty()) {
                Symbol* esP = symTab_.lookup(lastP.typeRefName);
                if (!esP) esP = symTab_.lookupModule(lastP.typeRefName);
                if (esP && esP->kind == SymbolKind::EnumType) byrefBaseType = Vb6Type::Long;
            }
        } else {
            byrefBaseType = lastP.type;
        }
    }
    const bool byrefScalarSlot = (byrefBaseType != Vb6Type::Empty);
    // RHS 是不是整只 vb6_VARIANT —— 文本前缀表 + 已知 Variant 变量 (Fix 156-B 原判据)
    bool valIsVar = isVariantSlot(value, nullptr);  // P1.3: ast 不可得 (value 为形参)
    if (!valIsVar && valueExpr && valueExpr->kind == ASTNodeKind::IdentifierExpr) {
        std::string vl = Symbol::toLower(static_cast<IdentifierExpr&>(*valueExpr).name);
        if (knownVariantVars_.count(vl)) valIsVar = true;
    }
    // Fix 169: RHS 是返回 **Windows VARIANT\*** 的 COM 调用时先归一成 vb6_VARIANT。
    std::string valText = value;
    {
        static const std::vector<std::string> comRes169 = {
            "vb6_ComCall(", "vb6_ComCallByDispid(",
            "vb6_ComGetProp(", "vb6_ComGetPropArg(",
        };
        size_t s169 = valText.find_first_not_of(" \t\r\n(");
        for (const auto& pr : comRes169) {
            if (s169 != std::string::npos
                && valText.compare(s169, pr.size(), pr) == 0) {
                valText = "vb6_VariantFromComResult(" + valText + ")";
                valIsVar = true;
                break;
            }
        }
    }
    // 泛对象槽那一档再补问 AST：RHS 是工程内过程的返回 (`GetV()` As Variant) 时文本前缀表
    // 按定义答不出来，只有读声明的那张 oracle 认得。
    // P2 (A12): 下面的出口是 vb6_VariantToObjectVal (收 vb6_VARIANT)，所以补问的必须是
    // **槽**而不是类型 —— 数组本体 (Variant() 返回的 SafeArray 载体) 由 !isArr 排除。
    if (slotIsLateObj && !valIsVar && valueExpr
        && variantOperandAST(valueExpr)) {
        valIsVar = true;
    }
    if (!valIsVar) {
        // Fix 159-B: 末参 ByVal String 而 RHS 是日期/数值标量 → VB6 隐式 CStr。
        if (lastP.type == Vb6Type::String && valueExpr
            && isScalarImplicitStr159(inferExprType(*valueExpr))) {
            return wrapToBSTR(value, *valueExpr);
        }
        if (byrefScalarSlot) return packLetValueArg(lastP, valueExpr, value);
        return value;
    }
    // ③ 解箱表 (只此一份)。泛对象槽由 C 型先答 —— 语义档在 `As Picture` / 外部类型名 那一族
    //    被折成 Variant，只有 C 型知道这一格其实是 void*。
    const bool pIsArr = (static_cast<uint16_t>(lastP.type)
                         & static_cast<uint16_t>(Vb6Type::Array)) != 0;
    const Vb6Type pBase = static_cast<Vb6Type>(
        static_cast<uint16_t>(lastP.type) & ~static_cast<uint16_t>(Vb6Type::Array));
    // ByRef 标量槽按 ④ 算出的 C 档解箱（枚举 → Long）；其余照旧按语义档。
    const Vb6Type pBaseEff = byrefScalarSlot ? byrefBaseType : pBase;
    const char* ext = nullptr;
    if (pIsArr) {
        ext = "vb6_VariantToSafeArray1D";
    } else if (slotIsLateObj) {
        ext = "vb6_VariantToObjectVal";
    } else switch (pBaseEff) {
        case Vb6Type::String:                          ext = "vb6_VariantToString";    break;
        case Vb6Type::Long:   case Vb6Type::Integer:
        case Vb6Type::Byte:   case Vb6Type::Boolean:                                   ext = "vb6_VariantToLong";     break;
        case Vb6Type::Double: case Vb6Type::Single:
        case Vb6Type::Currency: case Vb6Type::Date:                                    ext = "vb6_VariantToDouble";   break;
        case Vb6Type::LongPtr: case Vb6Type::ULong:                                    ext = "vb6_VariantToLongPtr";  break;
        case Vb6Type::Object:                          ext = "vb6_VariantToObjectVal"; break;
        default: break;
    }
    std::string out = ext ? std::string(ext) + "(" + valText + ")" : value;
    // ④ 的后半：值已解箱成目标标量，这里补 ByRef 取址（见本函数上方 byrefScalarSlot）。
    if (byrefScalarSlot && ext) return packLetValueArg(lastP, valueExpr, out);
    return out;
}
} // namespace vb6c3
