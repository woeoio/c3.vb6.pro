#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_control.cpp: For/ForEach 循环语句生成 ---


void CCodeGen::visit(ForStmt& node) {
    // Fix 092n: For 的三个子表达式相互独立 — 进入每个子表达式前清掉上游残留的
    // COM 标记, 生成后立即按整数上下文消费本次产生的标记. 否则 `For i = .Count
    // To 1 Step -1` (With 对象属性读) 会双重出错 (pvSubClass 708/709):
    //   ① start 只得到对象本身 — `i = _vb6_with_2 /* With COM .Count */`;
    //   ② 该标记残留到 Step, 被 UnaryExpr 内的 `if (isComMarker_) resolveComValue()`
    //      消费 → `i_step = (-vb6_ComGetStringProp(_vb6_with_2, L"Count"))` (C2171).
    auto emitForExpr092n = [&](Expr& e) -> std::string {
        isComMarker_ = false;
        emitExpr(e);
        if (isComMarker_) resolveComValue("Long");
        return std::move(lastExpr_);
    };
    std::string start = emitForExpr092n(*node.start);
    std::string end = emitForExpr092n(*node.end);

    std::string step = "1";
    if (node.step) {
        step = emitForExpr092n(*node.step);
    }

    // 账 #305 §B219 (第七十一刀): 终止值/步进若交回的是**整只 VARIANT 槽**
    // (`For i = 1 To Len(nv)` 的变体位、任何 Variant 表达式), 裸写进
    // `int32_t <var>_end = <槽>` 就是 C2440。只用既有那枚折箱口 (toLongIfVariant),
    // 非 Variant 文本原样返回 ⇒ 其余语句逐字节不变。两条支路 (Variant 循环变量 /
    // 普通循环变量) 共用这一对已折好的值。
    // VB6 For 边界/步长数值转换（VB6Mini 实测）：
    //  - Long/Integer 计数器：start/end/step 按计数器类型转换，CLng 银行家舍入＋
    //    字符串数值解析（"3.7"→4、"1.6"→2、Step "1.5"→2、Step "0.5"→0）；
    //  - 之前把 BSTR / 控件 Text 直接赋给 int32_t 会把字符串指针当整数，造成
    //    `For i = 1 To lblPingTimes` 执行数百万次卡死。
    // 用 vb6_CLng 统一强制转换（_Generic 分派 BSTR/Variant/数值）。
    auto forBoundLong = [&](const std::string& e, const Expr* ast) -> std::string {
        return "vb6_CLng(" + toLongIfVariant(e, ast) + ")";
    };
    const std::string startLong = forBoundLong(start, node.start.get());
    const std::string endLong = forBoundLong(end, node.end.get());
    const std::string stepLong =
        forBoundLong(step, node.step ? node.step.get() : nullptr);
    // Variant 计数器：VB6 保留小数（1 To 3 Step 0.5 → 1,1.5,2,2.5,3），
    // 转换用 Double，不截成 Long。
    auto forDouble = [](const std::string& e) -> std::string {
        return "vb6_CDbl(" + e + ")";
    };

    std::string var = cIdent(node.varName);

    // Fix 022: For 循环变量若为类成员必须以 me->var 形式 emit.
    // 原 Fix 010o 无差别将 For 变量注册到 knownLocalVars_, 但当变量实际是类成员
    // (例: cCsv.cls:51 'Dim i As Long, ii As Long' at module level → class field)
    // 时, 注册会让下游 IdentifierExpr (cgen_expr.cpp:425-432) 跳过 me-> 前缀,
    // 循环体内对 ii 的引用变裸标识符 ii, 但函数内无 C 局部 ii 只有 me->ii
    // → C2065 未声明标识符 (cCsv.c 34 处 ii + 13 处 i 同根因).
    //
    // 修复策略:
    //   1. 若 For 变量是类成员 (且未被局部 Dim 遮蔽), 用 me->var 形式 emit loop
    //      自身赋值/比较/累加语句, 且 **不** 注册到 knownLocalVars_ — 让循环体
    //      内 IdentifierExpr 走 me-> 路径 (cgen_expr.cpp 已支持).
    //   2. 否则保持原 Fix 010o 行为 (注册 + 裸 var), 覆盖局部 Dim 变量、
    //      非类模块变量、跨模块变量等情况.
    // 注: 临时变量 var_end / var_step 是 block-scoped int32_t 局部, 无需 me->.
    std::string lower022 = node.varName;
    std::transform(lower022.begin(), lower022.end(), lower022.begin(), ::tolower);
    bool forVarIsClassMember = isClassModule_
        && classMemberVars_.count(lower022)
        && !knownLocalVars_.count(lower022);  // 局部 Dim 优先遮蔽类成员
    std::string varAcc = forVarIsClassMember ? ("me->" + var) : var;
    // Fix 081g: If For-loop var is a ByRef param (C: int32_t*), use *var for assignments/comparisons
    bool forVarIsByRef = !forVarIsClassMember && knownByRefParams_.count(lower022);
    if (forVarIsByRef) {
        varAcc = "(*" + var + ")";
    }
    if (!forVarIsClassMember && !forVarIsByRef) {
        knownLocalVars_.insert(lower022);  // Fix 010o (保留)
    }

    // P14.3.2: 嵌套循环栈 - 支持Exit For跳转到正确层
    std::string exitLabel = "vb6_loop_exit_" + std::to_string(labelCounter_++);
    loopStack_.push_back({ExitKind::For, exitLabel});

    // Fix 084o: For 循环控制变量为 Variant 时, 初始化/比较/步进必须包装.
    // VB6 语义: Variant 循环变量按 Long 语义驱动循环, 循环体内保持实际索引值.
    // 否则生成 var = 0 (int→vb6_VARIANT)、var <= end (vb6_VARIANT vs int32_t)
    // 引发 C2440 (cToolsHttp 等以 Variant 做循环变量的模块).
    bool forVarIsVariant = knownVariantVars_.count(lower022)
        || (forVarIsClassMember && classVariantMembers_.count(lower022))
        || isVariantSlot(varAcc, nullptr);  // P1.3: ast 不可得 (varAcc 由变量名拼接)
    if (forVarIsVariant) {
        // Fix 090o: 收集本 For body 内定义的标签, 供 GoTo 后缀配对判定
        forSplitLabelStack_.push_back({});
        collectForBodyLabels(node.body, forSplitLabelStack_.back());
        c_.emitLine("{");
        c_.indent();
        c_.emitLine("double " + var + "_end = " + forDouble(end) + ";");
        c_.emitLine("double " + var + "_step = " + forDouble(step) + ";");
        c_.emitLine(varAcc + " = vb6_VariantFromValue(" + forDouble(start) + ");");
        c_.emitLine("if (" + var + "_step >= 0) {");
        c_.indent();
        c_.emitLine("for (; vb6_CDbl(" + varAcc + ") <= " + var + "_end; "
                    + varAcc + " = vb6_VariantFromValue(vb6_CDbl(" + varAcc + ") + " + var + "_step)) {");
        c_.indent();
        splitCopyStack_.push_back(0);
        emitStmtList(node.body);
        c_.dedent();
        c_.emitLine("}");
        c_.dedent();
        c_.emitLine("} else {");
        c_.indent();
        c_.emitLine("for (; vb6_CDbl(" + varAcc + ") >= " + var + "_end; "
                    + varAcc + " = vb6_VariantFromValue(vb6_CDbl(" + varAcc + ") + " + var + "_step)) {");
        c_.indent();
        splitCopyStack_.back() = 1;
        emitStmtList(node.body);
        splitCopyStack_.pop_back();
        c_.dedent();
        c_.emitLine("}");
        c_.dedent();
        c_.emitLine("}");
        c_.dedent();
        c_.emitLine("}");
        c_.emitLine(exitLabel + ":;  /* Exit For target */");

        loopStack_.pop_back();
        forSplitLabelStack_.pop_back();
        return;
    }

    // Fix 090o: 收集本 For body 内定义的标签, 供 GoTo 后缀配对判定
    forSplitLabelStack_.push_back({});
    collectForBodyLabels(node.body, forSplitLabelStack_.back());
    c_.emitLine("{");
    c_.indent();
    c_.emitLine("int32_t " + var + "_end = " + endLong + ";");
    c_.emitLine("int32_t " + var + "_step = " + stepLong + ";");
    c_.emitLine(varAcc + " = " + startLong + ";");
    c_.emitLine("if (" + var + "_step >= 0) {");
    c_.indent();
    c_.emitLine("for (; " + varAcc + " <= " + var + "_end; " + varAcc + " += " + var + "_step) {");
    c_.indent();
    splitCopyStack_.push_back(0);
    emitStmtList(node.body);
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("} else {");
    c_.indent();
    c_.emitLine("for (; " + varAcc + " >= " + var + "_end; " + varAcc + " += " + var + "_step) {");
    c_.indent();
    splitCopyStack_.back() = 1;
    emitStmtList(node.body);
    splitCopyStack_.pop_back();
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
    c_.emitLine(exitLabel + ":;  /* Exit For target */");

    loopStack_.pop_back();
    forSplitLabelStack_.pop_back();
}

void CCodeGen::visit(ForEachStmt& node) {
    // P14.3.2: 嵌套循环栈
    std::string exitLabel = "vb6_loop_exit_" + std::to_string(labelCounter_++);
    loopStack_.push_back({ExitKind::For, exitLabel});
    // P12.4: For Each item In collection
    // 支持: 数组(VB6 SafeArray)迭代
    // 暂不支持: COM集合(IEnumVARIANT)迭代

    // 检测集合是否为数组
    bool isCollArray = false;
    std::string collArrName;
    Vb6Type collElemType = Vb6Type::Variant;
    // Fix 091f: 集合是返回 SafeArray1D* 的表达式 (Split/Filter 等) — 需先物化到
    // 临时数组变量, 再走数组迭代路径. 此前一律走 COM 路径 →
    // vb6_ForEach_Init(vb6_VariantToObjectVal(vb6_Split(...))) C2440
    // (ToolsTlsThunks 754/2913/3182).
    bool collArrIsExpr = false;

    if (node.collection->kind == ASTNodeKind::IdentifierExpr) {
        auto& ident = static_cast<IdentifierExpr&>(*node.collection);
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);

        // 查已知数组集合
        if (knownArrays_.count(lower)) {
            isCollArray = true;
            collArrName = cIdent(ident.name);
            collElemType = arrayElemTypes_[lower];
        } else {
            // 查符号表
            Symbol* sym = symTab_.lookupModule(ident.name);
            if (sym && sym->kind == SymbolKind::Variable && sym->isArray) {
                isCollArray = true;
                collArrName = cIdent(ident.name);
                collElemType = sym->type;
            }
        }
    } else if (node.collection->kind == ASTNodeKind::IndexOrCallExpr) {
        // Fix 091f: For Each 源为内置返回 String 数组的函数 (Split/Filter) →
        // 数组迭代路径.
        auto& call091f = static_cast<IndexOrCallExpr&>(*node.collection);
        if (call091f.callee && call091f.callee->kind == ASTNodeKind::IdentifierExpr) {
            std::string cn091f = static_cast<IdentifierExpr&>(*call091f.callee).name;
            std::transform(cn091f.begin(), cn091f.end(), cn091f.begin(), ::tolower);
            if (!cn091f.empty() && cn091f.back() == '$') cn091f.pop_back();
            if (cn091f == "split" || cn091f == "filter") {
                isCollArray = true;
                collArrIsExpr = true;
                collElemType = Vb6Type::String;
            } else if (cn091f == "array") {
                // Fix 091g: Array(...) → vb6_ArrayCreate 建 Variant 数组
                // (元素为 vb6_VARIANT). For Each 源为 Array() 时此前走 COM 路径
                // → vb6_VariantToObjectVal(_arr_N) C2440 (ToolsTlsThunks 3178).
                isCollArray = true;
                collArrIsExpr = true;
                collElemType = Vb6Type::Variant;
            }
        }
    }

    // Fix 092q: For Each 遍历当前过程的 ParamArray 参数时, C 侧类型是 SAFEARRAY*
    // (cgen 的参数映射), 而 vb6_LBound/vb6_UBound/VB6_SA_AT 都要求 vb6_SafeArray1D*
    // (`(arr)->data` / `->lBound`) → 对 tagSAFEARRAY 报 C2039 且上下界取值语义错
    // (mdTlsThunks.bas `For Each vElem In a` (a 是 ParamArray), ToolsTlsThunks 5468).
    bool isPA092q = false;
    if (node.collection && node.collection->kind == ASTNodeKind::IdentifierExpr && currentProc_) {
        std::string paLower092q =
            Symbol::toLower(static_cast<IdentifierExpr&>(*node.collection).name);
        for (auto& p092q : currentProc_->P().params) {
            if (Symbol::toLower(p092q.name) == paLower092q) {
                isPA092q = p092q.isParamArray;
                break;
            }
        }
    }

    // Fix <filterList 启动卡 15 秒>: ParamArray 形参的 For Each **必须**走数组迭代路径。
    // 此前 isPA092q 那段只在 `if (isCollArray)` 里生效, 而 ParamArray 既不在 knownArrays_
    // 也不在符号表 (形参 isArray=false) ⇒ isCollArray 恒为 false → 掉进 COM 枚举分支, 发成
    // `vb6_ForEach_InitVariant(&subItems)` (SAFEARRAY** 被当 VARIANT* 读) → 枚举不终止。
    // 实测 ucFilterList.AddItem 的 `For Each si In subItems` 把 ListItem 写到 32767 个子项,
    // 启动白屏 15 秒 (账 042)。
    if (isPA092q && !isCollArray) {
        auto& paIdent042 = static_cast<IdentifierExpr&>(*node.collection);
        isCollArray = true;
        collArrName = cIdent(paIdent042.name);
        collElemType = Vb6Type::Variant;
    }

    std::string var = cIdent(node.varName);
    int tmpIdx = tempCounter_++;
    // 账 #305 §11.109 (第一百二十七刀): 循环变量每一轮由循环自己写 (元素那一枚归容器/迭代器),
    // 出口放手 = 无对价的退 ⇒ 撤掉腿④ 泛对象档那条登记。
    dropLateObjSlotRelease(var);

    // Fix 022: ForEach 循环变量若为类成员必须以 me->var 形式 emit (同 ForStmt).
    // 原 Fix 010o 无差别注册循环变量到 knownLocalVars_, 类成员场景会导致 C2065
    // (详见 ForStmt 注释). 此处同步修复.
    std::string lower022fe = node.varName;
    std::transform(lower022fe.begin(), lower022fe.end(), lower022fe.begin(), ::tolower);
    bool forEachVarIsClassMember = isClassModule_
        && classMemberVars_.count(lower022fe)
        && !knownLocalVars_.count(lower022fe);  // 局部 Dim 优先遮蔽
    std::string varAcc = forEachVarIsClassMember ? ("me->" + var) : var;
    if (!forEachVarIsClassMember) {
        knownLocalVars_.insert(lower022fe);  // Fix 010o (保留)
    }

    if (isCollArray) {
        // For Each item In arr -> SafeArray index iteration
        // {
        //     int32_t _fe_i0, _fe_lb0, _fe_ub0;
        //     _fe_lb0 = vb6_LBound(arr, 1);
        //     _fe_ub0 = vb6_UBound(arr, 1);
        //     for (_fe_i0 = _fe_lb0; _fe_i0 <= _fe_ub0; _fe_i0++) {
        //         vb6_item = VB6_SA_AT(VARIANT, arr, _fe_i0);
        //         // body
        //     }
        // }
        c_.emitLine("{");
        c_.indent();
        std::string idxVar = "_fe_i" + std::to_string(tmpIdx);
        std::string lbVar = "_fe_lb" + std::to_string(tmpIdx);
        std::string ubVar = "_fe_ub" + std::to_string(tmpIdx);
        c_.emitLine("int32_t " + idxVar + ", " + lbVar + ", " + ubVar + ";");
        if (isPA092q) {
            // Fix 092q: ParamArray 取值经 vb6_VariantFromStackVARIANT 转成
            // vb6_VARIANT (ToolsTlsThunks 5468 曾因直接赋值报 C2440)。
            // Fix <vbeclipse> rev37: vb6_PA_GetVariant 已改返回 vb6_VARIANT
            // (与生成码的 _Generic 装箱同口径), 槽位随之改声明; 否则
            // `VARIANT = vb6_VARIANT` → C2440 (Charts 2020 Form2.c 的
            // `For Each v In SomeParamArray` 首个命中)。
            c_.emitLine("vb6_VARIANT _pa_v" + std::to_string(tmpIdx) + " = {0};");
        }
        // Fix 091f: 表达式集合物化 — 避免 LBound/UBound/元素取值重复调用
        // Split/Filter (会每次重新分配数组).
        std::string arrRef091f = collArrName;
        if (collArrIsExpr) {
            emitExpr(*node.collection);
            std::string tmpArr091f = "_fe_arr" + std::to_string(tmpIdx);
            c_.emitLine("vb6_SafeArray1D* " + tmpArr091f + " = " + lastExpr_ + ";");
            arrRef091f = tmpArr091f;
        }
        if (isPA092q) {
            // Fix 092q: ParamArray 用 PA 专用上下界 (SafeArrayGetElement 语义)
            c_.emitLine(lbVar + " = vb6_PA_LBound(" + arrRef091f + ");");
            c_.emitLine(ubVar + " = vb6_PA_UBound(" + arrRef091f + ");");
        } else {
            c_.emitLine(lbVar + " = vb6_LBound(" + arrRef091f + ", 1);");
            c_.emitLine(ubVar + " = vb6_UBound(" + arrRef091f + ", 1);");
        }
        c_.emitLine("for (" + idxVar + " = " + lbVar + "; " + idxVar + " <= " + ubVar + "; " + idxVar + "++) {");
        c_.indent();

        // 赋值循环变量: vb6_item = VB6_SA_AT(elemCType, arr, _fe_i0)
        // Fix 084o: 循环变量为 Variant 时需 vb6_VariantFromValue 包装 (String 数组
        // 元素是 BSTR, 直接赋给 vb6_VARIANT 触发 C2440, 如 cToolsHttp 的 Pair As Variant)
        std::string elemCType = mapSaElemCType(collElemType);
        bool feVarIsVariant = knownVariantVars_.count(lower022fe)
            || (forEachVarIsClassMember && classVariantMembers_.count(lower022fe))
            || isVariantSlot(varAcc, nullptr);  // P1.3: ast 不可得 (varAcc 由变量名拼接)
        if (isPA092q) {
            // Fix 092q: ParamArray 元素用 SafeArrayGetElement 直取 (索引与
            // vb6_PA_LBound/UBound 同域), 按循环变量/元素类型选择解包函数.
            std::string paGet092q = "vb6_PA_GetVariant(" + arrRef091f + ", " + idxVar + ")";
            std::string paTmp092q = "_pa_v" + std::to_string(tmpIdx);
            if (feVarIsVariant) {
                emitVariantSlotStore(paTmp092q, paGet092q, true);  /* §B166 形⑦: 实测交的是带权副本(每元素 52/44 字节) = 自己持有, 每轮先清旧的 */
                // Fix 176: ParamArray 的 For Each 元素在栈上 (VARIANT 槽位),
                // vb6_VariantFromComResult 尾部会 free(pv) 释放堆宿主 VARIANT,
                // 对栈地址 free → 堆损坏 (0xC0000374). 栈上源用
                // vb6_VariantFromStackVARIANT (P24-03, 不释放源).
                // rev37: 槽位已是 vb6_VARIANT 而该函数收 VARIANT* —— 同布局,
                // 显式转回指针 (改 RTL 签名会波及 vb6rtl_com.c:396 的内部调用).
                emitVariantSlotStore(varAcc, "vb6_VariantFromStackVARIANT((VARIANT*)&" + paTmp092q + ")", true);  /* §B164 站① ParamArray: 栈 VARIANT 带权副本 = 自己持有 */
            } else if (elemCType == "BSTR") {
                c_.emitLine(varAcc + " = vb6_PA_GetBSTR(" + arrRef091f + ", " + idxVar + ");");
            } else if (elemCType == "double") {
                c_.emitLine(varAcc + " = vb6_PA_GetDouble(" + arrRef091f + ", " + idxVar + ");");
            } else {
                c_.emitLine(varAcc + " = vb6_PA_GetLong(" + arrRef091f + ", " + idxVar + ");");
            }
        } else if (feVarIsVariant) {
            // §B164 站②: VB 数组元素 —— VB6_SA_AT 是裸读，交出去的是**数组自己**那只
            // BSTR(借用)，故按「右值不持有」走 Clear+深拷贝。第五十四刀那台在此既不清旧值
            // 也不复制，于是两种半句各缺一半: 漏一只 BSTR，或把数组的串 free 掉。
            // 账 §11.181 (第一百九十八刀): Date 数组的元素在 C 侧是 double，_Generic 只能答
            // VT_R8；真机 P234 的 C10（For Each）答 vt=7 / "Date" ⇒ 换成带标签那一枚。
            const std::string feElem198 = (collElemType == Vb6Type::Date)
                ? ("vb6_VariantDate(VB6_SA_AT(" + elemCType + ", " + arrRef091f + ", " + idxVar + "))")
                : ("vb6_VariantFromValue(VB6_SA_AT(" + elemCType + ", " + arrRef091f + ", " + idxVar + "))");
            emitVariantSlotStore(varAcc, feElem198, false);
        } else {
            c_.emitLine(varAcc + " = VB6_SA_AT(" + elemCType + ", " + arrRef091f + ", " + idxVar + ");");
        }

        emitStmtList(node.body);
        c_.dedent();
        c_.emitLine("}");
        if (isPA092q && feVarIsVariant) {
            // 账 #305 §B166: 中间槽 _pa_vN 每轮由上面那一枚出口清了前一份, 循环退出后手上
            // 还留着最后一份带权值 —— 块尾收掉(这一枚槽是编译器自己 mint 的, 不必等 §B164 的
            // ①/② 那条口径: 它的范围就是这一对花括号)。
            c_.emitLine("vb6_VariantClear(&_pa_v" + std::to_string(tmpIdx) + ");");
        }
        c_.dedent();
        c_.emitLine("}");
    } else {
        // P22-11: COM collection For Each via IEnumVARIANT
        // Generate:
        //   {
        //       void* _fe_enum_N = vb6_ForEach_Init(coll);
        //       VARIANT _fe_var_N;
        //       if (_fe_enum_N) {
        //           while (vb6_ForEach_Next(_fe_enum_N, (void*)&_fe_var_N)) {
        //               var = _fe_var_N;
        //               // body
        //               vb6_ComVarClear((void*)&_fe_var_N);
        //           }
        //           vb6_ForEach_Release(_fe_enum_N);
        //       }
        //   }
        c_.emitLine("{");
        c_.indent();
        std::string enumVar = "_fe_enum_" + std::to_string(tmpIdx);
        std::string feVar = "_fe_var_" + std::to_string(tmpIdx);
        emitExpr(*node.collection);
        // P24-05: 物化COM标记 — For Each的集合表达式可能是COM成员访问(如fso.Drives)
        // COM标记设置了comObjExpr_/comMemberName_但lastExpr_只有基础对象名
        if (isComMarker_) {
            resolveComValue("Object");  // 集合必须是Object(IDispatch*), 生成ComGetObjectProp
        }
        std::string collExpr = lastExpr_;
        // For Each 的集合表达式是**本窗体控件实例** (`For Each Item In wndShortcutBar`,
        // Outlook2013 frmShortcutBar:184/198): AX 控件的 `vb6_hwnd_<名>` 槽存的就是
        // 控件真 IDispatch (vb6_OcxHost_Create 的返回值, ax_host.c:320), 直接喂
        // vb6_ForEach_Init 走真 _NewEnum。裸名此前落变量兜底发
        // `vb6_ForEach_Init(wndShortcutBar)` (C2065)。
        if (!isComMarker_ && node.collection
            && node.collection->kind == ASTNodeKind::IdentifierExpr) {
            auto& feCollId = static_cast<IdentifierExpr&>(*node.collection);
            std::string feCollLower = Symbol::toLower(feCollId.name);
            auto feItCtrl = knownFormControls_.find(feCollLower);
            if (feItCtrl != knownFormControls_.end()) {
                collExpr = makeCtrlHwndArg(feCollLower, feItCtrl->second);
            }
        }
        // Fix 091q: vb6_ComCall/vb6_ComCallObject 已返回对象指针 (void*),
        // vb6_ForEach_Init 直接接收. 不可再按 Variant 提取 — cLang 26:
        // For Each x In me.LangInfo.Item("LangList") (COM Item 调用, 生成
        // vb6_ComCall(...)) 曾被 isDefinitelyVariantExpr 判为 Variant →
        // vb6_VariantToObjectVal(vb6_ComCall(...)) C2440 (void* → vb6_VARIANT).
        bool collIsObjPtr091q = collExpr.rfind("vb6_ComCall(", 0) == 0
                             || collExpr.rfind("vb6_ComCallByDispid(", 0) == 0
                             || collExpr.rfind("vb6_ComCallObject(", 0) == 0;
        // Fix 247: 集合表达式**能推断出项目类**时, 它本身就是类实例指针
        // (void* 兼容), vb6_ForEach_Init 直接接收 —— 绝不能再按 Variant 提取.
        //
        // 实测 ComCtlsDemo 里 6 个"返回项目集合类"的**无参属性**全被
        // isDefinitelyVariantExpr 判成 Variant:
        //   ListView.ctl:5145  Property Get Groups()         As LvwGroups
        //   ListView.ctl:4047  Property Get ListItems()      As LvwListItems
        //   ListView.ctl:4525  Property Get ColumnHeaders()  As LvwColumnHeaders
        //   CoolBar.ctl:1876   Property Get Bands()          As CbrBands
        //   TreeView.ctl:2106  Property Get Nodes()          As TvwNodes
        //   TreeView.ctl:2941  Property Get SelectedNodes()  As TvwSelectedNodes
        // 该函数对 MemberAccessExpr 走 `symTab_.lookupModule(成员名)` **全局按名**查
        // 符号 (不看接收者类型), 对"属性返回项目类"这一形会命中一份 Variant 类型
        // 的同名符号 ⇒ 发
        //   vb6_VariantToObjectVal(vb6_ListView_prop_get_Groups((void*)me))
        // ⇒ C2440 (vb6_cls_LvwGroups* → vb6_VARIANT) ×9 (ListView.c 6354/10638,
        //   MainForm.c 909/1264/1590, TreeView.c 4831/1261, ...).
        // 同工程里 ContainedControls 那几个同形却未被包 (发射成裸调用), 正是
        // "全局按名查"时有时无的典型.
        //
        // 判据用 inferClassTypeOfExpr: 只有真能推成**项目类**才置真。Variant 变量 /
        // COM 集合属性 (返回空串) / 数组槽一概不受影响, 包裹行为原样保留。
        bool collIsProjectClass247 = false;
        if (node.collection) {
            collIsProjectClass247 = !inferClassTypeOfExpr(*node.collection).empty();
        }
        // Fix 040c: vb6_ForEach_Init expects void* (IDispatch*). If the collection
        // expression is a Variant (vb6_VARIANT struct), extract the object pointer.
        // P3 缺口② (§D 已修复条): 这里**只记"集合是 Variant 值"这件事**, 包裹推迟到
        // feInitFn 定下来之后 —— 整只 VARIANT 要交给运行期判据 (vb6_ForEach_InitVariant),
        // 让它按 vt 决定是"数组本体" (READINGS P2 的线性序/元素类型) 还是原路
        // `vb6_ForEach_Init(vb6_VariantToObjectVal(v))`。真集合对象/工程类路径不受影响。
        bool collIsVariantVal040c = false;
        if (!collIsObjPtr091q && !collIsProjectClass247 && isVariantSlot(collExpr, nullptr)) {  // P1.3: ast 不可得 (collExpr 为局部缓存)
            collIsVariantVal040c = true;
        } else if (!collIsProjectClass247
                   && node.collection && node.collection->kind == ASTNodeKind::IdentifierExpr) {
            auto& ident = static_cast<IdentifierExpr&>(*node.collection);
            std::string lower = ident.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (knownVariantVars_.count(lower)) collIsVariantVal040c = true;
        }
        // Fix 040c: fallback — project class methods returning Variant (e.g. Dictionary.Keys)
        else if (!collIsObjPtr091q && !collIsProjectClass247
                 && node.collection && isDefinitelyVariantExpr(*node.collection)) {
            collIsVariantVal040c = true;
        }
        // 账 #257 第十五层: 集合表达式是**工程类实例**时, 它不是 IDispatch
        // (结构体首字段 `__comObj` 是 back-ptr 且常为 NULL) —— Fix 247 那句
        // "本身是类实例指针 (void* 兼容), vb6_ForEach_Init 直接接收" 只在**类型**上成立,
        // 运行期不行: ForEach_Init 按 IDispatch 走 GetIDsOfNames(L"Count") ⇒ 读
        // `[NULL+0x14]` 当场 AV。
        // 实测 ComCtlsDemo ListView.ctl:7223 RebuildListItems
        //   `For Each ListItem In Me.ListItems`
        //   → vb6_ForEach_Init(vb6_ListView_prop_get_ListItems((void*)me))
        //   → av read target=0x14 @ vb6_ComGetIdsOfNames+0x87。
        // VB6 里工程类的 For Each 走的是它自己的 `NewEnum` 成员 (VB_UserMemId = -4):
        // 有这一枚就直调, 把 IEnumVARIANT 交给 vb6_ForEach_InitFromEnumIface。
        // 没有 NewEnum 的 (或推不出类的) 保持原样 —— 那种集合本来就是真 IDispatch。
        std::string feInitFn = "vb6_ForEach_Init";
        // b984: 窗体控件数组的 For Each (`For Each pic In picPanel` / `For Each mOpt In
        // optModified`) —— 控件数组的 C 符号是 `vb6_arr_<控件名>` (vb6_CtrlArr)，
        // 不是单控件 hwnd 槽；交 RTL 合成枚举器逐项包装控件宿主对象。
        {
            auto* feCollArr = dynamic_cast<IdentifierExpr*>(node.collection.get());
            if (feCollArr) {
                const std::string arrLower = Symbol::toLower(feCollArr->name);
                if (knownControlArrays_.count(arrLower)
                    && !knownLocalVars_.count(arrLower)
                    && !knownVariantVars_.count(arrLower)
                    && !knownObjectVars_.count(arrLower)) {
                    std::string arrOrig = arrLower;
                    auto itArrOrig = knownFormControlOriginalNames_.find(arrLower);
                    if (itArrOrig != knownFormControlOriginalNames_.end())
                        arrOrig = itArrOrig->second;
                    feInitFn = "vb6_ForEach_InitCtrlArr";
                    collExpr = "&vb6_arr_" + cIdent(arrOrig);
                }
            }
        }
        // For Each Form In Forms (Outlook2013 frmMain:273): RTL 窗体注册表的
        // 合成枚举器 —— 裸 `Forms` 落变量兜底发 vb6_ForEach_Init(Forms) (C2065)。
        // 仅当 `Forms` 不是本工程同名变量时接管 (与 ident 内建对象段同一口径)。
        {
            auto* feCollForms = dynamic_cast<IdentifierExpr*>(node.collection.get());
            if (feCollForms && Symbol::toLower(feCollForms->name) == "forms"
                && !knownLocalVars_.count("forms") && !knownVariantVars_.count("forms")
                && !knownObjectVars_.count("forms") && !knownFormControls_.count("forms")) {
                feInitFn = "vb6_ForEach_InitForms";
                collExpr = "";
            }
        }
        // P3 缺口② 落点: Variant 值的包裹在这里一次成型。
        // 裸变量 (IdentifierExpr) 且没有别的枚举器接管 ⇒ 交**整只 VARIANT 的地址**给
        // vb6_ForEach_InitVariant (运行期阵列判据); 其余形态照改前 `VariantToObjectVal(...)`
        // 一字不动 (复杂右值取址在 C 里不合法, 不能硬换)。
        // 第384格 (VBMAN ActiveX DLL): 裸 Variant 变量（`Dim A: A = Array(1,2,3)`）
        // 被 inferClassTypeOfExpr 认成内建 Collection，于是 NewEnum 那一支把整只
        // VARIANT 当 Collection* 传 ⇒ C2440（Demo.c:867 实测）。这里按**AST 的 Variant
        // 档**把两支都改回运行期判档：`vb6_ForEach_InitVariant(&A)`（与 382 同一条出口）。
        // 闸门: 只收**普通变量** —— `Set d = CreateObject(...)` 这类晚绑定对象变量
        // （knownObjectVars_ / knownTypedComVars_ / knownClassVars_ 里已登记）必须继续
        // 走 NewEnum 那一支，否则 tests/dict_native 的 `For Each k In d` 会一枚不收
        // （实测 d90/d108 两行转空）。
        bool isPlainVariantVar384 = false;
        if (!collIsVariantVal040c && node.collection
            && node.collection->kind == ASTNodeKind::IdentifierExpr
            && inferExprType(*node.collection) == Vb6Type::Variant) {
            std::string low384 = static_cast<IdentifierExpr&>(*node.collection).name;
            std::transform(low384.begin(), low384.end(), low384.begin(), ::tolower);
            // 只看“推成**内建 Collection** 的 Variant 变量”这一种错位：真工程类 /
            // 晚绑定对象 (Dictionary 等) 推出来的类名不是它，继续走 NewEnum。
            const std::string cls384 = Symbol::toLower(inferClassTypeOfExpr(*node.collection));
            isPlainVariantVar384 = (cls384 == "ccollection" || cls384 == "collection")
                                   && knownVariantVars_.count(low384) > 0
                                   && !knownObjectVars_.count(low384)
                                   && !knownTypedComVars_.count(low384);
        }
        if (isPlainVariantVar384) {
            collIsProjectClass247 = false;
            collIsVariantVal040c = true;
        }
        if (collIsVariantVal040c) {
            if (node.collection && node.collection->kind == ASTNodeKind::IdentifierExpr
                && feInitFn == "vb6_ForEach_Init") {
                feInitFn = "vb6_ForEach_InitVariant";
                collExpr = "&" + collExpr;
            } else {
                // 账 §11.289: 集合表达式本身已经是**对象指针**（COM 对象属性读 /
                // 晚绑定调用返回的对象）时不能再套 VariantToObjectVal —— 它收的是
                // 整只 vb6_VARIANT，拿 void* 喂就是 C2440。
                // 实测 filterList：`For Each li In lv.ListItems` ⇒
                //   vb6_ForEach_Init(vb6_VariantToObjectVal(vb6_ComGetObjectProp(lv, L"ListItems")))
                // 共 19 处。
                // 账 §11.293: 集合表达式已经是**对象指针**时不能再套 VariantToObjectVal。
                // 判据统一走 isObjectReturningCallText293（按属性名排宿主伪对象；
                // `vb6_ComGetProp(` 改走同参的 `vb6_ComGetObjectProp(`）。
                // 实测 filterList：`For Each li In currentLV.ListItems` /
                //   `For Each li In lvFilter.ListItems` ⇒ C2440（void* → vb6_VARIANT）。
                const bool isComGetProp293 = collExpr.rfind("vb6_ComGetProp(", 0) == 0;
                if (isComGetProp293) {
                    collExpr = "vb6_ComGetObjectProp" + collExpr.substr(strlen("vb6_ComGetProp"));
                }
                collExpr = isObjectReturningCallText293(collExpr)
                             ? collExpr
                             : "vb6_VariantToObjectVal(" + collExpr + ")";
            }
        }
        // 第384格 (VBMAN ActiveX DLL): 集合表达式是 **Variant 槽**时不许走工程类的
        // `NewEnum` 那一支。`For Each x In A`（A 是 Variant 数组，Demo.bas）推出来
        // 的类名是内建 Collection ⇒ 发 `vb6_ForEach_InitFromEnumIface((void*)
        // vb6_cCollection_NewEnum(A))`，把整只 VARIANT 当 Collection* 传 ⇒ C2440
        // （Demo.c:867 实测）。变体槽的路本来就是上一段那枚运行期判档的
        // `vb6_ForEach_InitVariant(&A)`，这里只是不让第二支把它顶掉。
        if (collIsProjectClass247 && !collIsVariantVal040c) {
            const std::string cls247 = inferClassTypeOfExpr(*node.collection);
            const std::string newEnumFn247 = resolveClassMemberCall(cls247, "NewEnum");
            if (!newEnumFn247.empty()) {
                feInitFn = "vb6_ForEach_InitFromEnumIface";
                collExpr = "(void*)" + newEnumFn247 + "(" + collExpr + ")";
            }
        }
        // 第382格 (VBMAN ActiveX DLL): 集合表达式是一枚**现造的 VARIANT 值**
        // (`Dic(k).Keys` 这族晚绑定读交回 `vb6_VariantFromComResult(ComGetProp(...))`)
        // 时，ForEach 要的是一枚可枚举的 Value：
        //   · 直接发给 vb6_ForEach_Init ⇔ C2172（实参不是指针，cIni/cLang 实测两处）；
        //   · 包 `vb6_VariantToObjectVal(...)` 会把“变体数组”那一档丢掉 ——
        //     `Dictionary.Keys()` 交回的正是一枚 SafeArray，VB6 就是逐个元素遍历。
        // 正确出口是 vb6_ForEach_InitVariant(&tmp)（按 vt 判阵列/对象）；右值取不了址，
        // 先在**循环作用域**落一枚临时量（不能用语句级回收：语句末清掉就把枚举器持有的
        // 数组本体带走了），循环结束、Release 之后再清。
        std::string feCollTmpVar382;
        if (collExpr.rfind("vb6_VariantFromComResult(", 0) == 0
            || collExpr.rfind("vb6_VariantFromStackVARIANT(", 0) == 0) {
            feCollTmpVar382 = "_fe_coll_" + std::to_string(tmpIdx);
            c_.emitLine("vb6_VARIANT " + feCollTmpVar382 + " = " + collExpr + ";");
            collExpr = "&" + feCollTmpVar382;
            feInitFn = "vb6_ForEach_InitVariant";
        }
        c_.emitLine("void* " + enumVar + " = " + feInitFn + "(" + collExpr + ");");
        c_.emitLine("VARIANT " + feVar + ";");
        c_.emitLine("if (" + enumVar + ") {");
        c_.indent();
        c_.emitLine("while (vb6_ForEach_Next(" + enumVar + ", (void*)&" + feVar + ")) {");
        c_.indent();
        // P24-05: For Each循环变量类型感知赋值
        // Object类型 → vb6_VariantToObject提取IDispatch*
        // Variant类型 → vb6_VariantFromStackVARIANT转换为vb6_VARIANT
        {
            std::string lower = node.varName;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // vbeclipse: knownVariantVars_ 必须**先判**. knownObjectVars_ 跨过程不清空
            // (Fix 157f), 而同名变量在不同过程里可以声明成不同类型 — ucTabStrip.ctl
            // 前两个过程 `Dim l_Tab As Object` (243/274) 把 l_tab 记进 knownObjectVars_,
            // 后面 `Dim l_Tab As Variant` (322/373) 的 For Each 于是走 Object 分支发
            // `l_Tab = vb6_ComUnpackObject(&fe_var)` (void*) → 赋给 vb6_VARIANT → C2440
            // (ucTabStrip.c 301/353/394). 本过程的 Dim 已把名字登记进 knownVariantVars_,
            // C 侧声明就是 vb6_VARIANT, 故先判它.
            if (knownVariantVars_.count(lower)) {
                emitVariantSlotStore(varAcc, "vb6_VariantFromStackVARIANT(&" + feVar + ")", true);  /* §B164 站③ COM 集合: 栈 VARIANT 带权副本 = 自己持有(改前只赋不清, 每元素漏 81/71 B) */
            } else if (const std::string iface174 = slotLegacyIfaceViewName(lower); !iface174.empty()) {
                // 账 #305 新账 #471 (第一百七十四刀) 站A: 循环变量是**视图** (值结构体 `vb6_iface_<I>`)
                // ⇒ 那一发既不能收 `vb6_VARIANT` (两台实测 = cl C2440, 语料 `Ray.vbp` 这一族 14 站),
                // 也不能按工程类那一档去 cast 成 `vb6_cls_<I>*` (第一百六十五刀撞过的那一发)。
                // 元素是集合交回来的本族包装器: 「它是哪一枚实现类」只有运行期知道 —— 接口自己铸的
                // 那一发 `view_from` 按类名选中那一对 wrap (`static` 的 vtbl 在实现类那份 TU 里,
                // 消费侧看不见, 所以这一问必须留在运行期)。视图是**借来的值** ⇒ 不退旧, 与第一百七十二刀站B 一字口径。
                // 三行的**次序**是判据的一部分: `vb6_ComObject_GetInstance` 头一句就是 `obj->vtable` 的裸读
                // (它自己不带闸, 见 vb6comserver_obj.c:659 那条宿主 HWND 回落), 而集合里完全可以塞着不是本族
                // 包装器的东西 (数值元素 / 外部 COM 对象 / 控件句柄)。`ClassNameA` 第一句问的正是那位唯一
                // 权威 `vb6_ComObject_IsBoxed` ⇒ 先取名字, 名字非空才敢要实例, 认不出交 NULL 视图 (静默)。
                const std::string box174 = "_vb6_fe_box_" + std::to_string(tmpIdx);
                const std::string name174 = "_vb6_fe_name_" + std::to_string(tmpIdx);
                c_.emitLine("void* " + box174 + " = vb6_ComUnpackObject(&" + feVar + ");");
                c_.emitLine("const char* " + name174 + " = vb6_ComObject_ClassNameA(" + box174 + ");");
                c_.emitLine(varAcc + " = " + legacyIfaceViewFromFn(iface174) + "("
                            + name174 + " ? vb6_ComObject_GetInstance(" + box174 + ") : (void*)0"
                            + ", " + name174 + ");");
            } else if (const std::string ifaceR4 = slotIvrefViewName(lower); !ifaceR4.empty()) {
                // 账 #305 (R4 收口) 同一站的**新式**档: 循环变量是薄指针 `vb6_ivref_<I>*`。
                // R4 之后可创建的空体接口类也进 ivreg_, 同一份夹具 (k174) 的循环变量就从值结构体
                // 变成了薄指针; 不认这一档就落最后一臂, 把 `vb6_VARIANT` 赋给薄指针 (cl C2440)。
                // 元素的身份问法与上一档一字不差 (先 ClassNameA 再 GetInstance); 视图怎么造问接口
                // 自己那一发 (`<I>_from_class` → 实现类的 `vb6_iv_thin_of_<C>`), 不在这里另立。
                // 所有权与别的薄指针槽一致 (B05): 旧值 Release、新值 AddRef —— 出口那一发
                // `scope-exit release` 记的正是这一枚, 借来不登记就会提前销毁实例。
                const std::string box174 = "_vb6_fe_box_" + std::to_string(tmpIdx);
                const std::string name174 = "_vb6_fe_name_" + std::to_string(tmpIdx);
                c_.emitLine("void* " + box174 + " = vb6_ComUnpackObject(&" + feVar + ");");
                c_.emitLine("const char* " + name174 + " = vb6_ComObject_ClassNameA(" + box174 + ");");
                emitIvrefRefSet(varAcc, ifaceR4,
                    ivrefIfaceViewFromFn(ifaceR4) + "("
                        + name174 + " ? vb6_ComObject_GetInstance(" + box174 + ") : (void*)0"
                        + ", " + name174 + ")",
                    false);
            } else if (knownObjectVars_.count(lower) || knownTypedComVars_.count(lower)) {
                c_.emitLine(varAcc + " = vb6_ComUnpackObject(&" + feVar + ");  /* P24-05: For Each Object: VARIANT→IDispatch* */");
            } else if (knownClassVars_.count(lower)) {
                // Fix 090aa: 项目类变量 (vb6_cls_X*) 作 For Each 元素 — 元素是
                // COM VARIANT(IDispatch*), 提取后 cast 到类指针. 此前漏查 knownClassVars_
                // → 走 Variant 分支 oClient = vb6_VARIANT → C2440.
                // ucTreeView: pdispVal 是 **vb6_ComObject 包装器**（vb6comserver.h 布局:
                // x86 偏移 12 才是 vb6Instance）。直接当 vb6_cls_X* 读字段实测 AV
                // (RecurCalcTreeWidth 的 N->SubText, av read target=0x650060)。还原必须
                // **定点**放这里: vb6_ComUnpackObject 保持原语义(交 IDispatch), 否则接口视图
                // /As Object 那一族拿不到可 QI 的指针 (k174_vieweach_station_a sum 303→0)。
                const std::string boxClass = "_vb6_fe_box_" + std::to_string(tmpIdx);
                c_.emitLine("void* " + boxClass + " = vb6_ComUnpackObject(&" + feVar + ");");
                c_.emitLine(varAcc + " = (vb6_cls_" + cIdent(knownClassVars_[lower])
                            + "*)vb6_ComObject_UnboxVb6Instance(" + boxClass + ");  /* P24-05: For Each 项目类: 包装器→实例 */");
            } else {
                emitVariantSlotStore(varAcc, "vb6_VariantFromStackVARIANT(&" + feVar + ")", true);  /* §B164 站③ COM 集合: 栈 VARIANT 带权副本 = 自己持有(改前只赋不清, 每元素漏 81/71 B) */
            }
        }
        emitStmtList(node.body);
        c_.emitLine("vb6_VariantClearWin(&" + feVar + ");  /* P24-03: 栈VARIANT只清不清 (对象档走 RTL 判据, 伪对象不按 COM 协议解引用) */");
        c_.dedent();
        c_.emitLine("}");
        c_.emitLine("vb6_ForEach_Release(" + enumVar + ");");
        if (!feCollTmpVar382.empty())
            c_.emitLine("vb6_VariantClear(&" + feCollTmpVar382 + ");");
        c_.dedent();
        c_.emitLine("}");
        c_.dedent();
        c_.emitLine("}");
    }
    c_.emitLine(exitLabel + ":;  /* Exit For target */");

    loopStack_.pop_back();
}



} // namespace vb6c3
