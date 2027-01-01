#include "backend/cgen.hpp"
#include "common/canvas_drawing.hpp"  // 账 #232①: 画布动词表 (绘图码头问它要名字与"这一档有没有出口")
#include "common/host_pseudo.hpp"  // b937: hostPseudoFixedRtlMethod (qualified host-pseudo method call params)
#include "common/reserved_stmt_keyword.hpp"  // 账 §56.50: 保留语句关键字顶不掉 (与语义层同一处权威)
#include "common/vb_global_members.hpp"      // b990: VB library VB.<member>(...) callee lowering
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <cstdio>
#include "driver/detail/phase_timing.hpp"   // ai/030 续: call 分段打点 (c3StatSplit; 必须在 namespace 外)

namespace vb6c3 {

// --- cgen_expr_call.cpp: IndexOrCallExpr 求值（数组索引 / 函数调用统一路径） ---
// 2026-09-17 拆分：原 3627 行单文件（单函数 visit(IndexOrCallExpr&) 占函数体 3611 行）拆为
//   本文件（伞文件）                             —— 前置说明 + visit(IndexOrCallExpr&) 函数骨架
//   detail/cgen_expr_call_prelude.inc           —— 头部局部变量 + ParamArray 识别 + Variant 数组索引识别（原 13~299 行）
//   detail/cgen_expr_call_builtin_pre.inc       —— 内置函数前置拦截：IIf / VarPtr / TypeName(Me) / Choose / Array / IsMissing / Len(udt)（原 300~620 行）
//   detail/cgen_expr_call_callee_ident.inc      —— Fix 037 IdentifierExpr callee：Pattern F / F2 / G（原 621~805 行）
//   detail/cgen_expr_call_callee_member.inc     —— Fix 037 MemberAccessExpr callee：Pattern A / B / C / D（原 806~1009 行）
//   detail/cgen_expr_call_callee_withm.inc      —— Fix 060 WithMemberExpr callee + callee 发射 + WebBrowser/ListBox 方法拦截（原 1010~1167 行）
//   detail/cgen_expr_call_com_bind.inc          —— COM 后期/前期绑定检测（P6.2/P6.3/P6.4）+ callee 拆分判定（原 1168~1553 行）
//   detail/cgen_expr_call_callee_params.inc     —— callee 形参解析：calleeParams / builtin / Declare / ANSI（原 1554~1770 行）
//   detail/cgen_expr_call_arg_emit.inc          —— 位置实参发射（一）：UDT 打包 / Declare ANSI / ByRef 取地址（原 1771~2136 行）
//   detail/cgen_expr_call_arg_variant.inc       —— 位置实参发射（二）：ByVal Variant 包装 / Variant 提取（原 2137~2453 行）
//   detail/cgen_expr_call_named_args.inc        —— named 实参（含 Optional 空位填充）+ argList 组装 + ParamArray 展开（原 2454~2860 行）
//   detail/cgen_expr_call_builtin_fixup.inc     —— 内置函数调用点修正：UBound/LBound、字符串/日期/财务函数、实参个数（原 2861~3250 行）
//   detail/cgen_expr_call_opt_pad.inc           —— Optional 参数补齐 + IsMissing _has_ 标志 + 隐式 me 实参（原 pad_conv 5~81 行）
//   detail/cgen_expr_call_conv_cstr.inc         —— CStr 家族适配：按实参类型选 CStr/CStrSingle/CStrLong/CStrDbl（原 pad_conv 82~164 行）
//   detail/cgen_expr_call_conv_numeric.inc      —— 数值转换函数适配：CInt/CLng/CDbl/CByte/CSng/CBool（原 pad_conv 165~248 行）
//   detail/cgen_expr_call_conv_output.inc       —— 输出侧适配：MsgBox / Format 首参包装 + CStr 兜底（原 pad_conv 249~353 行）
//   detail/cgen_expr_call_conv_varargs_lenb.inc —— CallByName 变参打包 + LenB 类型分派（原 pad_conv 354~436 行）
//   detail/cgen_expr_call_builtin_argtype.inc   —— 内建函数实参类型适配 Fix 108c（原 pad_conv 437~546 行）
// 16 个 .inc 是「函数体片段」，在 visit(IndexOrCallExpr&) 的函数体内被 #include（C++ 允许），故不用 .cpp/.hpp 后缀 ——
// 它们不是独立编译单元，单独 include 会编译不过。片段内局部变量与 Pattern 拦截分支原样不动，逐行未改 → 零行为改动。
// 其中 arg_emit / arg_variant 两段位于 1771 行那个遍历位置实参的 for 循环内部（相对花括号深度 1），
// 单看片段自身不闭合，但头 + 全部片段 + 尾拼回后与原文件逐行一致、语义等价。
// 2026-09-19：原 pad_conv.inc（545 行）按函数体内既有的顶层分节注释再切 6 段（全部自身花括号平衡），
// 切分脚本对「片段按序拼回 == 拆分前原文件对应区间」做逐字节断言。

// 内置函数表 (builtinFuncs) + 键集合 (kBuiltinFuncNames): 与 cgen_expr_ident.cpp 同一份
// (内部链接, 各 TU 一份副本), 供下面 Pattern G 判定"内置函数优先于类成员属性"时复用。
#include "backend/detail/expr/cgen_expr_ident_builtin_table.inc"

void CCodeGen::visit(IndexOrCallExpr& node) {
    // 第一百零五刀 (§11.83): 嵌套调用的实参不参与**外层语句**的实参位守卫。
    // 例子: `SetWindowSubclass(h, thunk, ObjPtr(CurrControl), 0)` —— 外层语句设了
    // stmtCallArgSerial_，而内层 `ObjPtr(...)` 的实参也被当成“要提升的实参”
    // ⇒ `vb6_VARIANT _ag = CurrControl` C2440 + `vb6_ObjPtr(_ag)` C2172
    // （实测 FlexGridX86 的 VisualStyles.c(162)/(195)/(197)）。
    struct ArgDepth105 { int& d; ArgDepth105(int& v) : d(v) { d++; } ~ArgDepth105() { d--; } };
    ArgDepth105 argDepth105_{argNestDepth_};
    // b990: VB library (vb6.olb) call form `VB.<member>(...)` — normalize the callee
    // to the bare identifier so the call-callee patterns for bare names apply
    // (Forms(i) / Printers(i) / Licenses(i) / builtin LoadPicture / LoadRes* / ...).
    if (node.callee && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maVb = static_cast<MemberAccessExpr&>(*node.callee);
        if (maVb.object && maVb.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& obVb = static_cast<IdentifierExpr&>(*maVb.object);
            const std::string obLow = Symbol::toLower(obVb.name);
            if (vbGlobalQualifierLower(obLow) && !knownLocalVars_.count(obLow)
                && !knownVariantVars_.count(obLow) && !knownObjectVars_.count(obLow)
                && vbGlobalMemberLower(Symbol::toLower(maVb.memberName))) {
                node.callee = std::make_unique<IdentifierExpr>(maVb.loc, maVb.memberName);
            }
        } else if (maVb.object && maVb.object->kind == ASTNodeKind::MemberAccessExpr
                   && vbGlobalMemberLower(Symbol::toLower(maVb.memberName))) {
            // `VB.Global.<member>(...)`: unwrap the Global coclass prefix.
            auto& gWrapC = static_cast<MemberAccessExpr&>(*maVb.object);
            if (gWrapC.object && gWrapC.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& gRootC = static_cast<IdentifierExpr&>(*gWrapC.object);
                const std::string gRootCLow = Symbol::toLower(gRootC.name);
                if (vbGlobalQualifierLower(gRootCLow) && !knownLocalVars_.count(gRootCLow)
                    && !knownVariantVars_.count(gRootCLow) && !knownObjectVars_.count(gRootCLow)
                    && Symbol::toLower(gWrapC.memberName) == "global") {
                    node.callee = std::make_unique<IdentifierExpr>(maVb.loc, maVb.memberName);
                }
            }
        }
    }
    // Delegate 直调 (tB 扩展): op(a,b) → ((vb6_del_t_op)(op))(a,b), 独立短路径
    if (node.isDelegateCall) { emitDelegateCall(node); return; }
    // blade-458: VB6 member-address idiom. The project stores a class method address
    // in a module-level Long via `pvAddressOfFoo.Foo(...)` (receiver name starts with
    // "pvAddressOf"). Emit the C function address instead of a COM/vtable call on the
    // receiver; AddRef and Release use the same helper convention.
    // b923: when decl pass generated a VB6-ABI (`__stdcall(this, args..., retptr)`)
    // adapter for that member, hand out the adapter address.  The raw C body is cdecl
    // and returns the value in EAX, so it cannot be called directly by OS/COM thunks.
    if (!node.isDelegateCall && node.callee
        && node.callee->kind == ASTNodeKind::MemberAccessExpr && !moduleName_.empty()) {
        auto& maAddr = static_cast<MemberAccessExpr&>(*node.callee);
        std::string recvNameAddr;
        if (maAddr.object) {
            if (maAddr.object->kind == ASTNodeKind::IdentifierExpr) {
                recvNameAddr = static_cast<IdentifierExpr&>(*maAddr.object).name;
            } else if (maAddr.object->kind == ASTNodeKind::MemberAccessExpr) {
                recvNameAddr = static_cast<MemberAccessExpr&>(*maAddr.object).memberName;
            }
        }
        const std::string recvLowerAddr = Symbol::toLower(recvNameAddr);
        if (recvLowerAddr.rfind("pvaddressof", 0) == 0) {
            const std::string memberLower = Symbol::toLower(maAddr.memberName);
            if (methodAddrThunks_.count(memberLower)) {
                lastExpr_ = "(int32_t)(intptr_t)&"
                    + methodAddrThunkName(moduleName_, memberLower);
                return;
            }
            if (node.positional.empty() && node.named.empty()) {
                const std::string addrFn = resolveClassMemberCall(moduleName_, maAddr.memberName);
                if (!addrFn.empty()) {
                    lastExpr_ = "(int32_t)(intptr_t)&" + addrFn;
                    return;
                }
            }
        }
    }
    // 重载变体 (O2): callee 是标识符且语义层选定非 head 变体时, 把符号键后缀
    // 交给 ident 发射路径消费 (visit(IdentifierExpr) 的过程分支)。
    if (!node.calleeOvlSuffix.empty() && node.callee &&
        node.callee->kind == ASTNodeKind::IdentifierExpr) {
        pendingCalleeOvl_ = node.calleeOvlSuffix;
    }
    std::chrono::steady_clock::time_point _c3sCall = std::chrono::steady_clock::now();
#include "backend/detail/expr/cgen_expr_call_prelude.inc"
    // 控件数组元素作表达式：本模块裸名 `arr(i)` 与跨窗体 / Me 的 `Form.Ctrl(i)`。
    // 后者旧发码把内层拼成零参访问器，外层补下标后仍是 void*；赋给 Double / 与
    // Double 比较即 C2440（PhotoDemon pdSelection.c 桶 A）。两条腿共用下面同一个
    // ctrlDefaultReadExpr 出口，判定/读数仍只问 ctrlDefaultPropOf。
    if (node.callee && node.named.empty()) {
        std::string caLower;
        std::string atCA;
        std::string scopeFormCA;
        if (node.callee->kind == ASTNodeKind::IdentifierExpr) {
            auto& idCA = static_cast<IdentifierExpr&>(*node.callee);
            caLower = Symbol::toLower(idCA.name);
            if (knownControlArrays_.count(caLower)) {
                std::string origCA = idCA.name;
                auto itOCA = knownFormControlOriginalNames_.find(caLower);
                if (itOCA != knownFormControlOriginalNames_.end()) origCA = itOCA->second;
                std::string idxCA = "0";
                // 账 #305 第381刀复用: 控件数组下标若是 Variant 标量则包
                // vb6_VariantToLong; 真 int / 字面量原样交 → 既有工程零漂移。
                if (!node.positional.empty()) { idxCA = ctrlIndexIntArg(*node.positional[0]); }
                atCA = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(origCA) + ", " + idxCA + ")";
            } else {
                caLower.clear();
            }
        } else if (node.callee->kind == ASTNodeKind::MemberAccessExpr && !inMemberObjectEmit_
                   && !node.positional.empty()) {
            auto& maCA = static_cast<MemberAccessExpr&>(*node.callee);
            scopeFormCA = maCA.object ? formNameOfRefExpr(*maCA.object) : std::string();
            std::string caNameMem = Symbol::toLower(maCA.memberName);
            if (!scopeFormCA.empty()
                && (knownControlArrays_.count(caNameMem)
                    || ctrlArrayElemDefaultProp(scopeFormCA, maCA.memberName).folds)) {
                caLower = caNameMem;
                if (knownControlArrays_.count(caLower)) {
                    // P7.6e: 本模块限定控件数组元素与裸名同一出口 (Load Me.Arr(i)/With Me.Arr(i)):
                    // 交 vb6_CtrlArr_GetAt, 不再走 vb6_form_ctrl_<Form>_<Arr>(i) 单控件访问器。
                    std::string origCA = maCA.memberName;
                    auto itOCA = knownFormControlOriginalNames_.find(caLower);
                    if (itOCA != knownFormControlOriginalNames_.end()) origCA = itOCA->second;
                    std::string idxCA = ctrlIndexIntArg(*node.positional[0]);
                    atCA = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(origCA) + ", " + idxCA + ")";
                } else {
                    std::string idxCA;
                    emitExpr(*node.positional[0]); idxCA = lastExpr_;
                    atCA = "vb6_form_ctrl_" + cIdent(scopeFormCA) + "_"
                         + cIdent(maCA.memberName) + "(" + idxCA + ")";
                }
            }
        }
        if (!caLower.empty() && !atCA.empty()) {
            const std::string savedScopeCA = ctrlDefaultScopeForm_;
            if (!scopeFormCA.empty()) ctrlDefaultScopeForm_ = scopeFormCA;
            std::string foldedCA;
            if (!suppressDefaultProp_) foldedCA = ctrlDefaultReadExpr(caLower, atCA);
            ctrlDefaultScopeForm_ = savedScopeCA;
            lastExpr_ = foldedCA.empty() ? atCA : foldedCA;
            return;
        }
    }
#include "backend/detail/expr/cgen_expr_call_builtin_pre.inc"
    c3StatSplit(8, _c3sCall);   // ai/030 续: call:prelude+builtin_pre
#include "backend/detail/expr/cgen_expr_call_callee_ident.inc"
#include "backend/detail/expr/cgen_expr_call_callee_member.inc"
#include "backend/detail/expr/cgen_expr_call_callee_withm.inc"
#include "backend/detail/expr/cgen_expr_call_com_bind.inc"
    c3StatSplit(9, _c3sCall);   // call:callee (ident/member/withm/com_bind)
#include "backend/detail/expr/cgen_expr_call_callee_params.inc"
    c3StatSplit(10, _c3sCall);  // call:params
    if (callee == "vb6_InStr") {
        const std::string instrVExit = nullFamilyVExitCName(node);
        if (!instrVExit.empty()) callee = instrVExit;
    }
#include "backend/detail/expr/cgen_expr_call_arg_emit.inc"
#include "backend/detail/expr/cgen_expr_call_arg_variant.inc"
#include "backend/detail/expr/cgen_expr_call_named_args.inc"
    c3StatSplit(11, _c3sCall);  // call:args
#include "backend/detail/expr/cgen_expr_call_builtin_fixup.inc"
#include "backend/detail/expr/cgen_expr_call_opt_pad.inc"
    c3StatSplit(12, _c3sCall);  // call:fixup+pad
#include "backend/detail/expr/cgen_expr_call_conv_cstr.inc"
#include "backend/detail/expr/cgen_expr_call_conv_numeric.inc"
#include "backend/detail/expr/cgen_expr_call_conv_output.inc"
#include "backend/detail/expr/cgen_expr_call_conv_varargs_lenb.inc"
#include "backend/detail/expr/cgen_expr_call_builtin_argtype.inc"
}

// 账 #305 第63刀 (blade-462b): ParamArray 打包的**唯一主人**。原内联在 visit(IndexOrCallExpr&)
// 的 named-args 段 (cgen_expr_call_named_args.inc:313~526)，逐语句照搬到这一成员函数，
// 只把 `node.positional`→形参 positional、`node.omittedArgs`→形参 omittedArgs，其余
// (tempCounter_ / c_ / knownLongPtrVars_ / currentProc_ / comPackExpr / inferExprType /
// isVariantSlot) 都是 CCodeGen 成员 —— 生成语句逐字不变，模块级 PA 语料零发码漂移。
// 接收者: ① 上面的 named-args 段 (常规 module/方法调用)；② blade-462b 的 `.cls` 接口
// 薄 vtable 直调 (ivrefVtableCall)。positional 允许为空 (调用点拿不到 AST 节点时) ⇒ 各
// `argIdx < positional.size()` 分支落空，退到文末按 C 文本形状分桶 (looksLikeBSTR / SetLong)。
std::string CCodeGen::packParamArrayTail(const std::vector<std::string>& args,
                                         const std::vector<ExprPtr>& positional,
                                         const std::set<size_t>& omittedArgs,
                                         int normalCount, int paArgCount) {
    std::string paVar = "_pa_" + std::to_string(tempCounter_++);
    if (paArgCount > 0) {
        c_.emitLine("SAFEARRAY* " + paVar + " = vb6_PA_Create(" + std::to_string(paArgCount) + ");");
        for (int i = 0; i < paArgCount; i++) {
            int argIdx = normalCount + i;
            if (argIdx < (int)args.size()) {
                // Fix 122: ParamArray 省略实参位 (DeArray x, A, , C 的空位) 在上方缺省值填充
                // 阶段被填成 defaultValue(Variant)=vb6_VariantEmpty(), 此处按 PA_SetLong 发射
                // → PA_SetLong(pa, i, vb6_VARIANT) C2440 (cToolsArray.c 123). VB6 语义: ParamArray
                // 省略位 = Missing (VT_ERROR/DISP_E_PARAMNOTFOUND), IsMissing(OutVars(i)) 才为真.
                // 复用 vb6_ComPackMissing() (返回堆上 VARIANT*, SafeArrayPutElement 会复制内容), 发射后立即释放.
                if (omittedArgs.count((size_t)argIdx)) {
                    c_.emitLine("{ void* _pa_missing_" + std::to_string(tempCounter_) + " = vb6_ComPackMissing(); vb6_PA_SetVariant(" + paVar + ", " + std::to_string(i) + ", (VARIANT*)_pa_missing_" + std::to_string(tempCounter_) + "); vb6_ComVarFree(_pa_missing_" + std::to_string(tempCounter_) + "); }");
                    tempCounter_++;
                    continue;
                }

                std::string paArgExpr = args[argIdx];

                bool isLongArg = false;
                bool isDoubleArg = false;
                if (argIdx < (int)positional.size()) {
                    auto& paArg = positional[argIdx];
                    if (paArg->kind == ASTNodeKind::LiteralExpr) {
                        auto& lit = static_cast<LiteralExpr&>(*paArg);
                        if (lit.literalKind == LiteralKind::Integer) isLongArg = true;
                        else if (lit.literalKind == LiteralKind::Double) isDoubleArg = true;
                    }
                }

                /* Fix 082: Check if arg is a COM interface pointer or VarPtr result.
                   These are pointer-sized and must use PA_SetLongPtr on x64. */
                bool isComPtrArg = false;
                if (argIdx < (int)positional.size()) {
                    auto& paArg = positional[argIdx];
                    // Check for VarPtr/ObjPtr/StrPtr call
                    if (paArg->kind == ASTNodeKind::IndexOrCallExpr) {
                        auto& callNode = static_cast<IndexOrCallExpr&>(*paArg);
                        if (callNode.callee && callNode.callee->kind == ASTNodeKind::IdentifierExpr) {
                            auto& ident = static_cast<IdentifierExpr&>(*callNode.callee);
                            std::string vpLower = ident.name;
                            std::transform(vpLower.begin(), vpLower.end(), vpLower.begin(), ::tolower);
                            if (vpLower == "varptr" || vpLower == "objptr" || vpLower == "strptr") {
                                isComPtrArg = true;
                            }
                        }
                    }
                    // Check for LongPtr/Object variable (COM interface pointer)
                    if (paArg->kind == ASTNodeKind::IdentifierExpr) {
                        auto& ident = static_cast<IdentifierExpr&>(*paArg);
                        std::string identLower = ident.name;
                        std::transform(identLower.begin(), identLower.end(), identLower.begin(), ::tolower);
                        if (knownLongPtrVars_.count(identLower)) {
                            isComPtrArg = true;
                        }
                    }
                }
                /* Also detect from C expression: VarPtr result, address-of, COM iface */
                if (!isComPtrArg) {
                    isComPtrArg = (paArgExpr.find("&(") != std::string::npos ||
                                  paArgExpr.find("(intptr_t)") != std::string::npos ||
                                  paArgExpr.find("vb6_ComIface_") != std::string::npos);
                }

                /* 站点: ParamArray 整体转发 —— mIOleInPlaceActivate.bas 的
                   `Invoke = OleInvoke(pInterface, eFunction, arrParam)`。
                   实参是当前过程的 ParamArray 形参本身 (C 侧类型 SAFEARRAY*),
                   VB6 语义是把它当作一个 VT_ARRAY|VT_VARIANT 元素递出去;
                   落到 PA_SetLong 会把指针截成 VT_I4, 接收端 `UBound(varParam)`
                   拿到 NULL 描述符 ⇒ 运行期错误 9 (实测启动即崩)。 */
                bool isParamArrayVarArg = false;
                if (argIdx < (int)positional.size() && positional[argIdx]
                    && positional[argIdx]->kind == ASTNodeKind::IdentifierExpr
                    && currentProc_) {
                    auto& paIdent = static_cast<IdentifierExpr&>(*positional[argIdx]);
                    std::string paIdentLow = Symbol::toLower(paIdent.name);
                    for (auto& curP : currentProc_->P().params) {
                        if (curP.isParamArray
                            && Symbol::toLower(curP.name) == paIdentLow) {
                            isParamArrayVarArg = true;
                            break;
                        }
                    }
                }

                // ParamArray 元素按实参真实档位落进 SAFEARRAY：
                // String -> VT_BSTR，Double -> VT_R8，指针/整数 -> VT_I4/VT_I8，
                // Variant/Object/数组 -> 以通用 Variant 打包（SafeArrayPutElement 拷贝内容）。
                // 不能按 C 文本里是否出现 L" 判串（StatusCode 这类 raw 调用也含 L"StatusCode"），
                // 也不能把对象/BSTR 标识符统统按 SetLong 截断。
                bool paIsHostPacker = false;
                if (!isParamArrayVarArg && argIdx < (int)positional.size()
                    && positional[argIdx]) {
                    paIsHostPacker = (comPackExpr(*positional[argIdx]) == "vb6_ComPackObject");
                }
                Vb6Type paType = Vb6Type::Unknown;
                if (argIdx < (int)positional.size() && positional[argIdx]) {
                    paType = inferExprType(*positional[argIdx]);
                }
                const bool paTypeIsArray = (static_cast<uint16_t>(paType)
                    & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                const Vb6Type paBaseType = paTypeIsArray
                    ? static_cast<Vb6Type>(static_cast<uint16_t>(paType)
                                           & ~static_cast<uint16_t>(Vb6Type::Array))
                    : paType;

                // Forwarding a ParamArray element (e.g. jsRun's ParamArray P
                // passed on to another ParamArray) must preserve the runtime
                // Variant tag: string args such as "6 * 7" must stay VT_BSTR,
                // not be coerced through vb6_VariantToLong (which turned
                // jsRun("eval","6 * 7") into 6).
                const bool paIsParamArrayElement =
                    paArgExpr.find("vb6_PA_GetVariant(") != std::string::npos;

                // Preserve the pre-existing Variant-slot unwrapping contract and
                // its emitted shapes (tests/pd_variant_unbox variant_unbox_shapes).
                bool paVariantUnwrapped = false;
                if (!paIsParamArrayElement && !isParamArrayVarArg && argIdx < (int)positional.size()
                    && positional[argIdx]
                    && isVariantSlot(paArgExpr, positional[argIdx].get())) {
                    if (isDoubleArg) {
                        paArgExpr = "vb6_VariantToDouble(" + paArgExpr + ")";
                    } else if (paArgExpr.find("vb6_BSTR") != std::string::npos
                               || paArgExpr.find("L\"") != std::string::npos) {
                        paArgExpr = "vb6_VariantToString(" + paArgExpr + ")";
                    } else {
                        paArgExpr = "vb6_VariantToLong(" + paArgExpr + ")";
                    }
                    paVariantUnwrapped = true;
                }

                if (isParamArrayVarArg) {
                    c_.emitLine("vb6_PA_SetSafeArray(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                } else if (paIsHostPacker) {
                    /* Collection/host object params must go through vb6_ComPackObject:
                       vb6_ComPackValue(void*) routes to vb6_VariantObject and stores the
                       raw host pointer (e.g. internal vb6_CollRec) as VT_DISPATCH; the
                       SAFEARRAY copy then calls VariantCopy -> IDispatch::AddRef on the
                       struct tag and AVs. vb6_ComPackObject wraps host objects in a real
                       IDispatch (Vb6HostWrap). Clear the temporary after the copy so the
                       packer's reference is balanced. */
                    std::string pvTmp = "_pa_v" + std::to_string(tempCounter_++);
                    c_.emitLine("{ void* " + pvTmp + " = vb6_ComPackObject(" + paArgExpr
                        + "); vb6_PA_SetVariant(" + paVar + ", " + std::to_string(i)
                        + ", (VARIANT*)" + pvTmp + "); vb6_ComVarClear(" + pvTmp + "); }");
                } else if (!paVariantUnwrapped && (paIsParamArrayElement || paTypeIsArray
                           || paBaseType == Vb6Type::Variant
                           || paBaseType == Vb6Type::Object
                           || paBaseType == Vb6Type::UserDefinedType
                           || paBaseType == Vb6Type::Decimal)) {
                    std::string pvTmp = "_pa_v" + std::to_string(tempCounter_++);
                    c_.emitLine("{ void* " + pvTmp + " = vb6_ComPackValue(" + paArgExpr
                        + "); vb6_PA_SetVariant(" + paVar + ", " + std::to_string(i)
                        + ", (VARIANT*)" + pvTmp + "); vb6_ComVarFree(" + pvTmp + "); }");
                } else if (!paVariantUnwrapped && paBaseType == Vb6Type::String) {
                    c_.emitLine("vb6_PA_SetBSTR(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                } else if (!paVariantUnwrapped && (paBaseType == Vb6Type::Double || paBaseType == Vb6Type::Single
                           || paBaseType == Vb6Type::Currency || paBaseType == Vb6Type::Date)) {
                    c_.emitLine("vb6_PA_SetDouble(" + paVar + ", " + std::to_string(i) + ", (double)(" + paArgExpr + "));");
                } else if (!paVariantUnwrapped && (paBaseType == Vb6Type::LongPtr || paBaseType == Vb6Type::LongLong
                           || paBaseType == Vb6Type::ULongLong)) {
                    c_.emitLine("vb6_PA_SetLongPtr(" + paVar + ", " + std::to_string(i) + ", (intptr_t)(" + paArgExpr + "));");
                } else if (isLongArg) {
                    c_.emitLine("vb6_PA_SetLong(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                } else if (isDoubleArg) {
                    c_.emitLine("vb6_PA_SetDouble(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                } else {
                    // 账 §56.59（C2440 桶 E）: 文本里出现 `L"..."` 不等于整只表达式是
                    // BSTR —— `(vb6_ComGetIntProp(o, L"Count") + 100)` 的 C 值仍是
                    // int32_t（PhotoDemon cFileDialogVista 958 行的 ParamArray 实参）。
                    // 算术/比较二元表达式永不产 BSTR（只有 `&` 产），先按形状排除。
                    bool paArgShapeIsBstr = true;
                    if (argIdx < (int)positional.size() && positional[argIdx]
                        && positional[argIdx]->kind == ASTNodeKind::BinaryExpr
                        && static_cast<const BinaryExpr&>(*positional[argIdx]).op
                               != BinaryOp::Concat) {
                        paArgShapeIsBstr = false;
                    }
                    bool looksLikeBSTR = paArgShapeIsBstr && (paArgExpr.find("vb6_BSTR") != std::string::npos ||
                                         paArgExpr.find("L\"") != std::string::npos);
                    if (looksLikeBSTR) {
                        c_.emitLine("vb6_PA_SetBSTR(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                    } else if (isComPtrArg) {
                        /* Fix 082: COM interface pointers and VarPtr() results need PA_SetLongPtr
                           (VT_I8 / intptr_t) to avoid pointer truncation on x64. */
                        c_.emitLine("vb6_PA_SetLongPtr(" + paVar + ", " + std::to_string(i) + ", (intptr_t)" + paArgExpr + ");");
                    } else {
                        c_.emitLine("vb6_PA_SetLong(" + paVar + ", " + std::to_string(i) + ", " + paArgExpr + ");");
                    }
                }
            }
        }
    } else {
        c_.emitLine("SAFEARRAY* " + paVar + " = NULL;");
    }
    return paVar;
}

} // namespace vb6c3
