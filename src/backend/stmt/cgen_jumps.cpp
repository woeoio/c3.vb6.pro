#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_jumps.cpp: 跳转与错误处理语句生成 (GoTo/OnError/Resume/Exit/GoSub) ---

// Fix 092b: For 方向拆分的「副本路径后缀」唯一出口 (LabelStmt 定义 / GoToStmt 引用共用)。
// 语义: 只有**定义在某个被拆 body 里**的标签才需要后缀; 深度 K = 最内层「标签集包含
// 该标签」的拆分层 (collectForBodyLabels 递归收集, 外层集合也含内层标签 ⇒ 最内层即
// 该标签的定义层)。副本位由 splitCopyStack_ 逐层记录。
// 编码: 逐层拼接 —— 该层是第二份发 "_d2"; 该层是第一份、但更深层有第二份时发 "_d1"
// (否则 (外层1, 内层2) 与 (外层2, 内层1) 都拼成 "_d2", 仍然重定义 → C2045);
// 整条路径都是第一份 → 无后缀 (签名形状与 Fix 086 的单层一致)。
std::string CCodeGen::forSplitLabelSuffix(const std::string& labelLower) const {
    size_t depth = 0;
    for (size_t k = 0; k < forSplitLabelStack_.size() && k < splitCopyStack_.size(); ++k) {
        if (forSplitLabelStack_[k].count(labelLower)) depth = k + 1;
    }
    bool anySecond = false;
    for (size_t k = 0; k < depth; ++k) {
        if (splitCopyStack_[k] == 1) { anySecond = true; break; }
    }
    if (!anySecond) return std::string();
    std::string suffix;
    for (size_t k = 0; k < depth; ++k) {
        if (splitCopyStack_[k] == 1) {
            suffix += "_d2";
        } else {
            bool deeperSecond = false;
            for (size_t m = k + 1; m < depth; ++m) {
                if (splitCopyStack_[m] == 1) { deeperSecond = true; break; }
            }
            if (deeperSecond) suffix += "_d1";
        }
    }
    return suffix;
}

void CCodeGen::visit(GoToStmt& node) {
    // Fix 086: 与 LabelStmt 的方向副本后缀配对
    // Fix 090o: 后缀仅在「目标标签定义在某个被方向拆分的 For body 内」时使用
    // (该标签会被两份副本各定义一次, goto 需与所在副本的 _dN 定义配对)。
    // 目标若在 body 外 (函数级出口标签如 QH/EH, VB6: GoTo 跳出循环到过程尾)
    // 只定义一份, 加后缀会指向不存在的 vb6_label_X_dN → C2094 (cZipArchive 事件取消出口)。
    // Fix 092b: 后缀归一到 forSplitLabelSuffix (与 LabelStmt 同一出口, 支持嵌套拆分)。
    std::string lblSuffix = forSplitLabelSuffix(Symbol::toLower(node.labelName));
    // 账 #305 §11.116 五 (第一百四十一刀): `GoTo` 跳出 With 块时, 本块自己造的载体要先退。
    // 载体变量就声明在 With 体内 —— 走到这条 `GoTo` 时它仍在作用域里 (与 Exit 那几臂同理);
    // 跳出去之后块尾那句放手永远跑不到, 不退就活到进程结束。
    // 层深表是过程入口预先扫好的 (见 collectLabelWithDepth); 查不到就不发 —— 宁少退不多退。
    auto itDepth141 = labelWithDepth_.find(Symbol::toLower(node.labelName));
    if (itDepth141 != labelWithDepth_.end()) {
        int targetDepth141 = itDepth141->second;
        int curDepth141 = (int)withObjectInfoStack_.size();
        for (int i = curDepth141 - 1; i >= targetDepth141 && i >= 0; --i) {
            if (i >= (int)withObjectVars_.size()) continue;
            const WithObjInfo& fr141 = withObjectInfoStack_[i];
            if (!fr141.ownsCarrier && fr141.carrierClass.empty()) continue;
            const std::string& tv141 = withObjectVars_[i];
            if (!fr141.carrierClass.empty()) {
                c_.emitLine("if (" + tv141 + ") vb6_cls_" + cIdent(fr141.carrierClass) + "_Release(" +
                            tv141 +
                            ");  /* 账 #305 §11.116 五: GoTo 出 With 块, 本块自己造的类实例 */");
                continue;
            }
            c_.emitLine("vb6_ReleaseObject((void**)&" + tv141 +
                        ");  /* 账 #305 §11.116 五: GoTo 出 With 块, 本块自己造的那一枚 */");
            if (fr141.ownerSlot >= 0) {
                c_.emitLine("_vb6_own[" + std::to_string(fr141.ownerSlot) +
                            "] = 0;  /* §11.119: GoTo 出块注销 */");
            }
        }
    }
    c_.emitLine("goto vb6_label_" + cIdent(node.labelName) + lblSuffix + ";");
}

void CCodeGen::visit(OnErrorStmt& node) {
    // 账 #271 + §11.229 (第二百四十七刀): Err 的清空点 = `On Error Resume Next` /
    // `On Error GoTo label` / `On Error GoTo 0` **三条都清**。
    //   ① 真机 .temp/k233p/P357: On Error Resume Next / Err.Raise 5 / On Error GoTo 0
    //      ⇒ Err.Number=0、Description=""、Source="" (A2/A3/A5 三格); Err.Clear 那格 A7=0 作对照。
    //      同族旁证: Windows 自带 VBScript (err0.vbs) 同一段也是 A2=0。
    //      (旧顶注写“GoTo 0 不清”是拿 tests/test_bstr_concat_scalar.bas 的旧针脚当真机读数;
    //       那一针已按 P357 改成 a=0。)
    //   ② ComCtlsDemo 启动那个未处理错误 380 (CoolBar.ctl:3173 ControlIsValid)
    //        On Error Resume Next: Set Container = Control.Container
    //        ControlIsValid = CBool(Err.Number = 0 And ...)
    //      要求进 ControlIsValid 时 Err 已被清 —— 它上面那一句正是 `On Error Resume Next`。
    //      不清则读到上一层 `Value.hWndUserControl` 留下的错误号 ⇒ 恒 False ⇒ 380。
    // 清空放在**最前**, 语句自身的副作用 (GoToLabel 的 setjmp 登记) 不依赖 Err;
    // GoToZero 的清空在 RTL 里 (vb6_ErrGoToZero 开头 vb6_ErrClear), 单一主人。
    // §11.249: 重设错误处理 = 不再是「handler 体内」了（否则过程出口会多清一次 Err）。
    c_.emitLine("vb6_err_in_handler = 0;  /* §11.249: On Error 重设 */");
    switch (node.errorKind) {
        case OnErrorKind::GoToLabel: {
            // On Error GoTo label
            // 生成 setjmp 保护点，错误发生时 longjmp 回来后跳转到对应标签
            // C代码:
            //   if (setjmp(vb6_error_jmp_buf) != 0) {
            //       goto vb6_label_ErrorHandler;
            //   }
            //   vb6_err_jmp_active = 1;
            c_.emitLine("vb6_ErrClear();  /* On Error: 见 visit(OnErrorStmt) 顶注 */");
            c_.emitLine("if (setjmp(vb6_local_err_jmp) != 0) {");
            c_.indent();
            // §11.245 (第二百六十三刀): 错误落进本帧的处理器 = 这一号「已被接住」。
            // 调用方的语句级守卫据此放行（真机 P405：callee 处理掉错误后调用方语句照常完成）。
            c_.emitLine("vb6_ErrMarkHandled();");
            // §11.249 (第二百六十七刀): 这一行以前写作 `if (hasResume_) vb6_err_in_handler = 0;`
            //   （没有调用者，旧意不明）。现在它是「此刻控制流在 handler 体内」的唯一标记，
            //   由三处清：`Resume*`、`On Error ...`、过程出口的 `vb6_ErrLeaveHandler()`。
            //   真机 .temp/k249p P255: 在 handler 里退出去要清 Err（D1/D2/D3 都读到 0）。
            c_.emitLine("vb6_err_in_handler = 1;");
            // 账 #305 §11.119 (第一百三十九刀): 错误落点按名册逐枚放手。
            // 启用条件已经保了「本过程一句 `Resume` 都没有」—— 那种 handler 回不到块内,
            // 所以此刻还登记着的每一枚载体都是真的死了。`vb6_ReleaseObject` 自己置空,
            // 未登记 / 已出块注销 / 已退过的槽都是 0, 天然跳过。
            if (hoistOwnActive_) {
                for (int own139 = 0; own139 < hoistOwnN_; ++own139) {
                    // 账 #305 §11.119 四.4 (第一百四十二刀): 工程类那一档的槽里存的是
                    // `vb6_cls_X` 实例, 不能用 `vb6_ReleaseObject` (那是 COM 槽的放法) ——
                    // 登记时把类自己的 `vb6_cls_X_Release` 地址也存进 `_vb6_ownRel[k]`,
                    // 落点按它放手。别的一档该槽是 0, 照旧走 `vb6_ReleaseObject`。
                    const std::string k = std::to_string(own139);
                    c_.emitLine("if (_vb6_own[" + k + "]) { if (_vb6_ownRel[" + k +
                                "]) { _vb6_ownRel[" + k + "](*_vb6_own[" + k +
                                "]); *_vb6_own[" + k + "] = 0; } else vb6_ReleaseObject(_vb6_own[" + k +
                                "]); }  /* 账 #305 §11.119: 落点放手 (handler 无 Resume) */");
                }
            }
            c_.emitLine("goto vb6_label_" + cIdent(node.labelName) + ";");
            c_.dedent();
            c_.emitLine("}");
            c_.emitLine("vb6_error_jmp_ptr = &vb6_local_err_jmp;");
            c_.emitLine("vb6_err_jmp_active = 1;");
            c_.emitLine("vb6_error_jmp_set = 1;");
            c_.emitLine("vb6_err_resume_next = 0;");  // P14.1.2: 清除Resume Next模式
            // b731 (第三十刀): 装完落点**打戳** —— 记下「当刻台账深度」, 那一跳的弹栈
            //   按这个深度走 (pop-to-depth), 不再靠「值匹配连续段」那种巧合
            //   (b729 §三 / b730 §五 的定调)。漏了这一发 ⇒ 那枚落点的深度戳是旧的。
            c_.emitLine("vb6_err_landing_stamp();  /* b731: 落点台账深度戳 */");
            // P14.1.2: 标记进入受保护区块
            if (hasResume_) {
                inProtectedBlock_ = true;
                currentErrorHandlerLabel_ = node.labelName;
                // resumePointCounter_不重置: 避免标签重定义
            }
            // 需要setjmp头文件
            needSetjmp_ = true;
            break;
        }
        case OnErrorKind::ResumeNext: {
            // On Error Resume Next
            c_.emitLine("vb6_ErrClear();  /* On Error: 见 visit(OnErrorStmt) 顶注 */");
            // 第一百九十三刀 (§11.176): Resume Next 帧要装**真捕获点**。
            //   改前只置 `vb6_err_resume_next = 1`，RTL 的 vb6_ErrRaise 就地返回 ⇒ 被调方
            //   接着往下跑，真机 A5 里 `Call PEscape` 之后 `hits` 应当是**不动**的，本仓却跑到
            //   100（100 \ 0 报 11 之后 `hits = hits + 100` 照样执行）。装上 setjmp 后，任何
            //   木深处的 raise 直接 longjmp 回本帧，dispatch 落到「出错语句的下一条」。
            // 只有帧真装好的入口（标准过程）才发这一套，其余入口退回旧行为（见 errFrameReady_ 注）。
            if (errFrameReady_) {
                c_.emitLine("vb6_error_jmp_ptr = &vb6_local_err_jmp;");
                c_.emitLine("vb6_error_jmp_set = 1;");
                c_.emitLine("vb6_err_jmp_active = 1;");
                c_.emitLine("vb6_err_resume_next = 1;");
                // b731 (第三十刀): 装完落点**打戳** (与 GoTo 标签那一处同口径)。
                c_.emitLine("vb6_err_landing_stamp();  /* b731: 落点台账深度戳 */");
                c_.emitLine("if (setjmp(vb6_local_err_jmp) != 0) {");
                c_.indent();
                // §11.245: 同上 —— 这一号被本帧的 Resume Next 接住了，调用方语句不该被中止。
                c_.emitLine("vb6_ErrMarkHandled();");
                // 真机读数：隐式 Resume Next **不清 Err**（G1 之后 err 仍为 11；G2 是 0 因为被调方
                // 自己调了 Err.Clear）。VB6 只在**显式** Resume/Resume Next/On Error 语句上清。
                c_.emitLine("vb6_err_dispatch = vb6_err_resume_next_point;");
                c_.emitLine("goto vb6_err_dispatch_switch;");
                c_.dedent();
                c_.emitLine("}");
                // 让每条语句都发 resume 点（第一百三十八刀的判据是 inProtectedBlock_）
                inProtectedBlock_ = true;
                needSetjmp_ = true;
            } else {
                c_.emitLine("vb6_err_resume_next = 1;");
            }
            break;
        }
        case OnErrorKind::GoToZero:
            // On Error GoTo 0: 只关本过程的处理器。账 #611: 以前这里直接清
            // `vb6_err_jmp_active / vb6_error_jmp_set` 两个全局, 把**调用方**的
            // setjmp 帧也作废了 —— JSonFast.cls Parse 里 `On Error GoTo 0` 之后
            // Strict 模式抛 5011, 调用方 TryParseStrict 的 ParseError 接不住,
            // vb6_ErrRaise 走 "Unhandled error" → ExitProcess (第 5 按钮一点就死)。
            // 交给 RTL 把栈顶那一帧 (调用方状态) 还回去, 函数出口照旧 Restore。
            // §11.229 (第二百四十七刀): 这个语句**也清 Err**。真机 P357:
            //   `On Error Resume Next` / `Err.Raise 5` / `On Error GoTo 0` ⇒ Err 全零。
            //   清空放在 RTL `vb6_ErrGoToZero` 开头, 与帧恢复同一主人, 发码站不再另发一句。
            c_.emitLine("vb6_ErrGoToZero();  /* On Error GoTo 0: 恢复到调用方帧 + 清 Err, 见账 #611 / §11.229 */");
            break;
        case OnErrorKind::GoToMinus1:
            // §11.249 (第二百六十七刀): `On Error GoTo -1`
            //   真机 .temp/k249p P252..P254: 清 Err + **结束当前异常态**（之后 Resume 报 20），
            //   但 `On Error` 的设置一概不动 —— B1 格结束后再 raise 依旧进同一个 handler，
            //   B3 格 `Resume Next` 仍武装。所以这里不碰 setjmp 帧、不弹栈、不清 resume_next。
            c_.emitLine("vb6_ErrGoToMinus1();  /* On Error GoTo -1: 清 Err + 结当前异常态, 见 §11.249 */");
            break;
    }
}



// P14.1.2: Resume语句 -- 在错误处理器中恢复执行
// §11.249 (第二百六十七刀): 三档共同的门口 —— **没有未结异常时 `Resume` 报 20**
// （真机 P253 B5：连 handler 都没进过也报 20；P253 B2/B6：`GoTo -1` 之后同样 20）。
// 20 走普通 raise 路（vb6_RaiseError），所以它照样按当前设置分派：
//   · GoTo 标签的 handler 接住（B6 的第二次进入 err=20）；
//   · Resume Next 下被呑、语句结束继续往下跑、Err 留 20（C2）；
//   · 没处理器才是未处理 20。
// 合法那一支先把 active 清掉（Resume 用过即结），再走原来的 dispatch。
// §11.271 (第二百八十九刀): 门口从 `vb6_err_active` 改成 **`vb6_err_in_handler`**。
//   真机 P312 N23: `x = CLng("abc"): Resume Next` —— 错误被 Resume Next 吃掉之后
//   `vb6_err_active` 仍是 1（它记的是「出过错」，不记「控制流在 handler 里」），旧门因此放行；
//   而真机报 20/[工程名]/"Resume without error"。GoTo 标签的落点会置 in_handler=1（cgen_jumps:117），
//   Resume Next 的落点不置 —— 两形刚好用 in_handler 分开。
void CCodeGen::emitResumeNoErrorGate249() {
    c_.emitLine("if (!vb6_err_in_handler) { vb6_ErrRaise(20, NULL, vb6_ErrDefaultDescription(20)); } else {");
    c_.indent();
    c_.emitLine("vb6_err_active = 0;");
    c_.emitLine("vb6_err_in_handler = 0;  /* §11.249: Resume 用过即离开 handler 态 */");
}

void CCodeGen::visit(ResumeStmt& node) {
    switch (node.resumeKind) {
        case ResumeKind::ResumeHere:
            emitResumeNoErrorGate249();
            c_.emitLine("vb6_err_dispatch = vb6_err_resume_point;");
            c_.emitLine("vb6_ErrClear();");
            c_.emitLine("goto vb6_err_dispatch_switch;");
            c_.dedent();
            c_.emitLine("}");
            break;
        case ResumeKind::ResumeNext:
            emitResumeNoErrorGate249();
            c_.emitLine("vb6_err_dispatch = vb6_err_resume_next_point;");
            c_.emitLine("vb6_ErrClear();");
            c_.emitLine("goto vb6_err_dispatch_switch;");
            c_.dedent();
            c_.emitLine("}");
            break;
        case ResumeKind::ResumeLabel:
            emitResumeNoErrorGate249();
            c_.emitLine("vb6_ErrClear();");
            c_.emitLine("goto vb6_label_" + cIdent(node.labelName) + ";");
            c_.dedent();
            c_.emitLine("}");
            break;
    }
}

// P14.1.3: Error语句 -- 触发运行时错误
void CCodeGen::visit(ErrorStmt& node) {
    emitExpr(*node.errorNumber);
    std::string errNum = std::move(lastExpr_);
    // §11.271 (第二百八十九刀): `Error n` 是**语句**，与 `Error(n)` 函数两道号门。真机 P313：
    //   `Error 5.6` ⇒ 6、`Error 5.4` ⇒ 5（CLng 银行家取整）；`Error 0` / `Error -1` / `Error 65536`
    //   一律改报 5；`Error 3` / `Error 3000` 照号报且描述走默认表。旧的 `vb6_RaiseError(n, NULL)`
    //   既不做取整（5.6 截成 5）也不管号门，描述还留空 ⇒ 三格全错。
    // §11.273 (第二百九十一刀): 实参是**文本**或**Variant** 时不再裸强转 double —— 真机 P318/P318B
    //   读数：文本走严格数值解析（“5”→5、“1e3”→1000、“1,000”→1000、“&H10”→16，
    //   “5abc”/“$5”/“5%”/空串/全空格 ⇒ 13），Variant(Null) ⇒ 94、Empty/True ⇒ 0/-1 ⇒ 5。
    //   旧发码在 C 侧是 `(double)(BSTR)` / `(double)(vb6_VARIANT)` ⇒ C2440，整个工程编不过。
    const Vb6Type argType271 = node.errorNumber ? inferExprType(*node.errorNumber) : Vb6Type::Unknown;
    // §11.274 (第二百九十二刀): `Error <对象>` 单独一档 —— 真机 P319/P319B/P321：活对象 ⇒ 450、
    // Nothing ⇒ 91。**必须先于下面的 Variant 支判**：`Dim o As Object` 的局部在 inferExprType
    // 里落到符号表回退（局部不在表里）⇒ 答 Variant，可 C 侧 o 是 void* ⇒
    // `vb6_ErrorStmtVar(o)` 直接 C2440（K319 实测）。
    bool argIsObj274 = false;
    if (node.errorNumber && node.errorNumber->kind == ASTNodeKind::IdentifierExpr) {
        const std::string low274 =
            Symbol::toLower(static_cast<IdentifierExpr&>(*node.errorNumber).name);
        // knownObjectVars_ 跨过程不清空（模块级/Object 局部需持久），所以真正声明成 Variant
        // 的同名变量要由 knownVariantVars_ 先否掉 —— 口径同 cgen_control.cpp 那处。
        argIsObj274 = !knownVariantVars_.count(low274)
                      && (knownObjectVars_.count(low274) || knownTypedComVars_.count(low274)
                          || knownClassVars_.count(low274));
    }
    if (argType271 == Vb6Type::String) {
        c_.emitLine("vb6_ErrorStmtStr(" + errNum + ");");
    } else if (argIsObj274) {
        c_.emitLine("vb6_ErrorStmtObj((void*)(" + errNum + "));");
    } else if (argType271 == Vb6Type::Variant) {
        c_.emitLine("vb6_ErrorStmtVar(" + errNum + ");");
    } else {
        c_.emitLine("vb6_ErrorStmt((double)(" + errNum + "));");
    }
}
void CCodeGen::visit(ExitStmt& node) {
    // 账 #305 §11.116 (第一百三十四刀): 从 `With New …` 体内 `Exit` 出去时，先把这块自己造的
    // 那枚载体放手（§11.115 留在册的那一格）。
    // 载体声明就在 With 体内那一层 ⇒ 走到这条 Exit 时它仍然在作用域里；而且`goto`
    // 一出块就没人再问它 —— 不在这里退，它就活到进程结束。
    // 只认信息栈上盖过印的那几帧（借用型 / 窗体默认实例 / 工程类 New 一概不发）；
    // 内层先退（栈顶往下）。`vb6_ReleaseObject` 自己置空 ⇒ 与块尾那一发不会二次退。
    auto emitWithCarrierReleaseOnExit134 = [&]() {
        for (int i = (int)withObjectInfoStack_.size() - 1; i >= 0; --i) {
            const WithObjInfo& fr134 = withObjectInfoStack_[i];
            if (!fr134.ownsCarrier && fr134.carrierClass.empty()) continue;
            if (i >= (int)withObjectVars_.size()) continue;
            const std::string& tv134 = withObjectVars_[i];
            if (!fr134.carrierClass.empty()) {
                // §11.117 (第一百三十五刀): `With New <工程类>` 的载体归类自己的 _Release。
                c_.emitLine("if (" + tv134 + ") vb6_cls_" + cIdent(fr134.carrierClass) + "_Release(" +
                            tv134 +
                            ");  /* 账 #305 §11.117: Exit 出 With 块，本块自己造的类实例 */");
                continue;
            }
            c_.emitLine("vb6_ReleaseObject((void**)&" + tv134 +
                        ");  /* 账 #305 §11.116: Exit 出 With 块，本块自己造的那一枚 */");
            // §11.119: 退完一枚就把名册槽位清 0 (见 cgen_with 块尾那一发)。
            if (fr134.ownerSlot >= 0) {
                c_.emitLine("_vb6_own[" + std::to_string(fr134.ownerSlot) +
                            "] = 0;  /* §11.119: Exit 出块注销 */");
            }
        }
    };
    switch (node.exitKind) {
        case ExitKind::Do:
        case ExitKind::For:
        case ExitKind::While: {
            // P14.3.2: 从循环栈查找匹配的跳出标签
            // 第三百七十六刀: While 现在自成一档（不再冒充 Do），所以外层 Do 里的
            // `Exit Do` 找得到真正的 Do；反之，若栈里根本没有同档帧（真机在无 Do 的
            // While 里写 Exit Do 是编译错，我们不拒），就退回**最内层任何一环**，
            // 与旧行为一致，不让这类语料从“能跑”变成“没反应”。
            std::string targetLabel;
            for (int i = (int)loopStack_.size() - 1; i >= 0; --i) {
                if (loopStack_[i].kind == node.exitKind) {
                    targetLabel = loopStack_[i].exitLabel;
                    break;
                }
            }
            if (targetLabel.empty() && !loopStack_.empty()) {
                targetLabel = loopStack_.back().exitLabel;  /* 第三百七十六刀: 退最内层 */
            }
            if (!targetLabel.empty()) {
                c_.emitLine("goto " + targetLabel + ";");
            } else {
                c_.emitLine("break;  /* fallback: no matching loop in stack */");
            }
            break;
        }
        case ExitKind::Sub:
            // Fix <vbeclipse>: 不能发裸 `return;` —— 那会越过过程尾部的
            // vb6_RestoreErrState()/ivref Release (错误处理状态泄漏 → 之后
            // vb6_ErrRaise 的 longjmp 打进已失效栈帧 → 野读崩)。统一走过程出口标签。
            emitWithCarrierReleaseOnExit134();
            c_.emitLine("goto vb6_proc_exit;");
            procExitLabelUsed_ = true;
            break;
        case ExitKind::Function:
            emitWithCarrierReleaseOnExit134();
            c_.emitLine("goto vb6_proc_exit;");
            procExitLabelUsed_ = true;
            break;
        case ExitKind::Property:
            // Fix 181: Property Get 有返回值, 出口处装回 vb6_ret_<name>;
            // Property Let/Set 无返回值。两者都在统一出口发 return (见 decl_proc/func/prop 尾部)。
            emitWithCarrierReleaseOnExit134();
            c_.emitLine("goto vb6_proc_exit;");
            procExitLabelUsed_ = true;
            break;
    }
}

void CCodeGen::visit(LabelStmt& node) {
    // Fix 086: For循环方向拆分会发射两份循环体, 第二份的标签加 _d2 后缀,
    // 与对应的 goto 配对, 避免同一函数内标签重定义 (C2045).
    // Fix 092b: 嵌套拆分的副本路径由 forSplitLabelSuffix 统一编码。
    std::string lblSuffix = forSplitLabelSuffix(Symbol::toLower(node.labelName));
    c_.emitLine("vb6_label_" + cIdent(node.labelName) + lblSuffix + ":;");
    // P14.1.2: 如果这是错误处理器标签，结束受保护区块
    if (inProtectedBlock_ && !currentErrorHandlerLabel_.empty() &&
        Symbol::toLower(node.labelName) == Symbol::toLower(currentErrorHandlerLabel_)) {
        inProtectedBlock_ = false;
    }
}

void CCodeGen::visit(GoSubStmt& node) {
    hasGoSub_ = true;
    // GoSub label: 压入返回地址 → goto label
    int retId = gosubReturnCounter_++;
    c_.emitLine("if (vb6_gosub_sp >= 32) { /* P17.4: GoSub stack overflow */ goto vb6_proc_exit; }");
    procExitLabelUsed_ = true;
c_.emitLine("vb6_gosub_stack[vb6_gosub_sp++] = " + std::to_string(retId) + ";");
    c_.emitLine("goto vb6_label_" + cIdent(node.labelName) + ";");
    c_.emitLine("vb6_gosub_ret_" + std::to_string(retId) + ":;");
}

void CCodeGen::visit(OnGoSubStmt& node) {
    hasGoSub_ = true;
    // P17.4: On x GoSub label1, label2, ... - computed GoSub
    int retId = gosubReturnCounter_++;
    // Stack overflow guard
    c_.emitLine("if (vb6_gosub_sp >= 32) { /* P17.4: GoSub stack overflow */ goto vb6_proc_exit; }");
    procExitLabelUsed_ = true;
    // Push return address
    c_.emitLine("vb6_gosub_stack[vb6_gosub_sp++] = " + std::to_string(retId) + ";");
    // Evaluate index and dispatch to selected label
    emitExpr(*node.index);
    std::string idxVar = std::move(lastExpr_);
    // b960: 无 Option Explicit 的隐式索引变量是 Variant 槽；直接赋给 int 会 C2440。
    if (isVariantSlot(idxVar, node.index.get())) idxVar = "vb6_VariantToLong(" + idxVar + ")";
    c_.emitLine("{");
    c_.indent();
    c_.emitLine("int _gosub_idx = " + idxVar + ";");
    c_.emitLine("if (_gosub_idx >= 1 && _gosub_idx <= " + std::to_string(node.labels.size()) + ") {");
    c_.indent();
    c_.emitLine("switch(_gosub_idx) {");
    c_.indent();
    for (size_t k = 0; k < node.labels.size(); k++) {
        c_.emitLine("case " + std::to_string(k + 1) + ": goto vb6_label_" + cIdent(node.labels[k]) + ";");
    }
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
    // Return landing point (after On...GoSub)
    c_.emitLine("vb6_gosub_ret_" + std::to_string(retId) + ":;");
}

void CCodeGen::visit(OnGoToStmt& node) {
    // P18-A: On x GoTo label1, label2, ... - computed goto
    emitExpr(*node.index);
    std::string idxVar = std::move(lastExpr_);
    if (isVariantSlot(idxVar, node.index.get())) idxVar = "vb6_VariantToLong(" + idxVar + ")";
    c_.emitLine("{");
    c_.indent();
    c_.emitLine("int _goto_idx = " + idxVar + ";");
    c_.emitLine("if (_goto_idx >= 1 && _goto_idx <= " + std::to_string(node.labels.size()) + ") {");
    c_.indent();
    c_.emitLine("switch(_goto_idx) {");
    c_.indent();
    for (size_t k = 0; k < node.labels.size(); k++) {
        c_.emitLine("case " + std::to_string(k + 1) + ": goto vb6_label_" + cIdent(node.labels[k]) + ";");
    }
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();
    c_.emitLine("}");
}


} // namespace vb6c3
