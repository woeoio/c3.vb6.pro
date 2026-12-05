#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_loop.cpp: Do/While 循环语句生成 ---

void CCodeGen::visit(DoLoopStmt& node) {
    // P14.3.2: 嵌套循环栈
    std::string exitLabel = "vb6_loop_exit_" + std::to_string(labelCounter_++);
    loopStack_.push_back({ExitKind::Do, exitLabel});

    switch (node.loopKind) {
        case DoLoopKind::DoWhileLoop:
            // Fix <c3-menu3d> 2026-10-07: 预测型 Do While 的条件**必须每轮重发**。
            // 旧法 emitExpr 把条件操作数的物化语句 (如 `_vcmp_N = vb6_VariantFromValue(x)`)
            // 发在 while 之前 —— C 的 while 只重测 `vb6_VarCmpLongEq(&_vcmp_N, 0)` 这个
            // 调用, 物化语句一轮都不再跑 ⇒ 循环条件永远盯着**进循环前的快照**。
            // 3DMenu 的 `Do While Remote.KeyPress = 0: DoEvents: Loop` 就此永锁
            // (实测: 菜单落定后任何按键都无响应)。改为「条件标签 + 回跳」, 让条件
            // 全部语句每轮重执行。后测型 (Do...Loop While) 的物化本就落在 do 块内,
            // 一直是每轮重跑, 不动。
            if (node.condition) {
                std::string condLabel = "vb6_loop_cond_" + std::to_string(labelCounter_++);
                c_.emitLine(condLabel + ":;");
                emitExpr(*node.condition);
                if (isComMarker_) resolveComValue("Int");
                // 账 #305 第二百四十四刀: 条件那一族同问一位主人 (Do While 恒真 = 死循环)
                lastExpr_ = conditionTruthExpr(lastExpr_, node.condition.get());
                // 第一百零一刀 (§11.79): 条件报 438 ⇒ 按真（真机 H5: 进循环一次）
                lastExpr_ = guardCondLateRead(lastExpr_, node.condition.get());
                c_.emitLine("if (!(" + lastExpr_ + ")) goto " + exitLabel + ";");
                c_.indent();
                emitStmtList(node.body);
                c_.dedent();
                c_.emitLine("goto " + condLabel + ";");
            } else {
                c_.emitLine("while (1) {");
                c_.indent();
                emitStmtList(node.body);
                c_.dedent();
                c_.emitLine("}");
            }
            break;

        case DoLoopKind::DoUntilLoop:
            if (node.condition) {
                std::string condLabel = "vb6_loop_cond_" + std::to_string(labelCounter_++);
                c_.emitLine(condLabel + ":;");
                emitExpr(*node.condition);
                // 第一百零四刀 (§11.82): 裸成员条件 (`Do Until o.SomeProp`)
                // 与 Do While / If 同一收口 —— 不收 COM 标记的话，取值语句会悬到
                // 体首那条语句上，把 `n = 1` 改写成 `o.SomeProp = 1`（静默改语义）。
                if (isComMarker_) resolveComValue("Int");
                // 账 #305 第二百四十四刀: Do Until 恒真 = 一次都不跑
                lastExpr_ = conditionTruthExpr(lastExpr_, node.condition.get());
                // 第一百零三刀 (§11.81): 条件报 438 ⇒ 从 Do 那行的下一条继续 = **进循环体**
                // （真机 J1/J3/J9 全 = 4 轮，撞防死循环闸）。等价于条件按假。
                lastExpr_ = guardCondLateReadNoErr(lastExpr_, node.condition.get());
                c_.emitLine("if (" + lastExpr_ + ") goto " + exitLabel + ";");
                c_.indent();
                emitStmtList(node.body);
                c_.dedent();
                c_.emitLine("goto " + condLabel + ";");
            } else {
                c_.emitLine("while (1) {");
                c_.indent();
                emitStmtList(node.body);
                c_.dedent();
                c_.emitLine("}");
            }
            break;

        case DoLoopKind::DoLoopWhile:
            c_.emitLine("do {");
            c_.indent();
            emitStmtList(node.body);
            c_.dedent();
            if (node.condition) {
                // 账 §56: 后测条件的**物化语句**（`vb6_VARIANT _vcmp_N = ...;`）由
                // emitExpr 直接落在这里 —— 位置在 `}` **之前**，但 C 的
                // `} while (expr)` 那颗 expr 已经出了 do 体块作用域 ⇒ 声明的
                // `_vcmp_N` 在条件里看不见（整编实测 pdPSDLayer.c 与 pdPSD.c
                // 各一族 C2065，全是 `Loop While 数组元素 > 标量` 这一形）。
                // 有物化时改成「条件进体内 + `} while (1);`」：`if (!(cond)) break;`
                // 仍每轮重测（break 出的是本 do），语义不变；没有物化时逐字节不变。
                const size_t mark = c_.size();
                emitExpr(*node.condition);
                // 第一百零四刀 (§11.82): 裸成员条件收口 (同 Do Until 那注)
                if (isComMarker_) resolveComValue("Int");
                // 账 #305 第二百四十四刀: Loop While 恒真 = 出不去
                lastExpr_ = conditionTruthExpr(lastExpr_, node.condition.get());
                // 第一百零三刀 (§11.81): 条件报 438 ⇒ 从 Loop 那行的下一条继续 = **出循环**
                // （真机 J6 = 1 轮）。等价于条件按假。
                // 注意: 守卫的序号声明必须算进「物化」判定 —— 否则它会落在 do 体内，
                // 而 `} while (…)` 在体外 (C2065)。
                lastExpr_ = guardCondLateReadNoErr(lastExpr_, node.condition.get());
                const bool materialized = (c_.size() != mark) || c_.hasPending();
                if (materialized) {
                    c_.emitLine("if (!(" + lastExpr_ + ")) break;");
                    c_.emitLine("} while (1);");
                } else {
                    c_.emitLine("} while (" + lastExpr_ + ");");
                }
            } else {
                c_.emitLine("} while (1);");
            }
            break;

        case DoLoopKind::DoLoopUntil:
            c_.emitLine("do {");
            c_.indent();
            emitStmtList(node.body);
            c_.dedent();
            if (node.condition) {
                // 同上（Loop Until = 条件为真就出循环）。
                const size_t mark = c_.size();
                emitExpr(*node.condition);
                // 第一百零四刀 (§11.82): 裸成员条件收口 (同 Do Until 那注)
                if (isComMarker_) resolveComValue("Int");
                // 账 #305 第二百四十四刀: Loop Until 恒真 = 只跑一轮
                lastExpr_ = conditionTruthExpr(lastExpr_, node.condition.get());
                // 第一百零三刀 (§11.81): 报 438 ⇒ 出循环（真机 J2/J4/J10 = 1 轮）。
                // 「出循环」那一头要求循环条件为假，所以这一站用报错按**真**的那一枚。
                // 同 DoLoopWhile: 序号声明算进物化判定，以免落在 do 体内。
                lastExpr_ = guardCondLateRead(lastExpr_, node.condition.get());
                const bool materialized = (c_.size() != mark) || c_.hasPending();
                if (materialized) {
                    c_.emitLine("if (" + lastExpr_ + ") break;");
                    c_.emitLine("} while (1);");
                } else {
                    c_.emitLine("} while (!(" + lastExpr_ + "));");
                }
            } else {
                c_.emitLine("} while (1);");
            }
            break;

        case DoLoopKind::DoLoop:
            c_.emitLine("do {");
            c_.indent();
            emitStmtList(node.body);
            c_.dedent();
            c_.emitLine("} while (1);");
            break;
    }
    c_.emitLine(exitLabel + ":;  /* Exit Do target */");

    loopStack_.pop_back();
}

void CCodeGen::visit(WhileWendStmt& node) {
    // P14.3.2: 嵌套循环栈
    // 第三百七十六刀: 这里是 **While 自己的档**，不再是 ExitKind::Do。
    // 旧法把 While...Wend 当成 Do 压栈 ⇒ 外层 Do 里再套一个 While 时，“Exit Do”
    // 从栈顶往下找到的第一枚 Do 就是这层 While，于是它只跳出 While 而继续“Loop”：
    // VBFlexGrid 的 DoDragRowCol（Do → While PeekMessage ... Exit Do ... Wend → Loop）
    // 就此永转，Alt 拖动后捕获丢失也出不来，主窗口没了进程却卡在里层循环。
    // 真机（.temp/probe_exitdo）：Do 里套 While，`Exit Do` 跳的是**外层 Do**。
    std::string exitLabel = "vb6_loop_exit_" + std::to_string(labelCounter_++);
    loopStack_.push_back({ExitKind::While, exitLabel});

    // 同 DoWhileLoop 的 Fix <c3-menu3d>: While...Wend 条件每轮重发
    // (条件物化语句不许只跑一次)。
    std::string condLabel = "vb6_loop_cond_" + std::to_string(labelCounter_++);
    c_.emitLine(condLabel + ":;");
    emitExpr(*node.condition);
    // 第一百零四刀 (§11.82): 裸成员条件收口 (同 Do Until 那注)
    if (isComMarker_) resolveComValue("Int");
    // 账 #305 第二百四十四刀: While...Wend 与 Do While 同问 (第七站)
    lastExpr_ = conditionTruthExpr(lastExpr_, node.condition.get());
    // 第一百零一刀 (§11.79): While...Wend 与 Do While 同一站
    lastExpr_ = guardCondLateRead(lastExpr_, node.condition.get());
    c_.emitLine("if (!(" + lastExpr_ + ")) goto " + exitLabel + ";");
    c_.indent();
    emitStmtList(node.body);
    c_.dedent();
    c_.emitLine("goto " + condLabel + ";");
    c_.emitLine(exitLabel + ":;  /* Exit Do target */");

    loopStack_.pop_back();
}

} // namespace vb6c3
