// vb6c3 - Pratt 表达式解析器 — 后缀表达式 + Case 值解析
// 由 src/parser/parser_expr.cpp 拆出（2026-09-17），纯搬移、零行为改动。

#include "parser/parser.hpp"
#include "common/canvas_drawing.hpp"  // 账 #232③: 哪条动词带尾巴、尾巴什么形状，只问这张表
#include <algorithm>
#include <cctype>

namespace vb6c3 {

// ============================================================
// 画布尾巴的两问 (账 #232③/④) —— 本文件的**唯一**主人
// ============================================================

// 一问: 这个 callee 的名字该收什么形状的尾巴。**本文件问那张表的唯一一处**
// (check_form_draw_state.ps1 的 S10 钉"恰好一次")。名单与形状都住在
// src/common/canvas_drawing.hpp, 这里不许再抄一份动词名单。
// 一问: 这个 callee 的名字该收什么形状的尾巴。**本文件问那张表的唯一一处**
// (check_form_draw_state.ps1 的 S10 钉"恰好一次")。名单与形状都住在
// src/common/canvas_drawing.hpp, 这里不许再抄一份动词名单。
static std::string canvasVerbNameOf(const ExprPtr& callee) {
    if (!callee) return std::string();
    // 归一用表自己那一份 (canvasVerbLower, ASCII 小写，与 Parser::toLower 同结果)
    // —— 动词名的"算不算这个名字"与表住在同一条线上。
    if (callee->kind == ASTNodeKind::MemberAccessExpr) {
        return canvasVerbLower(static_cast<MemberAccessExpr&>(*callee).memberName);
    }
    if (callee->kind == ASTNodeKind::IdentifierExpr) {
        return canvasVerbLower(static_cast<IdentifierExpr&>(*callee).name);
    }
    return std::string();
}

static CanvasTailKind canvasTailKindOfCallee(const ExprPtr& callee) {
    return canvasVerbTailKind(canvasVerbNameOf(callee));
}

// 二问: 这一档的尾巴是不是**两坐标**那一形 (`-(x, y)[, color][, style]`)。
// 两个站点共用这**一位**主人 —— 吸收点 (absorbCanvasLineTail) 与 `case TokenKind::Minus`
// 的分发点。两处各问一次是语法位置的必然 (要不要消费 token 只能在动手之前决定),
// 但"哪一档是这一形"只有一个答案。
static bool isTwoPointCanvasVerb(const ExprPtr& callee) {
    return canvasTailKindOfCallee(callee) == CANVAS_TAIL_TWO_POINT;
}

// 三问（账 #232⑥）: 这一档动词的语法里有没有 `[Step]` 前缀 —— **本文件问那张表的唯一一处**。
// 名单与「哪一档的 RTL 有 step 位」都住在 canvas_drawing.hpp 那一行答案里。
static bool canvasVerbAcceptsStep(const ExprPtr& callee) {
    return canvasVerbHasStep(canvasVerbNameOf(callee));
}

// ============================================================
// 后缀表达式: .member, (args), !dict
// ============================================================

ExprPtr Parser::parsePostfix(ExprPtr expr) {
    // 账 #232⑥: 动词与它那枚 `(` 之间若隔着一个 `[Step]`，那一格先把它吃掉，再让下一轮
    // 的左括号分支照常建调用 —— 两步共用同一枚 pendingStep，所以「相对坐标」这件事在 AST 上
    // 只有一处可读（`IndexOrCallExpr::canvasStep1`）。
    bool pendingStep = false;
    while (true) {
        switch (cur_.kind) {
    case TokenKind::Dot: {
        auto loc = currentLoc();
        // P17.1: In With context, Debug.Print .Member should parse .Member
        // as WithMemberExpr argument, not chain MemberAccessExpr
        if (withDepth_ > 0 && expr->kind == ASTNodeKind::MemberAccessExpr) {
            auto& ma = static_cast<MemberAccessExpr&>(*expr);
            if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& obj = static_cast<IdentifierExpr&>(*ma.object);
                std::string objL = toLower(obj.name);
                std::string memL = toLower(ma.memberName);
                if (objL == "debug" && (memL == "print" || memL == "assert")) {
                    return expr;  // stop postfix, let arg parser handle .Member
                }
            }
        }
        // Fix 043c: In With context, ".Member1 .Member2" (space before 2nd dot)
        // is a sub call: .Member1(.Member2), NOT member access .Member1.Member2.
        // Detect space by comparing prevTok_ end column with cur_ start column.
        if (withDepth_ > 0 && expr->kind == ASTNodeKind::WithMemberExpr &&
            prevTok_.line == cur_.line &&
            prevTok_.column + prevTok_.length < cur_.column) {
            return expr;  // space detected — let caller parse .Member2 as argument
        }
        // Fix 077: In With context, "SubName .Field" (space before dot) is a bare
        // sub call where .Field is a With-block member access used as argument,
        // NOT a member access SubName.Field.  E.g.:
        //   pvAppendBitsToBuffer .Mode, 4, baQrCode, lBitLen
        // Without this, parser creates MemberAccessExpr(pvAppendBitsToBuffer, Mode)
        // instead of IdentifierExpr(pvAppendBitsToBuffer) + WithMemberExpr(.Mode).
        if (withDepth_ > 0 && expr->kind == ASTNodeKind::IdentifierExpr &&
            prevTok_.line == cur_.line &&
            prevTok_.column + prevTok_.length < cur_.column) {
            return expr;  // space detected — .XXX is a With-member argument, not member access
        }
        // Fix 099: 同 Fix 077, 扩展到无括号方法调用形态 "obj.Method .Field" —
        // obj.Method 后空格跟 .Field 时, .Field 是该调用的 With 块实参
        // (VB6 sub 风格调用: 实参不带括号, 以空格分隔), 而非成员链
        // obj.Method.Rs. 否则 "Users.Decode .Rs" 被解析成
        // MemberAccessExpr(MemberAccessExpr(U,Decode),Rs) → cgen 生成
        // ComCall(ComGetObjectProp(U,L"Decode"), L"Rs", ...) — .Rs 变成
        // 对 Decode 结果的链式 COM 调用且实参丢失 → C2198+C2039
        // (Demo.bas Db2: Users.Decode .Rs, VB6 实际语义 = Users.Decode(.Rs)).
        if (withDepth_ > 0 && expr->kind == ASTNodeKind::MemberAccessExpr &&
            prevTok_.line == cur_.line &&
            prevTok_.column + prevTok_.length < cur_.column) {
            return expr;  // space detected — .Field is a With-member argument to the obj.Method call
        }
        advance(); // consume '.'
        // VB6 允许关键字作为成员名: obj.Type, obj.Loop, etc.
        // expectName 只接受 Identifier 和软关键字, 这里扩展为接受所有带文本的 token
        std::string memberName;
        if (canBeName(cur_.kind)) {
            memberName = advance().text;
        } else if (!cur_.text.empty() && cur_.kind != TokenKind::EndOfFile &&
                   cur_.kind != TokenKind::NewLine && cur_.kind != TokenKind::Colon &&
                   cur_.kind != TokenKind::LeftParen && cur_.kind != TokenKind::RightParen &&
                   cur_.kind != TokenKind::Comma) {
            // 硬关键字也可作为成员名 (如 Type, Loop, Next 等)
            memberName = advance().text;
        } else {
            diag_.error(DiagnosticID::ParseExpectedToken, currentLoc(),
                std::string("expected member name after '.' (got ") +
                Token::kindToString(cur_.kind) + ")");
            memberName = "?";
        }
        expr = std::make_unique<MemberAccessExpr>(
            loc, std::move(expr), memberName);
        // 账 b742: 值上下文里读 canvas verb (`obj.Scale` / `Me.Scale`) —— 真 VB6 里 `Scale` 是
        //   方法/保留字, 不能当值读 (§十一 / b742 探针: `v = Me.Scale`/`+1`/`Debug.Print Me.Scale`
        //   全编译期错误)。只在值位报红 (inValueContext_>0); 语句调用根与 `Call` 位都不经
        //   parseValueExpression ⇒ inValueContext_==0 ⇒ b737 已对齐的三种合法形不误伤。
        //   名单仍只问那张表 (canvasVerbRejectsCommaArgs, 单一主人); 不在 parser 里写死动词名。
        if (inValueContext_ > 0 && canvasVerbRejectsCommaArgs(canvasVerbLower(memberName))) {
            diag_.error(DiagnosticID::ParseExpectedToken, loc,
                "'" + memberName + "' is a VB6 method that cannot be used as a value (real VB6 "
                "6.00.9782: 'Me." + memberName + "' in an expression => required argument / syntax "
                "error; use the statement form 'Me." + memberName + " (x1, y1)-(x2, y2)')");
        }
        break;
    }

            case TokenKind::LeftParen: {
                // 账 (prjNewAniGif ppGIFpreview): `.Move (a) \ 2 + b, c, d` —— 语句级
                // 方法的实参可以是**带分组括号的表达式**, 这枚 `(` 不是整张实参表。
                // 当"完整调用"吃掉就会: `.Move (a)` 成一个调用、`\ 2 + b` 变二元式、剩下三
                // 个实参再当成对它的二次调用 ⇒ C2143/C2059。交语句侧无括号实参解析。
                if (expr->kind == ASTNodeKind::WithMemberExpr) {
                    std::string memLowerLp = toLower(
                        static_cast<WithMemberExpr&>(*expr).memberName);
                    if (memLowerLp == "move" || memLowerLp == "zorder") return expr;
                }
                // VB6 不区分数组索引和函数调用 → IndexOrCallExpr
                auto loc = currentLoc();
                advance(); // consume '('
                // 账 b737: 进出这一张实参表 (深度 +1) —— 判据靠它分出
                // 「这枚 Scale 调用**就是**该 Call 语句的直接被调者」与
                // 「它嵌在别人的实参表里」(真 VB6 对后者报「缺少函数或变量」)。
                ++callArgDepth_;

                auto call = std::make_unique<IndexOrCallExpr>(loc, std::move(expr));

                // 解析参数列表
                if (cur_.kind != TokenKind::RightParen) {
                    size_t argIndex = 0;
                    do {
                        skipNewLines();

                        // VB6 允许在调用时覆盖传递方式: MyFunc(ByVal arg)
                        bool hasByValOverride = false;
                        if (cur_.kind == TokenKind::ByVal) {
                            advance(); // consume ByVal
                            hasByValOverride = true;
                        } else if (cur_.kind == TokenKind::ByRef) {
                            advance(); // consume ByRef
                        }

                        // 命名参数?  name := value (允许软关键字作参数名)
                        if (canBeName(cur_.kind) &&
                            next_.kind == TokenKind::Assign) {
                            // 命名参数
                            auto nameTok = advance(); // name
                            advance(); // consume ':='
                            auto val = parseExpression();
                            call->named.push_back({nameTok.text, std::move(val)});
                        } else if (cur_.kind == TokenKind::Comma || cur_.kind == TokenKind::RightParen) {
                            // M22: 空参数占位 - VB6允许 MsgBox("hi", , "title")
                            // Fix 142: 同时记录省略索引, 供代码生成按形参缺省值填充
                            auto _ph = std::make_unique<LiteralExpr>(currentLoc(), LiteralKind::Long, "0");
                            _ph->longValue = 0;  // Union与intValue共享内存, 必须显式设置longValue
                            call->positional.push_back(std::move(_ph));
                            call->omittedArgs.insert(argIndex);
                        } else {
                            // 位置参数
                            auto arg = parseExpression();
                            call->positional.push_back(std::move(arg));
                        }

                        // Fix 072: 记录 ByVal 覆盖的参数索引
                        if (hasByValOverride) {
                            call->byvalOverrides.insert(argIndex);
                        }

                        argIndex++;
                        skipNewLines();
                    } while (match(TokenKind::Comma));
                }

                expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken,
                       "expected ')'");
                --callArgDepth_;  // 账 b737: 离开这一张实参表

                // Fix 102: VB6 图形方法坐标语法
                //   obj.Line (x1, y1)-(x2, y2)[, color][, BF | B | F]
                // `(x1, y1)` 已按普通实参表解析完毕; 紧随的 `-(x2, y2)` 必须在此吸收,
                // 否则外层 parseExpression 会把它当作中缀减法, 而右操作数 `(x2, y2)`
                // 的括号内含逗号 → "expected ')'", 整行解析崩坏并连锁破坏其后的
                // If/End If 配对 (Charts 2020 ppProgressCircular.pag 297/299/474).
                // 吸收后统一为 IndexOrCallExpr(callee=obj.Line,
                // 实参 = x1, y1, x2, y2[, color][, fillMode]), 由后端按控件类型发射。
                //
                // 2026-10-06: **Circle / PSet / Point 同样要吸收**, 否则它们的
                // 坐标/半径尾巴会漏到外层变成独立表达式, 而残留的 `0(...)` 桩
                // 语句既 C2064 又把半径丢掉 (实测 `Me.Circle (300,100),40` 发出
                // `vb6_Form_Circle(..., 300, 100, 0, ...)` 且下一行是残桩)。
                // 三者的尾巴形态:
                //   Circle (x, y), radius [, color] [, start] [, end] [, aspect]
                //   PSet   [Step] (x, y) [, color]
                //   Point  (x, y)                          ← 无尾巴, 无需吸收
                // ⇒ 需要吸收的是 Circle 的 `, radius[, ...]` 与 PSet 的 `, color`。
                // 账 #232③: 尾巴的名字与形状都问那张表 (canvas_drawing.hpp), **两种写法都问**。
                // 以前只有 MemberAccessExpr 那一形进得来（`Me.Line` / `Pic1.Circle`），
                // 窗体上裸写的动词 callee 是 IdentifierExpr ⇒ `Circle (20, 21), 22` 的 `, 22`
                // 与 `Line (0, 0)-(10, 10)` 的 `-(10, 10)` 都漏到外层表达式（实测三条
                // VB2001 expected ')' / VB2003 / VB2002，整行崩坏）。折叠动作住在语义层（在 parser 之后），
                // 所以 parser 这里问的只能是**名字**，不能问符号表。
                const CanvasTailKind tailKind = canvasTailKindOfCallee(call->callee);
                // 账 #232⑥: `Step` 前缀是**语法事实**, 必须在它被消费的那一刻记到这一枚调用上 ——
                // 下一轮循环那枚 `Step` 分支已经把它读出来了 (见下面 pendingStep)。
                call->canvasStep1 = pendingStep;
                pendingStep = false;
                if (cur_.kind == TokenKind::Comma) {
                    if (tailKind == CANVAS_TAIL_COORD) {
                        // 收不动就停 (下一个 token 是语句终止符), 剩下的交给外层。
                        while (match(TokenKind::Comma)) {
                            if (cur_.kind == TokenKind::NewLine ||
                                cur_.kind == TokenKind::Colon ||
                                cur_.kind == TokenKind::EndOfFile ||
                                cur_.kind == TokenKind::RightParen) {
                                break;
                            }
                            call->positional.push_back(parseExpression());
                        }
                    }
                }
                // 账 b737: 吸收点回答「是不是点对点形」(收没收到第二点) —— 不按实参个数猜。
                const bool twoPointForm = absorbCanvasLineTail(call);
                checkCanvasScaleCommaArgs(call, twoPointForm, /*explicitParens=*/true);

                expr = std::move(call);
                break;
            }

            case TokenKind::Minus: {
                // 账 #232④: `Line -(x, y)` —— 起点省略的那一形。这一格以前够不着上面那个
                // 吸收点: 它要求**先有一个 `(` 形成调用**，而这一形的括号在 `-` 后面，
                // 于是 `-(x, y)` 整个漏到外层，被 Pratt 当中缀减法读 (实测
                // VB2001 expected ')' (got ,) 加一串级联)。
                // 判据两问都在动手之前做完 (这一格必须先知道下一枚是不是画布动词的
                // 两坐标尾巴 —— `x - (y)` 是普通减法，绝不能被吃掉)；真正的吸收交给
                // absorbCanvasLineTail，与左括号那一档共用一位主人。
                if (!isTwoPointCanvasVerb(expr)) return expr;   // 普通中缀减法
                // CS Internet Tools PRO.bas: `myForm.Line -Step(dx, dy), color`
                // (start omitted, end point relative to CurrentX/CurrentY).
                if (next_.kind != TokenKind::LeftParen && next_.kind != TokenKind::Step) return expr;
                auto loc = currentLoc();
                auto call = std::make_unique<IndexOrCallExpr>(loc, std::move(expr));
                // 「起点省略」是**语法事实**: 这一形的源码里 `-` 之前没有 `(x1, y1)`。
                // 发码侧按实参个数猜不出来 (2 格坐标 + color + style = 4 格, 与
                // "起点终点都给"撞车), 所以在这里记下, 由绘图码头读同一枚旗标。
                call->canvasStartOmitted = true;
                absorbCanvasLineTail(call);
                expr = std::move(call);
                break;
            }

            case TokenKind::Step: {
                // 账 #232⑥: `PSet Step (x, y)` / `Circle Step (x, y), r` / `Line Step (x1,y1)-(x2,y2)`。
                // `Step` 是软关键字（可以当普通变量名用），所以**必须**先问「左操作数是不是
                // 吃 Step 的那一档动词」再问「下一枚是不是 `(`」—— 否则 `step (x)` 这种把
                // Step 当变量的写法会被吃掉一半（实测那种写法今天走 parsePostfix 的 default，
                // 一个 token 都不消费）。
                // 名单只问表一处（canvasVerbAcceptsStep）；旗标交给下一轮建调用时记上。
                if (!canvasVerbAcceptsStep(expr)) {
                    // `Point Step (x,y)` 在 VB6 合法, 但本仓 vb6_Form_Point(hwnd,x,y) 没有 step 位
                    // (名单见 canvas_drawing.hpp 的 canvasVerbHasStep)。不收的时候**要说清是哪一枚**:
                    // 否则 `Step` 会掉进"当实参"的兜底, 报成「'Point' 需要 2-2 个参数, 实际提供 1」
                    // —— 与真相差着一整条语义, 读的人会以为是自己少写了一个括号。
                    // 这一段只问**出口在不在**（另一个问题），"收不收 Step" 的答案上面已经问过了。
                    const std::string name = canvasVerbNameOf(expr);
                    const char* drawEntry = canvasDrawEntry(name, CR_CANVAS_FORM);
                    if (drawEntry && *drawEntry) {
                        diag_.error(DiagnosticID::ParseExpectedToken, currentLoc(),
                            "'" + name + "' does not take a Step prefix in this build "
                            "(its RTL exit has no step bit - see ledger 232 grid 2)");
                    }
                    return expr;
                }
                if (next_.kind != TokenKind::LeftParen) return expr;
                advance();  // 消费 'Step'
                pendingStep = true;
                break;
            }

            case TokenKind::Exclamation: {
                // 字典访问: expr!key
                auto loc = currentLoc();
                advance(); // consume '!'
                auto key = expectName("expected identifier after '!'");
                expr = std::make_unique<DictionaryAccessExpr>(
                    loc, std::move(expr), key.text);
                break;
            }

            default:
                return expr;  // 没有更多后缀
        }
    }
}

// ============================================================
// 两坐标尾巴 `-(x2, y2)[, color][, B|BF|F]` 的唯一吸收点 (账 #232③/④)
// ============================================================
//
// 为什么单独成一处: 这一族尾巴有**两个**语法位置够得着它 ——
//   `obj.Line (x1, y1)-(x2, y2)`  (括号跟着动词, 实参表已经成形)
//   `obj.Line -(x2, y2)`         (括号在减号后面, 动词自己还没形成调用)
// 两个位置要交**同一份**动作 (第二点两格 + 可选 color/style), 而抄第二遍就是
// 第二份答案: 一处改了旗标折法而另一处没改, 两形的 B/BF/F 口径就此分家
// (本仓对"多处要用的单一决定"的老规矩)。
//
// 自己判三件事, 返回"吸收了没有": 动词是这一档吗、下一枚是 `-(` 吗、收得动吗。
// 两问的名字判据只问 isTwoPointCanvasVerb 一处 (表仍是唯一那份名单)。

// 账 b737: `scale` 这一族动词在真 VB6 6.00.9782 只有三种合法形态, 其余全是**编译期错误**
// (12 变体矩阵 + 4 支补测 + 行号平移验证, 底稿 ai/VB6_SCALE_PROBE.md §四):
//   ① 点对点形 `Scale (x1, y1)-(x2, y2)` —— 只在**语句位**合法 (Call 位是语法错误)
//   ② 裸写的零实参形 `Scale`           —— 复位 (`Scale()` / `Scale ()` 是语法错误)
//   ③ `Call Scale(<逗号实参表>)`       —— VB6 收它但把四个参数**丢掉** ⇒ 等价于**复位**
// 本仓以前 ①②③ 之外的几处都收 (= 比 VB6 宽松, 分叉 ①)。这一格是那一刀的**唯一**判据:
//   ① 动词名只问表 (canvasVerbRejectsCommaArgs) —— 不许在 parser 里再抄一份名单;
//   ② 「是不是点对点形」由**吸收点**的返回值回答, 不按实参个数猜;
//   ③ 「是不是空的实参表」由**建调用点**这个事实回答 (explicitParens), 不在判据里猜;
//   ④ `Call` 语句位**只对直接被调者**放行 (inCallStmtTarget_ && callArgDepth_ == 0)
//      —— 嵌在别人实参表里的 (`Call Foo(Me.Scale(1,2,3,4))`) 真 VB6 是「缺少函数或变量」,
//      放行它就是又一处「比 VB6 宽松」。
void Parser::checkCanvasScaleCommaArgs(const std::unique_ptr<IndexOrCallExpr>& call,
                                       bool twoPointForm, bool explicitParens) {
    if (!call) return;

    const std::string verb = canvasVerbNameOf(call->callee);
    if (!canvasVerbRejectsCommaArgs(verb)) return;   // 名单只问表
    if (twoPointForm) {
        // ① 点对点形: 只在**语句位**合法。真 VB6 的 `Call Me.Scale (10, 20)-(100, 100)`
        // 是**语法错误** (Call 位的那张括号被当成 Call 的实参表, 而 `(x1, y1)-(x2, y2)`
        // 不是一张实参表) ⇒ Call 位判红, 语句位放行。
        if (inCallStmtTarget_) {
            diag_.error(DiagnosticID::ParseExpectedToken, call->loc,
                "'Scale' in a Call statement cannot use the point-to-point form in VB6 - "
                "'Scale (x1, y1)-(x2, y2)' is a statement form (real VB6 6.00.9782 rejects "
                "'Call Me.Scale (10, 20)-(100, 100)' with a compile-time syntax error)");
        }
        return;
    }
    if (call->positional.empty()) {
        // ② 零实参形: 真 VB6 只认**裸写** (`Me.Scale`), `Me.Scale()` 是语法错误。
        // 无括号那条路上的「空实参表」是**裸写** (VB6 合法) ⇒ 不在这里问。
        if (!explicitParens) return;
        diag_.error(DiagnosticID::ParseExpectedToken, call->loc,
            "'Scale()' is a syntax error in VB6 - the zero-argument form is written without "
            "parentheses ('Scale') (real VB6 6.00.9782 rejects 'Me.Scale()' at compile time)");
        return;
    }
    // ③ 逗号实参表: 真 VB6 只在**一条 Call 语句的直接被调者**这一位收它
    // (`Call Me.Scale(10, 20, 100, 100)` 编译通过, 但把四个参数**丢掉** ⇒ 等价于**复位**),
    // 其余位置一律编译期错误 (语句位「语法错误」/ 表达式位「缺少函数或变量」)。
    if (inCallStmtTarget_ && callArgDepth_ == 0) {
        // 记成语法事实, 发码侧照 VB6 复位 (canvasCallStmt), 不照参数设。
        call->canvasCallStmt = true;
        return;
    }
    diag_.error(DiagnosticID::ParseExpectedToken, call->loc,
        "'Scale' does not take a comma-separated argument list in VB6 - use 'Scale (x1, y1)-(x2, y2)' "
        "(real VB6 6.00.9782 rejects 'Scale 10, 20, 100, 100' with a compile-time syntax error)");
}
bool Parser::absorbCanvasLineTail(const std::unique_ptr<IndexOrCallExpr>& call) {
    if (!call) return false;
    if (!isTwoPointCanvasVerb(call->callee)) return false;
    // 账 #232⑥: VB6 的第二点**也**可以带 Step（`Line (x1,y1) Step -(x2,y2)`）—— 与第一点那一格
    // 一样是语法事实，记在同一枚调用上（canvasStep2），与第一点各自独立。
    bool step2Absorbed = false;
    if (cur_.kind == TokenKind::Step && next_.kind == TokenKind::Minus) {
        advance();  // 消费 'Step' (第二点的前缀)
        step2Absorbed = true;
    } else if (cur_.kind == TokenKind::Minus && next_.kind == TokenKind::Step) {
        // CS Internet Tools PRO.bas: `f.Line (x1,y1)-Step(w,h), color, BF`
        advance();  // 消费 '-'
        advance();  // 消费 'Step'
        step2Absorbed = true;
    }
    if (cur_.kind == TokenKind::Minus && next_.kind == TokenKind::LeftParen) {
        advance();  // 消费 '-'
    } else if (cur_.kind != TokenKind::LeftParen) {
        return false;
    }
    if (step2Absorbed) call->canvasStep2 = true;
    advance();  // 消费 '('
    auto x2 = parseExpression();
    expect(TokenKind::Comma, DiagnosticID::ParseExpectedToken,
           "expected ',' in Line (x1,y1)-(x2,y2)");
    auto y2 = parseExpression();
    expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken,
           "expected ')' in Line (x1,y1)-(x2,y2)");
    call->positional.push_back(std::move(x2));
    call->positional.push_back(std::move(y2));
    // 可选后续参数: ", color" / ", color, BF|B"
    int trailingIdx = 0;
    while (match(TokenKind::Comma)) {
        if (cur_.kind == TokenKind::NewLine ||
            cur_.kind == TokenKind::Colon ||
            cur_.kind == TokenKind::EndOfFile) {
            break;
        }
        // Omitted middle argument: `Line (0, 0)-(x, y), , BF` (color elided, style BF).
        // Keep the slot position with a placeholder and mark it omitted so codegen
        // emits hasColor=0 (use ForeColor) instead of treating BF as the color.
        if (cur_.kind == TokenKind::Comma) {
            call->omittedArgs.insert(call->positional.size());
            auto loc0 = currentLoc();
            auto lit0 = std::make_unique<LiteralExpr>(loc0, LiteralKind::Integer, "0");
            lit0->intValue = 0;
            call->positional.push_back(std::move(lit0));
            trailingIdx++;
            continue;
        }
        // VB6 的 `Line` 尾参只有 color 与 style 两格，而 style 那格的
        // B / C / F 是**语法旗标**不是名字 (账 #220)。折成数值就地定死：
        // 名字一旦进 AST，发码就把它原样发出去，靠 RTL 里两枚裸名全局
        // (const int32_t B / BF) 接住 —— 任何工程有个模块级变量叫 B 就撞车。
        // 只认 style 位置 (trailingIdx 为 1，即 color 已给出)：
        // `Line (a,b)-(c,d), B` 那一格按 VB6 是 color，用户的 B 必须照旧成立。
        // 位口径与 RTL `vb6_ControlLine` 是**同一张表**（账 #221）：
        // B=1 矩形、C=2 椭圆、F=4 填充，按字母逐个置位 ⇒ BF=5、CF=6。
        // 订正一处历史: 账 #220 那一刀为了不改语义沿用了旧全局的 1/2，
        // 于是 BF 与"C/F 两形"都没口径可依 —— 这一格把它收成字母位。
        if (trailingIdx == 1 && cur_.kind == TokenKind::Identifier) {
            const std::string optWord = toLower(cur_.text);
            int styleBits = 0;
            bool allFlagLetters = !optWord.empty();
            for (char ch : optWord) {
                if (ch == 'b') { styleBits |= 1; }
                else if (ch == 'c') { styleBits |= 2; }
                else if (ch == 'f') { styleBits |= 4; }
                else { allFlagLetters = false; break; }
            }
            if (allFlagLetters) {
                auto locOpt = currentLoc();
                advance();  // 消费 B / C / F 那一串
                const std::string bitText = std::to_string(styleBits);
                auto lit = std::make_unique<LiteralExpr>(
                    locOpt, LiteralKind::Integer, bitText);
                lit->intValue = styleBits;
                call->positional.push_back(std::move(lit));
                trailingIdx++;
                continue;
            }
        }
        call->positional.push_back(parseExpression());
        trailingIdx++;
    }
    return true;
}

// ============================================================
// Case 值解析 (Select Case 专用)
// ============================================================

CaseClause::CaseValue Parser::parseCaseValue() {
    CaseClause::CaseValue cv;

    // Case Is > 0 形式
    if (cur_.kind == TokenKind::IsKeyword || cur_.kind == TokenKind::Is) {
        advance(); // consume 'Is'
        cv.isIsClause = true;

        // 比较运算符
        if (checkAny({TokenKind::LessThan, TokenKind::GreaterThan,
                      TokenKind::LessEqual, TokenKind::GreaterEqual,
                      TokenKind::Equals, TokenKind::NotEquals})) {
            // VB6 的 `Is` 是 Select 的测试表达式本身, 不是标识符 (账 #217)。占位左操作数
            // 只为借一次优先级解析 (右操作数按比较符的绑定力截断, 不能吃进后面的 `Or`/`,`)
            // —— 它不进 AST: 留在树里就被语义层登记成隐式 Variant, 每形一条 VB3001 或一枚没人用的局部。
            auto placeholder = std::make_unique<IdentifierExpr>(currentLoc(), "Is");
            auto bp = getBindingPower(cur_.kind);
            auto expr = parseLeftDenotation(std::move(placeholder), bp.l_bp);
            if (expr && expr->kind == ASTNodeKind::BinaryExpr) {
                auto& bin = static_cast<BinaryExpr&>(*expr);
                cv.relOp = bin.op;
                cv.hasRelOp = true;
                cv.value = std::move(bin.right);
            }
        }
        // 无比较符的 `Case Is`: 发码侧只看 isIsClause, 值留空 (改动前放的那枚
        // IdentifierExpr("Is") 从来没人读)。
    } else {
        // 普通值或范围
        cv.value = parseExpression();

        // Case 1 To 10 范围形式
        if (match(TokenKind::To)) {
            cv.toValue = parseExpression();
        }
    }

    return cv;
}

} // namespace vb6c3
