// vb6c3 - Pratt 表达式解析器
// 参考: RustASP 45行核心实现, (l_bp, r_bp) 绑定力对设计
// VB6 14级优先级, 右结合 ^ 运算符

#include "parser/parser.hpp"
#include <algorithm>
#include <cctype>

namespace vb6c3 {

// ============================================================
// Pratt 核心: parseExpression(minBp)
//
// 原理:
//   1. 解析一个 null denotation (前缀/原子表达式)
//   2. 循环: 如果下一个是中缀运算符, 且其 l_bp >= minBp
//      - 消费运算符
//      - 递归解析右操作数 (r_bp 作为新的 minBp)
//      - 构造 BinaryExpr 节点
//   3. 返回表达式
//
// 关键: 右结合运算符 (如 ^) 的 l_bp > r_bp
//   a ^ b ^ c 解析为 a ^ (b ^ c)
//   因为第二次遇到 ^ 时, l_bp(21) >= minBp(20), 进入循环
//   递归时 minBp = r_bp(20), 所以 c 被归入内层
// ============================================================

// 账 #305 §11.296 (第四百五十九刀): Currency 字面量是**编译期常量** —— 真机 (VB6Mini
// 6.00.9782, 探针 .temp/cur_real 的 F01..F10) 把十进制原文按**半到偶**圈到 4 位小数:
//   0.00025@ = 0.0002    0.00035@ = 0.0004    0.00015@ = 0.0002    0.00005@ = 0
//   1.00005@ = 1         1.23465@ = 1.2346    1.23455@ = 1.2346    12345.678905@ = 12345.6789
// 必须对**十进制原文**取整: double 里 0.00025 已经偏在 2.5 之上, 拿 double 乘 10000 再取整
// 会得 0.0003; 运行期的 vb6_CurrencyScale 管的是另一件事 (Double → Currency 的运行期强制:
// 真平局半到偶, 乘积被 double 舍入推到 k+0.5 的假平局按真值方向走 —— 真机 CCur(0.00025) =
// 0.0003 而 0.00025@ = 0.0002), 所以不能把字面量留到运行期再圈。
// 折不出的形状 / 越界 (VB6: 编译期 Overflow) 一律留着词法给的原值, 不新增诊断:
// 越界现在由 vb6_CCur 在运行期报 Err 6, 口径不动。
// 折完仍是 double 承载 (§11.165): 需要第 16 位有效数字的常量 (123456789012345.6789@) 的
// 固有差那边已记, 不在本函数的范围里。
static bool foldCurrencyLiteral(const std::string& raw, double& out) {
    // 先剥掉尾部的 '@' (没有它就不是这一档; 调用点已经按后缀字符判过)。
    if (raw.empty() || raw.back() != '@') return false;
    const std::string body = raw.substr(0, raw.size() - 1);
    size_t i = 0;
    bool neg = false;
    if (i < body.size() && (body[i] == '+' || body[i] == '-')) { neg = (body[i] == '-'); i++; }
    // 1) 拆出尾数 (mant) 与指数; 尾数只认数字与小数点 (词法已经把形状限死在这两种)。
    size_t ePos = std::string::npos;
    for (size_t k = i; k < body.size(); k++) {
        const char c = body[k];
        if (c == 'e' || c == 'E') { ePos = k; break; }
        if (c != '.' && !(c >= '0' && c <= '9')) return false;
    }
    const std::string mant = body.substr(i, ePos == std::string::npos ? std::string::npos : ePos - i);
    long long expo = 0;
    if (ePos != std::string::npos) {
        const std::string es = body.substr(ePos + 1);
        if (es != "+" && es != "-") {
            try { expo = std::stoll(es); } catch (...) { return false; }
            if (expo > 400 || expo < -400) return false;
        }
    }
    // 2) S = 去掉小数点的数字串, P = 小数点在第几位之后 (value = S 里第 P 位后是小数点)。
    std::string S;
    long long P = 0;
    bool seenDot = false;
    for (char c : mant) {
        if (c == '.') {
            if (seenDot) return false;
            seenDot = true;
            P = static_cast<long long>(S.size());
        } else {
            S.push_back(c);
        }
    }
    if (S.empty() || S.size() > 40) return false;
    if (!seenDot) P = static_cast<long long>(S.size());
    P += expo;
    // 3) 保留到小数点后第 4 位: 要留 K = P + 4 位; K <= 0 (值不足一个单位) 先左补零。
    long long K = P + 4;
    if (K <= 0) { S.insert(0, static_cast<size_t>(1 - K), '0'); K = 1; }
    std::string keep;
    if (static_cast<size_t>(K) >= S.size()) {
        keep = S;                                     // 有效位不够 4 位小数: 右补零, 不舍入
        keep.append(static_cast<size_t>(K) - S.size(), '0');
    } else {
        keep = S.substr(0, static_cast<size_t>(K));
        const char next = S[static_cast<size_t>(K)];
        const bool restNonZero = S.find_first_not_of('0', static_cast<size_t>(K) + 1) != std::string::npos;
        bool up = false;
        if (next > '5') up = true;
        else if (next == '5') up = restNonZero || (((keep.back() - '0') & 1) == 1);   /* 半到偶 */
        if (up) {                                     // 十进制串 +1 (可能进位添一位)
            int k2 = static_cast<int>(keep.size()) - 1;
            for (; k2 >= 0; k2--) {
                if (keep[static_cast<size_t>(k2)] == '9') keep[static_cast<size_t>(k2)] = '0';
                else { keep[static_cast<size_t>(k2)]++; break; }
            }
            if (k2 < 0) keep.insert(0, "1");
        }
    }
    // 4) keep 是 value × 10000 的整数: 拆回整数/小数两半, 顺手去掉整数部分的前导零。
    std::string ip = keep.size() > 4 ? keep.substr(0, keep.size() - 4) : std::string();
    std::string fp = keep.size() > 4 ? keep.substr(keep.size() - 4)
                                     : std::string(4 - keep.size(), '0') + keep;
    const size_t nz = ip.find_first_not_of('0');
    ip = (nz == std::string::npos) ? "0" : ip.substr(nz);
    if (ip.size() > 15) return false;                 // 超出 Currency 值域: 留原值走运行期 Err 6
    const unsigned long long ipv = std::stoull(ip);
    const unsigned long long fpv = std::stoull(fp);
    if (ipv > 922337203685477ULL || (ipv == 922337203685477ULL && fpv > 5807ULL)) return false;
    try { out = std::stod((neg ? "-" : "") + ip + "." + fp); } catch (...) { return false; }
    return true;
}

ExprPtr Parser::parseExpression() {
    return parseExpression(0);  // 最低优先级, 接受所有运算符
}

ExprPtr Parser::parseExpression(int minBp) {
    // Step 1: 解析 null denotation (前缀/原子)
    auto left = parseNullDenotation();
    if (!left) {
        return left;
    }

    return parseExpressionRest(std::move(left), minBp);
}

ExprPtr Parser::parseExpressionRest(ExprPtr left, int minBp) {
    if (!left) {
        return left;
    }

    // Step 2: 循环处理中缀/后缀运算符
    while (true) {
        auto bp = getBindingPower(cur_.kind);
        if (bp.l_bp < minBp) {
            break;  // 运算符优先级不够, 退出循环
        }

        // 非运算符 token (如 NewLine, EndOfFile, 标识符等):
        // 绑定力为 {0,0}, 当 minBp=0 时 0 < 0 为 false 会误入循环.
        // 若既非中缀也非后缀起始, 应直接退出, 避免 parseLeftDenotation
        // 将 left move 走后返回 nullptr 导致有效表达式丢失.
        if (bp.l_bp == 0 && bp.r_bp == 0 &&
            cur_.kind != TokenKind::Dot &&
            cur_.kind != TokenKind::LeftParen &&
            cur_.kind != TokenKind::Exclamation) {
            break;
        }

        left = parseLeftDenotation(std::move(left), minBp);
        if (!left) {
            break;
        }
    }

    return left;
}

// ============================================================
// Null Denotation: 前缀/原子表达式
// ============================================================

ExprPtr Parser::parseNullDenotation() {
    switch (cur_.kind) {
        // --- 字面量 ---
        case TokenKind::IntegerLiteral:
        case TokenKind::LongLiteral:
        case TokenKind::LongPtrLiteral:
        case TokenKind::FloatLiteral:
        case TokenKind::DecimalLiteral:
        case TokenKind::StringLiteral:
        case TokenKind::DateLiteral:
        case TokenKind::TrueKeyword:
        case TokenKind::FalseKeyword:
        case TokenKind::NothingKeyword:
        case TokenKind::EmptyKeyword:
        case TokenKind::NullKeyword:
            return parseLiteral();

        // --- 标识符 / 函数调用 ---
        case TokenKind::Identifier:
            return parseIdentifierOrCall();

        // VB6 file-number expression argument: Input$(n, #1) / Input(n, #1)
        // (CS Internet Tools PRO.bas: `text.text = Input(LOF(1), #1)`).
        // Statement-level Input/Write/Close already accept the optional '#';
        // inside an expression the '#' just prefixes the file number.
        case TokenKind::Hash: {
            advance();  // consume '#'
            if (cur_.kind == TokenKind::IntegerLiteral ||
                cur_.kind == TokenKind::LongLiteral) {
                return parseLiteral();
            }
            if (cur_.kind == TokenKind::Identifier || isSoftKeyword(cur_.kind)) {
                return parseIdentifierOrCall();
            }
            diag_.error(DiagnosticID::ParseExpectedExpression, currentLoc(),
                "expected file number after '#'");
            return nullptr;
        }

        // --- 括号表达式 ---
        case TokenKind::LeftParen:
            return parseParenthesizedExpr();

        // --- 前缀运算符 ---
        case TokenKind::Minus: {
            auto loc = currentLoc();
            advance(); // consume '-'
            // 一元负: r_bp 用于控制绑定范围
            // -a + b → (-a) + b  (一元负比加号绑定更紧)
            auto operand = parseExpression(19);  // 与 * 同级 r_bp
            if (!operand) {
                diag_.error(DiagnosticID::ParseExpectedExpression, loc,
                    "expected expression after unary '-'");
                return nullptr;
            }
            return std::make_unique<UnaryExpr>(loc, UnaryOp::Negate, std::move(operand));
        }

        // C30-10 第四十五刀: 一元 `+`。以前直接拒（VB2003），于是 `t = +v` 整文件过不了
        // 语法层 —— 用户真 VB6 日志 E09 就卡在这里（`+v` → 2/Integer/5）。
        // VB6 的一元 `+` 是**值不变**：不转档、不升格（`+v` 装的是 Integer 就还是 Integer），
        // 所以这里只吃掉那个 `+`、原样返回操作数，**不造节点** —— 造了反而要再定一遍档。
        // 绑定强度与下面一元 `-` 同级（r_bp=19）。
        case TokenKind::Plus: {
            auto loc = currentLoc();
            advance(); // consume '+'
            auto operand = parseExpression(19);
            if (!operand) {
                diag_.error(DiagnosticID::ParseExpectedExpression, loc,
                    "expected expression after unary '+'");
                return nullptr;
            }
            return operand;
        }

        case TokenKind::Not: {
            auto loc = currentLoc();
            advance(); // consume 'Not'
            // Not 优先级低于 And (r_bp=5)
            auto operand = parseExpression(5);
            if (!operand) {
                diag_.error(DiagnosticID::ParseExpectedExpression, loc,
                    "expected expression after 'Not'");
                return nullptr;
            }
            return std::make_unique<UnaryExpr>(loc, UnaryOp::Not, std::move(operand));
        }

        // --- New 表达式 ---
        case TokenKind::New:
            return parseNewExpr();

        // --- TypeOf 表达式 ---
        case TokenKind::TypeOf:
            return parseTypeOfExpr();

        // --- AddressOf 表达式 ---
        case TokenKind::AddressOf:
            return parseAddressOfExpr();

        // --- Me 表达式 ---
        case TokenKind::MeKeyword:
            return parseMeExpr();

        // --- With 块中的 .Member ---
        case TokenKind::Dot:
            if (withDepth_ > 0) {
                return parseWithMemberExpr();
            }
            // 不在 With 块内的 . 是错误
            diag_.error(DiagnosticID::ParseUnexpectedToken, currentLoc(),
                "'.' outside of With block");
            advance();
            return nullptr;

        // --- 字典访问 obj!key ---
        case TokenKind::Exclamation: {
            // 这样写在表达式开头不太合理, 但容错
            auto loc = currentLoc();
            advance();
            auto key = expectName("expected identifier after '!'");
            return std::make_unique<DictionaryAccessExpr>(loc, nullptr, key.text);
        }

                // --- Input$() 函数 (P15.4) ---
        case TokenKind::Input: {
            // Input 后跟 '(' -> Input$ function; otherwise not an expression
            auto loc = currentLoc();
            advance(); // consume 'Input'
            // skip optional $ suffix
            if (cur_.kind == TokenKind::Dollar) advance();
            // must be followed by '('
            if (cur_.kind == TokenKind::LeftParen) {
                advance(); // consume '('
                ++callArgDepth_;  // 账 b737: 进出这一张实参表
                auto call = std::make_unique<IndexOrCallExpr>(loc,
                    std::make_unique<IdentifierExpr>(loc, "Input$"));
                // parse argument list
                if (cur_.kind != TokenKind::RightParen) {
                    do {
                        auto arg = parseExpression();
                        call->positional.push_back(std::move(arg));
                    } while (match(TokenKind::Comma));
                }
                expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken, "expected ')'");
                --callArgDepth_;  // 账 b737: 离开这一张实参表
                return call;
            }
            diag_.error(DiagnosticID::ParseExpectedExpression, loc,
                "expected '(' after Input$ function");
            return nullptr;
        }

        // --- Command$ (P14.2.2) ---
        case TokenKind::Command: {
            auto loc = currentLoc();
            advance(); // consume 'Command'
            // skip optional $ suffix
            if (cur_.kind == TokenKind::Dollar) advance();
            // Command$ / Command is a zero-arg function - return identifier, cgen handles via builtin map
            auto name = std::string("Command");
            if (cur_.kind == TokenKind::LeftParen) {
                advance(); // consume '('
                // parse empty arg list
                expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken, "expected ')'");
            }
            return std::make_unique<IdentifierExpr>(loc, name);
        }

        // --- If(cond, truePart, falsePart) 三元表达式 (C3 扩展, ai/032) ---
        // VB.NET 的 If 运算符: 只对**被选中那一支**求值 (真短路)。这正是它相对
        // VB6 `IIf` 的差别 —— IIf 是普通函数, 两个分支都会被求值, 所以
        // `IIf(d <> 0, a / d, 0)` 在 d=0 时照样除零。
        // 判据只在「`If` 紧跟 `(`」时成立: 语句位置的块 If / 单行 If 由
        // parseStatement 先一步消费掉 `If` 才轮到表达式, 表达式位置上 VB6 里
        // 本来就没有以 `If` 开头的表达式, 所以与任何既有语法都不重叠。
        case TokenKind::If: {
            auto loc = currentLoc();
            advance();  // consume 'If'
            if (cur_.kind != TokenKind::LeftParen) {
                diag_.error(DiagnosticID::ParseExpectedToken, loc,
                    "expected '(' after 'If' in expression "
                    "(ternary form is If(condition, truePart, falsePart))");
                return nullptr;
            }
            advance();  // consume '('
            ++callArgDepth_;  // 账 b737: 进出这一张实参表
            auto call = std::make_unique<IndexOrCallExpr>(loc,
                std::make_unique<IdentifierExpr>(loc, "If"));
            if (cur_.kind != TokenKind::RightParen) {
                do {
                    auto arg = parseExpression();
                    call->positional.push_back(std::move(arg));
                } while (match(TokenKind::Comma));
            }
            expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken,
                   "expected ')' to close If(...)");
            --callArgDepth_;  // 账 b737: 离开这一张实参表
            return call;
        }

        default:
            // 软关键字在表达式位置 → 解析为标识符
            if (isSoftKeyword(cur_.kind)) {
                return parseIdentifierOrCall();
            }
            diag_.error(DiagnosticID::ParseExpectedExpression, currentLoc(),
                "expected expression, got " + std::string(Token::kindToString(cur_.kind)));
            return nullptr;
    }
}

// ============================================================
// Left Denotation: 中缀/后缀表达式
// ============================================================

ExprPtr Parser::parseLeftDenotation(ExprPtr left, int& minBp) {
    auto kind = cur_.kind;
    auto bp = getBindingPower(kind);

    if (bp.l_bp == 0 && bp.r_bp == 0) {
        // 不是中缀运算符, 检查后缀
        // 后缀: .member, (args), !dict
        if (kind == TokenKind::Dot || kind == TokenKind::LeftParen ||
            kind == TokenKind::Exclamation) {
            return parsePostfix(std::move(left));
        }
        // 不是中缀也不是后缀, 退出循环
        return nullptr;
    }

    // 中缀二元运算符
    auto loc = left->loc;

    // C3 扩展 (ai/032): `a IsNot b` 在解析期脱糖成 `Not (a Is b)` —— 不加 AST 节点、
    // 不动语义层、不动发码层, 三处都零改动就能拿到正确行为, 理由是:
    //   · 脱糖后的形状 (UnaryExpr(Not) 套 BinaryExpr(Is)) 本来就是合法 VB6 写法
    //     `Not (a Is b)`, 所以整条下游链路 (类型推导/短路/发码) 都是既有的、被测过的;
    //   · 发码层 exprYieldsVbBoolean() 认 BinaryOp::Is 为布尔, 于是 Not 走**逻辑**取反
    //     (`(x != 0) ? 0 : -1`) 而不是位取反 `~` —— 恰好是 VB6 布尔语义 (-1/0)。
    //   不能拿 `a <> b` 顶替: `<>` 走的是 Variant **值**比较, 而 Is 是**引用**比较,
    //   对两个内容相同的对象会给出相反答案。
    if (kind == TokenKind::IsNot) {
        advance();  // consume 'IsNot'
        auto rhs = parseExpression(bp.r_bp);
        if (!rhs) {
            diag_.error(DiagnosticID::ParseExpectedExpression, currentLoc(),
                "expected expression after 'IsNot'");
            return left;
        }
        auto isExpr = std::make_unique<BinaryExpr>(loc, BinaryOp::Is,
            std::move(left), std::move(rhs));
        return std::make_unique<UnaryExpr>(loc, UnaryOp::Not, std::move(isExpr));
    }

    auto op = tokenToBinaryOp(kind);
    advance(); // consume operator

    // 特殊处理: Is 运算符在 Case Is 中有不同语义
    // (由 parseCaseValue 单独处理, 此处按普通二元运算符)

    auto right = parseExpression(bp.r_bp);
    if (!right) {
        diag_.error(DiagnosticID::ParseExpectedExpression, currentLoc(),
            "expected expression after binary operator");
        // 尽量恢复: 返回左操作数
        return left;
    }

    return std::make_unique<BinaryExpr>(loc, op, std::move(left), std::move(right));
}

// ============================================================
// 原子表达式
// ============================================================

ExprPtr Parser::parseLiteral() {
    auto loc = currentLoc();
    auto tok = advance();

    switch (tok.kind) {
        case TokenKind::IntegerLiteral: {
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Integer, tok.text);
            expr->intValue = static_cast<int32_t>(tok.intValue);
            // C30-10 第三十三刀: 进制字面量的 VB6 档身份由 lexer 定 (它才知道位宽),
            // 这里只做搬运 —— 别在 parser 里再拿 rawText 算一次。
            expr->radixInt16 = tok.radixInt16;
            return expr;
        }
        case TokenKind::LongLiteral: {
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Long, tok.text);
            expr->longValue = tok.longValue;
            return expr;
        }
        case TokenKind::LongPtrLiteral: {
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::LongPtr, tok.text);
            expr->longValue = tok.longValue;
            return expr;
        }
        case TokenKind::FloatLiteral: {
            // C30-10 第四十七刀: `1.5!` 在 VB6 里是 **Single**（真 VB6 SG01 = 4/Single）。
            // 改前这一站一律造 Double —— `!` 已在词法里吃掉，档位就永远追不回来了。
            if (tok.singleSuffix) {
                auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Single, tok.text);
                expr->floatValue = static_cast<float>(tok.doubleValue);
                return expr;
            }
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Double, tok.text);
            expr->doubleValue = tok.doubleValue;
            return expr;
        }
        case TokenKind::DecimalLiteral: {
            // 账 #305 §11.296 (第四百五十九刀): 词法的 `@` 后缀走的是 DecimalLiteral 这枚
            // token, 于是 `12.34@` 一直被造成 Decimal 档 —— LiteralKind::Currency 在整个
            // 编译器里从未被生产过, 后端的类型 oracle 也因此答 Double。真机 (VB6Mini,
            // .temp/cur_real C01/C31): TypeName(12.34@) = "Currency"、VarType = 6。
            // 档位在这里定; 值同时按编译期 Currency 常量折 (半到偶圈 4 位, 见上)。
            if (!tok.text.empty() && tok.text.back() == '@') {
                auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Currency, tok.text);
                expr->doubleValue = tok.doubleValue;
                foldCurrencyLiteral(tok.text, expr->doubleValue);   // 折不出就留着原值
                return expr;
            }
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Decimal, tok.text);
            expr->doubleValue = tok.doubleValue;
            return expr;
        }
        case TokenKind::StringLiteral:
            return std::make_unique<LiteralExpr>(loc, LiteralKind::String, tok.text);
        case TokenKind::DateLiteral: {
            // 账 #172: 值在这里折成 OLE 日期序列。改前只带原文 ⇒ 发码读没写过的联合体槽。
            // 折不出形状就留着 0（不发新诊断）：语料里 VB6 认得而我认得的写法一旦出现，
            // 宁可照旧算错，也不要把一个现在编得过的工程编红。
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Date, tok.text);
            double oleDate = 0.0;
            if (foldDateLiteralToOADate(tok.text, oleDate)) expr->doubleValue = oleDate;
            return expr;
        }
        case TokenKind::TrueKeyword: {
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Boolean, tok.text);
            expr->boolValue = true;
            return expr;
        }
        case TokenKind::FalseKeyword: {
            auto expr = std::make_unique<LiteralExpr>(loc, LiteralKind::Boolean, tok.text);
            expr->boolValue = false;
            return expr;
        }
        case TokenKind::NothingKeyword:
            return std::make_unique<LiteralExpr>(loc, LiteralKind::Nothing, tok.text);
        case TokenKind::EmptyKeyword:
            return std::make_unique<LiteralExpr>(loc, LiteralKind::Empty, tok.text);
        case TokenKind::NullKeyword:
            return std::make_unique<LiteralExpr>(loc, LiteralKind::Null, tok.text);
        default:
            diag_.error(DiagnosticID::ParseUnexpectedToken, loc,
                "expected literal");
            return nullptr;
    }
}

ExprPtr Parser::parseIdentifierOrCall() {
    auto loc = currentLoc();
    auto nameTok = advance();
    std::string name = nameTok.text;
    // 方括号转义标识符 `[Transparent]` 引用侧去掉括号再查符号（声明侧保留原名）。
    if (name.size() >= 2 && name.front() == '[' && name.back() == ']')
        name = name.substr(1, name.size() - 2);
    // Task #40: 使用点类型后缀剥离 — 与声明侧 (parseVariableDecl/parseConstDecl
    // 的 Fix 028 stripTypeSuffix) 对齐。`dl& = ...` 的 token 文本含 &, cIdent
    // 会把 & 改成 _ → dl_ (C2065, 而声明名是 dl)。$ 后缀同样剥: 声明 `Dim s$`
    // 名为 s, 使用 s$ 不剥则成 s_ 双重不一致; builtinFuncs 的 $ 键由
    // ident_builtin 的 lookupName strip 兜底 (input 补了无 $ 双键)。
    {
        auto suf40 = stripTypeSuffix(name);
        if (!suf40.typeName.empty()) name = suf40.name;
    }
    // 泛型使用点 (tB): Foo(Of Long)(x) —— 先把 (Of …) 尾巴扁进名字,
    // 剩下的 (...) 才由 parsePostfix 当作真正的实参表.
    tryFlattenGenericName(name);
    auto expr = std::make_unique<IdentifierExpr>(loc, name);

    // 后缀处理: 可能是函数调用 arr(i) 或 func(x,y)
    return parsePostfix(std::move(expr));
}

ExprPtr Parser::parseParenthesizedExpr() {
    auto loc = currentLoc();
    advance(); // consume '('

    // VB6: 空括号 () 可能是数组声明或无参调用, 但在表达式上下文
    // 这里处理的是 (expr) 分组
    auto expr = parseExpression();
    expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken,
           "expected ')'");
    // 账 #305 第四百卅十一刀 (#1): 标记这枚表达式来自 `( … )` 分组（供 byref 形参传副本）。
    if (expr) expr->parenthesized = true;
    return expr;
}

ExprPtr Parser::parseNewExpr() {
    auto loc = currentLoc();
    advance(); // consume 'New'
    auto classTok = expectName("expected class name after 'New'");
    std::string className = classTok.text;
    // Qualified class name: New Scripting.Dictionary, New MSComctlLib.ImageList, etc.
    while (cur_.kind == TokenKind::Dot) {
        advance(); // consume '.'
        if (canBeName(cur_.kind) || (!cur_.text.empty() && cur_.kind != TokenKind::EndOfFile &&
                                     cur_.kind != TokenKind::NewLine && cur_.kind != TokenKind::Colon &&
                                     cur_.kind != TokenKind::LeftParen && cur_.kind != TokenKind::RightParen &&
                                     cur_.kind != TokenKind::Comma)) {
            className += "." + advance().text;
        } else {
            expectName("expected class name after '.'");
            break;
        }
    }
    // 泛型使用点 (tB): New Foo(Of Long) — 扁名化, 泛型器据此特化类模块
    tryFlattenGenericName(className);
    // C3 扩展 (084c): `New Cls(args)` 带参构造 — VB6 本体不允许 (构造只能走
    // 无参 Class_Initialize), 这里在语法上放行, 语义层按目标类 Class_Initialize
    // 的形参个数校验 (ctorParams_ 预计算表), COM/外部类带实参一律报错。
    if (cur_.kind == TokenKind::LeftParen) {
        auto ne = std::make_unique<NewExpr>(loc, className);
        advance(); // consume '('
        if (cur_.kind != TokenKind::RightParen) {
            do {
                auto arg = parseExpression();
                if (arg) ne->args.push_back(std::move(arg));
            } while (match(TokenKind::Comma));
        }
        expect(TokenKind::RightParen, DiagnosticID::ParseExpectedToken, "expected ')'");
        return ne;
    }
    return std::make_unique<NewExpr>(loc, className);
}

ExprPtr Parser::parseTypeOfExpr() {
    auto loc = currentLoc();
    advance(); // consume 'TypeOf'
    auto obj = parseExpression(23);  // TypeOf 比 Is 优先级低
    // C3 扩展 (ai/032): 账 #447 / §B219 —— `TypeOf x IsNot T` 同 binary `a IsNot b`, 在解析期脱糖成
    // `Not (TypeOf x Is T)`, 不加 AST 节点、不动语义层/发码层。理由与 binary IsNot
    // (parser_expr.cpp:265) 同形: 发码层 exprYieldsVbBoolean() 认 TypeOfExpr 为布尔
    // (cgen_expr.cpp:211), 于是 Not 走**逻辑**取反 (`(... != 0) ? 0 : -1`) 而非位取反。
    // 对 `TypeOf x Is Object` 那一位 (账 #446, 发 `(obj) != NULL`) 取反 ⇒
    // 活对象→False / Nothing→True, 正合 VB6 语义。
    bool negated = false;
    if (cur_.kind == TokenKind::IsNot) {
        negated = true;
        advance(); // consume 'IsNot'
    } else if (cur_.kind == TokenKind::Is || cur_.kind == TokenKind::IsKeyword) {
        // 词法器将Is输出为IsKeyword，两者都接受
        advance();
    } else {
        diag_.error(DiagnosticID::ParseExpectedToken, currentLoc(),
                    "expected 'Is' or 'IsNot' after 'TypeOf'");
    }
    auto typeTok = expectName("expected type name");
    // Fix 088: TypeOf obj Is ADODB.Recordset / VBMANLIB.Dictionary — 类型名可带
    // 库前缀 (点号限定). 此前只吃一个名字 token, 剩余的 ".Recordset" 会被
    // parsePostfix 挂到 TypeOfExpr 结果上, 生成 vb6_TypeOf(...,L"ADODB").Recordset
    // → C2224/C2039 (点号左侧非结构体 / 类型串不完整).
    std::string typeName = typeTok.text;
    while (cur_.kind == TokenKind::Dot) {
        advance(); // consume '.'
        // VB6 允许硬关键字作限定类型名组件: VB.Global / ADODB.Command / ADODB.Error.
        if (canBeName(cur_.kind) || (!cur_.text.empty() && cur_.kind != TokenKind::EndOfFile &&
                                     cur_.kind != TokenKind::NewLine && cur_.kind != TokenKind::Colon &&
                                     cur_.kind != TokenKind::LeftParen && cur_.kind != TokenKind::RightParen &&
                                     cur_.kind != TokenKind::Comma)) {
            typeName += "." + advance().text;
        } else {
            expectName("expected type name after '.'");
            break;
        }
    }
    auto e = std::make_unique<TypeOfExpr>(loc, std::move(obj), typeName);
    if (negated) {
        // 脱糖 Not(TypeOf x Is T) —— 与 binary IsNot (parser_expr.cpp:283) 同形
        return std::make_unique<UnaryExpr>(loc, UnaryOp::Not, std::move(e));
    }
    return e;
}

ExprPtr Parser::parseAddressOfExpr() {
    auto loc = currentLoc();
    advance(); // consume 'AddressOf'
    auto funcTok = expectName("expected function name after 'AddressOf'");
    return std::make_unique<AddressOfExpr>(loc, funcTok.text);
}

ExprPtr Parser::parseMeExpr() {
    auto loc = currentLoc();
    advance(); // consume 'Me'

    auto expr = std::make_unique<MeExpr>(loc);
    return parsePostfix(std::move(expr));
}

ExprPtr Parser::parseWithMemberExpr() {
    auto loc = currentLoc();
    advance(); // consume '.'
    // 与 parsePostfix Dot 分支一致：允许硬关键字作为成员名 (如 .Type, .Loop)
    std::string memberName;
    if (canBeName(cur_.kind)) {
        memberName = advance().text;
    } else if (!cur_.text.empty() && cur_.kind != TokenKind::EndOfFile &&
               cur_.kind != TokenKind::NewLine && cur_.kind != TokenKind::Colon &&
               cur_.kind != TokenKind::LeftParen && cur_.kind != TokenKind::RightParen &&
               cur_.kind != TokenKind::Comma) {
        memberName = advance().text;
    } else {
        diag_.error(DiagnosticID::ParseExpectedToken, currentLoc(),
            std::string("expected member name after '.' (got ") +
            Token::kindToString(cur_.kind) + ")");
        memberName = "?";
    }
    auto expr = std::make_unique<WithMemberExpr>(loc, memberName);
    return parsePostfix(std::move(expr));
}

} // namespace vb6c3
