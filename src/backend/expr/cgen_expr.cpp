#include "backend/cgen.hpp"
#include "common/float_literal.hpp"
#include "common/int_literal.hpp"   // 账 #194: 整数字面量的单一出口
#include <algorithm>
#include <cctype>
#include <cstdint>
#include <iostream>
#include <functional>
#include <cstdio>
#include <iomanip>
#include <limits>
#include <locale>
#include <sstream>
#include "driver/detail/phase_timing.hpp"   // ai/030 续: emitExpr 累计统计

namespace vb6c3 {

// 浮点字面量的形状住在 common/float_literal.hpp (账 #188) —— 这里只是它的使用者。

// --- cgen_expr.cpp: emitExpr 分发 + 字面量/一元/字典访问/New/TypeOf/AddressOf/Me 表达式 ---

void CCodeGen::emitExpr(Expr& expr) {
    C3ScopeTimer _c3t(2);   // ai/030 续: emitExpr 累计统计 (slot 2)
    switch (expr.kind) {
        case ASTNodeKind::LiteralExpr:
            visit(static_cast<LiteralExpr&>(expr)); break;
        case ASTNodeKind::IdentifierExpr: {
            C3ScopeTimer _k(4);   // ai/030 续: 逐类自时 (ident)
            visit(static_cast<IdentifierExpr&>(expr)); break;
        }
        case ASTNodeKind::BinaryExpr: {
            C3ScopeTimer _k(7);   // ai/030 续: 逐类自时 (binary)
            visit(static_cast<BinaryExpr&>(expr)); break;
        }
        case ASTNodeKind::UnaryExpr:
            visit(static_cast<UnaryExpr&>(expr)); break;
        case ASTNodeKind::MemberAccessExpr: {
            C3ScopeTimer _k(5);   // ai/030 续: 逐类自时 (member)
            visit(static_cast<MemberAccessExpr&>(expr)); break;
        }
        case ASTNodeKind::DictionaryAccessExpr:
            visit(static_cast<DictionaryAccessExpr&>(expr)); break;
        case ASTNodeKind::IndexOrCallExpr: {
            C3ScopeTimer _k(6);   // ai/030 续: 逐类自时 (call)
            visit(static_cast<IndexOrCallExpr&>(expr)); break;
        }
        case ASTNodeKind::NewExpr:
            visit(static_cast<NewExpr&>(expr)); break;
        case ASTNodeKind::TypeOfExpr:
            visit(static_cast<TypeOfExpr&>(expr)); break;
        case ASTNodeKind::AddressOfExpr:
            visit(static_cast<AddressOfExpr&>(expr)); break;
        case ASTNodeKind::MeExpr:
            visit(static_cast<MeExpr&>(expr)); break;
        case ASTNodeKind::WithMemberExpr:
            visit(static_cast<WithMemberExpr&>(expr)); break;
        default:
            lastExpr_ = "/* unknown expr */";
            break;
    }
}

void CCodeGen::visit(LiteralExpr& node) {
    switch (node.literalKind) {
        case LiteralKind::Integer:
            lastExpr_ = intLiteralText(static_cast<int64_t>(node.intValue), false);
            break;
        case LiteralKind::Long:
            // 装不进 32 位的 Long 字面量必须补 LL: MSVC 的 long 是 32 位,
            // `2147483648L` 装不下会退成 unsigned long, 一元负号作用于无符号类型
            // (C4146), 值也就跟着错。规则收在 common/int_literal.hpp (账 #194)。
            lastExpr_ = intLiteralText(node.longValue, true);
            break;
        case LiteralKind::LongPtr:
            // Fix 082: VBA7 ^ 后缀. LongPtr 是平台相关宽度 (32 位机 4 字节, 64 位机 8 字节),
            // 与 Vb6Type::LongPtr -> intptr_t 的映射一致. 以十六进制无符号形式输出,
            // 避免十进制 INT64_MIN (-9223372036854775808) 因 C 中一元负作用于
            // INT64_MAX+1 而溢出 (只有 9223372036854775808ULL 才合法).
            {
                std::string t = node.rawText;
                if (!t.empty() && t.back() == '^') t.pop_back();
                if (t.size() >= 2 && t[0] == '&' && (t[1] == 'H' || t[1] == 'h')) {
                    lastExpr_ = "((intptr_t)0x" + t.substr(2) + "ULL)";
                } else if (t.size() >= 2 && t[0] == '&' && (t[1] == 'O' || t[1] == 'o')) {
                    lastExpr_ = "((intptr_t)0" + t.substr(2) + "ULL)";
                } else if (t.size() >= 2 && t[0] == '&' && (t[1] == 'B' || t[1] == 'b')) {
                    lastExpr_ = "((intptr_t)0b" + t.substr(2) + "ULL)";
                } else {
                    lastExpr_ = "((intptr_t)" + t + "ULL)";
                }
            }
            break;
        case LiteralKind::Single:
            lastExpr_ = floatSingleLiteral(node.floatValue, std::numeric_limits<float>::max_digits10);
            break;
        case LiteralKind::Double:
        case LiteralKind::Currency:
        case LiteralKind::Decimal:
            lastExpr_ = floatingLiteralText(node.doubleValue, std::numeric_limits<double>::max_digits10);
            break;
        case LiteralKind::String: {
            // VB6字符串 → C宽字符串字面量 L"..."
            // rawText包含引号, 需要strip
            std::string inner = node.rawText;
            if (inner.size() >= 2 && inner.front() == '"' && inner.back() == '"') {
                inner = inner.substr(1, inner.size() - 2);
            }
            // VB6的""转义折叠: 字符串内""表示一个双引号 → 折叠为单个"
            // 必须在C转义之前处理, 否则""会被错误转义为\""\""(两个引号)
            std::string folded;
            folded.reserve(inner.size());
            for (size_t k = 0; k < inner.size(); k++) {
                if (inner[k] == '"' && k + 1 < inner.size() && inner[k + 1] == '"') {
                    folded += '"';  // "" → "
                    k++;            // skip second "
                } else {
                    folded += inner[k];
                }
            }
            inner = folded;
            // C转义: " → \" , \ → \\ , 控制字符 → \n/\r/\t 等; 非ASCII字符→\xNNNN宽字符转义
            std::string escaped;
            escaped.reserve(inner.size() + 16);
            for (size_t j = 0; j < inner.size(); ) {
                unsigned char ch = (unsigned char)inner[j];
                if (ch == '"') {
                    escaped.push_back('\\'); escaped.push_back('"');
                    j++;
                } else if (ch == '\\') {
                    escaped += "\\\\";
                    j++;
                } else if (ch == '\n') {
                    escaped += "\\n";
                    j++;
                } else if (ch == '\r') {
                    escaped += "\\r";
                    j++;
                } else if (ch == '\t') {
                    escaped += "\\t";
                    j++;
                } else if (ch < 0x80) {
                    escaped += (char)ch;
                    j++;
                } else {
                    // Fix 021: UTF-8多字节解码 Unicode 码点
                    // 两处修复:
                    // (a) 4-byte UTF-8 lead byte 掩码错误: 原 (0xF8==0xF8) 匹配
                    //     11111xxx (0xF8-0xFF, 非法 UTF-8 字节), 应为 (0xF8==0xF0)
                    //     匹配 11110xxx (0xF0-0xF7, 4-byte UTF-8 lead).
                    // (b) \x%04X 在 C 中会被预处理器贪婪吃掉所有后续十六进制数字,
                    //     当 VB6 字符串的下一个 ASCII 字符恰好是数字/字母 (如 "第1条"
                    //     的 '1') 时, 拼成超长 hex escape 超出 wchar_t 范围 (16位)
                    //     -> MSVC C7744 转义序列超出范围.
                    //     改用 \u%04X (C99 universal character escape), 恰好消费 4 位,
                    //     后续 '1' 被视为独立字符. \u 不接受 0x00-0x9F 范围, 但本分支
                    //     只对 ch >= 0x80 调用, 多数为 CJK / 拉丁扩展 (>= 0xA0), 安全.
                    //     罕见字符 < 0xA0 (C1 控制字符) 不出现在 VB6 源码中.
                    uint32_t cp = 0;
                    int bytes = 0;
                    if ((ch & 0xE0) == 0xC0) { cp = ch & 0x1F; bytes = 2; }
                    else if ((ch & 0xF0) == 0xE0) { cp = ch & 0x0F; bytes = 3; }
                    else if ((ch & 0xF8) == 0xF0) { cp = ch & 0x07; bytes = 4; }
                    else { cp = ch; bytes = 1; }
                    for (int b = 1; b < bytes && j + b < inner.size(); b++) {
                        cp = (cp << 6) | ((unsigned char)inner[j + b] & 0x3F);
                    }
                    j += bytes;
                    char hex[16];
                    if (cp <= 0xFFFF) {
                        snprintf(hex, sizeof(hex), "\\u%04X", cp);
                    } else {
                        // Supplementary plane (cp > 0xFFFF, 如 emoji): 拆为 UTF-16
                        // surrogate pair 作为两个 wchar_t 输出. wchar_t 在 Windows
                        // 是 16 位, 单个 \u 无法直接表达.
                        uint32_t v = cp - 0x10000;
                        uint16_t hi = 0xD800 + (v >> 10);
                        uint16_t lo = 0xDC00 + (v & 0x3FF);
                        snprintf(hex, sizeof(hex), "\\u%04X\\u%04X", hi, lo);
                    }
                    escaped += hex;
                }
            }
            lastExpr_ = "vb6_BSTR_FromStr(L\"" + escaped + "\")";
            break;
        }
        case LiteralKind::Boolean:
            lastExpr_ = node.boolValue ? "(-1)" : "0";  // VB6: True=-1
            break;
        case LiteralKind::Nothing:
            lastExpr_ = "NULL";
            break;
        case LiteralKind::Empty:
            lastExpr_ = "vb6_VariantEmpty()";
            break;
        case LiteralKind::Null:
            lastExpr_ = "vb6_VariantNull()";
            break;
        case LiteralKind::Date:
            lastExpr_ = floatingLiteralText(node.doubleValue, std::numeric_limits<double>::max_digits10);  // OLE date as double
            break;
    }
}

// Fix 100: 比较类表达式 (及 TypeOf) 在生成码里落在 C 的 0/1 上, 而 VB6 布尔是
// -1/0. 对这类布尔结果直接按位取反 (C: ~) 只会得到 -1 (0 → ~0) 或 -2 (1 → ~1),
// 两者都非零 → `Not X Is Nothing` / `Not (a = b)` 恒为真.
// 实例: cHttpServer.StopMe 的 `If Not m_oServer Is Nothing Then m_oServer.CloseSck`
// 恒进分支, 对未赋值的 m_oServer 调用 CloseSck(NULL) → 释放对象时段错误.
static bool exprYieldsVbBoolean(const Expr& e) {
    switch (e.kind) {
        case ASTNodeKind::TypeOfExpr:
            return true;   // vb6_TypeOf() 返回 0/1
        case ASTNodeKind::BinaryExpr: {
            const auto& b = static_cast<const BinaryExpr&>(e);
            switch (b.op) {
                case BinaryOp::Eq:  case BinaryOp::Neq:
                case BinaryOp::Lt:  case BinaryOp::Gt:
                case BinaryOp::Le:  case BinaryOp::Ge:
                case BinaryOp::Like: case BinaryOp::Is:
                    return true;
                default:
                    return false;
            }
        }
        case ASTNodeKind::UnaryExpr:
            // 修正后 Not 自身产出标准 VB6 布尔 (-1/0), 嵌套 Not 同样按布尔处理
            return static_cast<const UnaryExpr&>(e).op == UnaryOp::Not;
        default:
            return false;
    }
}

void CCodeGen::visit(UnaryExpr& node) {
    emitExpr(*node.operand);
    if (isComMarker_) resolveComValue();
    std::string operand = std::move(lastExpr_);

    switch (node.op) {
        case UnaryOp::Negate:
            // §11.280 (第二百九十八刀): `-<静态 Object>` —— 真机 P333 C13：`n = 7: n = -lObj`
            // ⇒ **450** 且目标仍是 7。旧形是 `(-lObj)` ⇒ C2171（`-` 对 `void*` 非法）。
            // 正向证据与二元站同一条：名表里确实登记成 Object 的才接。
            if (node.operand && isObjectValueSlot(node.operand.get(), operand)) {
                lastExpr_ = "(-vb6_ObjectScalarDouble((void*)(" + operand + ")))";
                break;
            }
            // Fix 067: vb6_ComGetObjectProp 返回 void*, 不能直接取反
            if (operand.find("vb6_ComGetObjectProp(") == 0) {
                lastExpr_ = "(-(intptr_t)(" + operand + "))";
            } else if (operand.find("vb6_ComGetStringProp(") == 0) {
                // Fix 092r: COM 对象属性默认按字符串读取 (属性类型未知回退
                // BSTR) 且一元取负 → 生成 -BSTR (C2171). 改为按 Long 数值属性
                // 重读再取负. 例: QRCodegenResizePicture → -pPicture.Height.
                // substr 剥离 "vb6_ComGetStringProp(" 前缀, 保留 "obj, L\"Prop\""
                // 实参串给签名一致的 vb6_ComGetIntProp.
                std::string inner092r = operand.substr(std::strlen("vb6_ComGetStringProp("));
                if (!inner092r.empty() && inner092r.back() == ')') inner092r.pop_back();
                lastExpr_ = "(-vb6_ComGetIntProp(" + inner092r + "))";
            } else if (operand.find("vb6_VariantFromComResult(") == 0) {
                // Fix 092r: 晚绑定 COM 属性读取结果 (vb6_VARIANT) 取负 →
                // -(vb6_VARIANT) C2440. 先转数值再取负.
                lastExpr_ = "(-vb6_VariantToDouble(" + operand + "))";
            } else if (isVariantSlot(operand, node.operand.get())) {
                // C30-10 第四十五刀: `-<Variant>` —— VB6 子类型保持（-Integer→Integer、
                // -Long→Long、-Double→Double、-"x"→错误 13）。以前落到下面那条通用
                // `(-operand)`，而 operand 是整只 vb6_VARIANT 结构 ⇒ C2088「- 对于 struct
                // 非法」，用户真 VB6 日志的 E 段整整十行都因此编不过。
                lastExpr_ = "vb6_VarNegV(" + operand + ")";
            } else if (node.operand && inferExprType(*node.operand) == Vb6Type::String) {
                // C30-10 第五十三刀: `- "5"` / `- "x"` —— 串操作数不能直接取负（cl C2171：
                // `-` 对 BSTR 非法）。真 VB6 采集器 U 的读数: `-"5"` → Double -5、`-"x"` → 错误 13，
                // 所以先按串装箱（不拷、不动所有权），交给同一条 Variant 阶梅。
                lastExpr_ = "vb6_VarNegV(vb6_VariantString(" + operand + "))";
            } else if (node.operand
                       && (inferExprType(*node.operand) == Vb6Type::Byte
                           || inferExprType(*node.operand) == Vb6Type::Boolean)) {
                // C30-10 第五十三刀: `-CByte(5)` → **Integer** -5、`-CBool(True)` → **Integer** 1
                // （采集器 U 的 U01/U07）。以前按操作数自己的档装箱 ⇒ 17/Byte 251 与 11/Boolean True。
                lastExpr_ = "vb6_VariantInt((int16_t)(-(int32_t)(" + operand + ")))";
            } else {
                lastExpr_ = "(-" + operand + ")";
            }
            break;
        case UnaryOp::Not:
            // Fix 100: 布尔型操作数必须用逻辑取反 —— VB6 Not True = False(0),
            // 账 #305 第二百四十七刀: 裸晚绑定调用交回的是**堆上一枚 VARIANT 的指针** ——
            //   往下任何一条臂都是把它当数值截成 int32 再取反 = 恒非零 (在场/缺席两头一起答错,
            //   缺席那头条纯属巧合对)。这一档由 vb6_ComResultToNot 一次办完 (解引用 + 按档取
            //   值 + 收回那枚堆块), 且它问的是第二百四十四刀那位主人 cExprIsBareComResult,
            //   不在这里再抄一份前缀名单。放在最前: 上面那条布尔臂万一答真, 交回的也是指针截断。
            if (cExprIsBareComResult(operand)) {
                lastExpr_ = "vb6_ComResultToNot(" + operand + ")";
                break;
            }
            // §11.257 (第二百七十五刀): `Not <Null 能力操作数>` —— 真机 P283 G7
            // `Not (Trim(Null) = "")` 交回 **Null**（以前落到下面的 `!= 0 ? 0 : -1` ⇒ False）。
            // `vb6_VarNotV` 就是 VB6 的 Not(Variant)（Boolean 取逻辑非、Null 原样），共用它
            // 而不是再造一形：三值表只有一份主人，也不往发码里塞占位空盒。
            if (node.operand) {
                std::string notBox257 = nullGuardBoxV255(node.operand.get(), operand);
                if (!notBox257.empty()) {
                    lastExpr_ = "vb6_VarNotV(" + notBox257 + ")";
                    break;
                }
            }
            // Not False = True(-1). 理由见 exprYieldsVbBoolean() 注释.
            if (node.operand && exprYieldsVbBoolean(*node.operand)) {
                lastExpr_ = "((((int32_t)(" + operand + ")) != 0) ? 0 : -1)";
                break;
            }
            // Fix 039: VB6 Not = 位取反 (C: ~), cast to int32_t for non-integer
            // operands (double from vb6_Pow, pointer from BSTR/void*/SafeArray*)
            // Fix 039b: For Variant operands, use vb6_VariantToLong() instead.
            // Fix 161d: `Not <未登记控件属性>` —— 通用兜底读回的是 **指针**
            // (vb6_ComGetStringProp → wchar_t*), 下面那条 `(int32_t)(指针)` 就成了
            // "非空判定"(恒真), 而 VB6 的 Not 是逐位取反。实测 ppProgressCircular.pag:536
            //   If Not oPC.ShowAnimation Then
            // 生成 `(~(int32_t)(vb6_ComGetStringProp(me->oPC, L"ShowAnimation")))` ——
            // 与 Fix 092n(For)/092r(Negate) 同一族, 那两处当时各补一刀, Not 这刀漏了。
            // 口径照 092r: 认出指针返回函数就换**数值读**重来, 不做事后 cast。
            if (operand.find("vb6_ComGetStringProp(") == 0) {
                std::string innerNot = operand.substr(std::strlen("vb6_ComGetStringProp("));
                if (!innerNot.empty() && innerNot.back() == ')') innerNot.pop_back();
                // 数值属性读回 int32_t: ~(-1)=0(True→False), ~0=-1(False→True), 正是 VB6 语义
                lastExpr_ = "(~vb6_ComGetIntProp(" + innerNot + "))";
                break;
            }
            if (operand.find("vb6_ComGetObjectProp(") == 0) {
                // 对象指针不能按整数逐位取反 (void* → int32_t 是截断): 退化成非空判定,
                // 至少类型安全、不把指针当数值。VB6 里 `Not <对象>` 本身是类型错。
                lastExpr_ = "(((intptr_t)(" + operand + ") != 0) ? 0 : -1)";
                break;
            }
            if (isVariantSlot(operand, nullptr)) {  // P1.3: ast 不可得 (operand 距 emitExpr 超 5 行)
                // C30-10 第五十三刀: `Not <Variant>` 走运行时阶梅（Boolean 逻辑非、Byte/Integer/Long
                // 位非并保档、Single/Double/Currency/Date 先 CLng 再位非得 Long、Empty→Integer -1、
                // Null 原样）—— 真 VB6 采集器 U 的 C 段 14 行读数。以前一律
                // `(~vb6_VariantToLong(...))` ⇒ N03 答 Long -201 而 VB6 是 Byte 55。
                lastExpr_ = "vb6_VarNotV(" + operand + ")";
            } else if (node.operand && inferExprType(*node.operand) == Vb6Type::Byte) {
                // C30-10 第五十三刀: `Not CByte(200)` → **Byte 55**（采集器 U 的 N03），即 8 位位非保档。
                lastExpr_ = "vb6_VariantByte((uint8_t)(~(uint32_t)(" + operand + ") & 0xFFu))";
            } else if (node.operand && inferExprType(*node.operand) == Vb6Type::String) {
                // C30-10 第五十三刀: `Not "5"` → Long -6（N12）。以前落到 `~(int32_t)(BSTR)` = 把指针
                // 按位取反（实测 -636494793）。按串装箱后交给 Variant 阶梅。
                lastExpr_ = "vb6_VarNotV(vb6_VariantString(" + operand + "))";
            } else if (node.operand
                       && (inferExprType(*node.operand) == Vb6Type::Single
                           || inferExprType(*node.operand) == Vb6Type::Double
                           || inferExprType(*node.operand) == Vb6Type::Currency
                           || inferExprType(*node.operand) == Vb6Type::Date)) {
                // C30-10 第五十三刀: `Not CSng(1.5)` / `Not CDbl(1.7)` / `Not CCur(2.5)` /
                // `Not CDate(#1/2/2000#)` 都是 **Long**，且先按 VB6 的银行家舍入取整再位非
                // （采集器 U 的 N06/N07 = -3、N08 = -3、N09 = -36528）。
                // 以前落到 `~(int32_t)operand` ⇒ 截断：`Not CSng(1.5)` 答 -2（VB6 是 -3）。
                lastExpr_ = "vb6_VariantLong(~vb6_CLng((double)(" + operand + ")))";
            } else if (node.operand && node.operand->kind == ASTNodeKind::IdentifierExpr) {
                auto& ident = static_cast<IdentifierExpr&>(*node.operand);
                std::string lower = ident.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownVariantVars_.count(lower)) {
                    lastExpr_ = "vb6_VarNotV(" + operand + ")";
                } else {
                    lastExpr_ = "(~(int32_t)(" + operand + "))";
                }
            } else {
                lastExpr_ = "(~(int32_t)(" + operand + "))";
            }
            break;
    }
}

void CCodeGen::visit(DictionaryAccessExpr& node) {
    emitExpr(*node.object);
    std::string obj = std::move(lastExpr_);
    // obj!key → 字典访问, 暂用函数调用
    lastExpr_ = "vb6_DictAccess(" + obj + ", L\"" + node.key + "\")";
}

void CCodeGen::visit(NewExpr& node) {
    // 查找是否为本工程内的类模块
    std::string clsLower = node.className;
    std::transform(clsLower.begin(), clsLower.end(), clsLower.begin(), ::tolower);

    // 尝试在符号表中查找类符号
    // Fix 102: 用 lookupModuleDotted 而非裸 lookupModule —— 源码里的早绑定类型常写
    // 「类型库名.coclass名」(WinHttp.WinHttpRequest / Scripting.Dictionary / ADODB.Stream),
    // 而类型库解析后 coclass 是按**裸名**(WinHttpRequest / Dictionary) 登记的.
    // 裸 lookupModule 按全名查 key "winhttp.winhttprequest" 必然落空 → 落下方 else 分支,
    // 把源码限定名当 ProgID 传给 vb6_NewObject → 运行期 CLSIDFromProgID 失败 → 429
    // (WinHttp 只注册了版本化的 "WinHttp.WinHttpRequest.5.1", 裸名无注册, 实测
    // CLSIDFromProgID("WinHttp.WinHttpRequest") = 0x800401F3).
    // 修好后命中 ComClass 分支, 用类型库 ProgIDFromCLSID 反查到的真实 ProgID.
    // 与 cgen_with.cpp 的 NewExpr 处理 (lookupModuleDotted) 及声明路径
    // (cgen_decl_var.cpp:198 knownTypedComVars_ 注册) 保持一致.
    auto* clsSym = lookupTypeQualified(node.className);
    if (clsSym && clsSym->kind == SymbolKind::Class) {
        // 本工程类: 调用类工厂函数。
        // ai/084c: 带实参 → _NewParams(实参) (语义层已按 ctorParams_ 校验元数,
        // 工厂与原型在类模块 .c/.h 成对生成); 无实参走 _New() 默认值路径。
        std::string clsStruct = "vb6_cls_" + cIdent(clsSym->name);
        if (!node.args.empty()) {
            std::vector<std::string> emitted;
            for (auto& a : node.args) {
                emitExpr(*a);
                emitted.push_back(std::move(lastExpr_));
            }
            std::string joined;
            for (auto& e : emitted) {
                if (!joined.empty()) joined += ", ";
                joined += e;
            }
            lastExpr_ = "(" + clsStruct + "_NewParams(" + joined + "))";
        } else {
            lastExpr_ = "(" + clsStruct + "_New())";
        }
    } else if (clsSym && clsSym->kind == SymbolKind::ComClass) {
        // P24-11: COM early-bound class: use real ProgID from TypeLib, not the raw class name
        std::string progId = clsSym->comProgId.empty() ? node.className : clsSym->comProgId;
        // Fix 177b: coclass 被本工程同名类遮蔽时, 创建点改走工程类工厂 + IDispatch 包装
        // 第403格: 但**显式限定名** (`New Scripting.Dictionary`) 不能这样改 —— 它的语义
        // 就是外部类型库对象; 同名工程类只是名字撞车。否则 comNewExprFor 又按类名
        // 折回工程类工厂 -> `New Scripting.Dictionary` 无限递归。
        if (node.className.find('.') != std::string::npos) {
            // 只在**确有同名工程类**时绕开折返; 无冲突时保持原发码 (ProgID),
            // 避免无谓的形状漂移 (tests/dict_native/NewBind.bas)。
            std::string projNew = comNewExprFor(clsSym);
            if (!projNew.empty()) {
                if (!clsSym->comClsidStr.empty()) {
                    lastExpr_ = "(void*)vb6_NewObjectClsid(L\"" + clsSym->comClsidStr +
                                "\", L\"" + clsSym->name + "\")";
                } else {
                    lastExpr_ = "(void*)vb6_NewObject(L\"" + progId + "\")";
                }
            } else {
                lastExpr_ = "(void*)vb6_NewObject(L\"" + progId + "\")";
            }
        } else {
            // 统一走 comNewObjectExpr: `Set x = New <coclass>` 与 `Dim x As New <coclass>`
            // 同口径（有 coclass CLSID 时发 vb6_NewObjectClsid）。否则 typelib 合成的
            // ProgID（如 QuartzTypeLib.FilgraphManager）未注册时会误报 429。
            std::string newExpr = comNewObjectExpr(clsSym);
            lastExpr_ = newExpr.empty() ? ("(void*)vb6_NewObject(L\"" + progId + "\")") : newExpr;
        }
    } else {
        // Fix <vbeclipse>: 名字在本模块符号表里既不是 Class 也不是 ComClass —— 最常见的
        // 是类型名被**同名形参/局部变量遮蔽**, 或跨模块注入没覆盖到: ucPerspective.ctl
        //   Public Sub AddView(ByVal ViewId As String, ByRef View As Object)
        //       Dim l_View As View           ' ← "View" 是类 (Fix <vbeclipse>-3 已按类处理)
        //       Set l_View = New View        ' ← 这里的 "View" 命中的是形参符号
        //   End Sub
        // 工程级类名表不受遮蔽 → 有同名类模块就发它的类工厂.
        //
        // Fix <vbeclipse>-4: **发原生实例, 不再自己包 IDispatch**。
        // 原先这里发 vb6_ComPackVB6InstanceRaw(<类>, <类>_New()) —— 那是 VARIANT*
        // (只适合当 COM 实参), 理由写的是"落到本分支说明语境是 void*/Object/Variant"。
        // 该前提不成立: 类型名查不到也可能只是遮蔽/未注入, 此时变量本身已被
        // Fix <vbeclipse>-3 声明成 vb6_cls_<C>*, 于是
        //   l_View = vb6_ComPackVB6InstanceRaw("View", vb6_cls_View_New());
        // 把 VARIANT* 塞进 vb6_cls_View* → 之后按类结构体解引用 (%p=0 实测 l_View=NULL,
        // 因为类未登记 coclass 时该包装返回 NULL) → vb6_List_Add 内 vb6_List_Contains(NULL)
        // 读 0xc 崩。包装是**消费方**的职责, 各消费点已有专门机制:
        //   - Set <void*/Object 目标>   → set_rhs.inc Fix 179a 包成 IDispatch
        //   - Set <Variant 目标>       → vb6_VariantFromValue _Generic 包装
        //   - Set <typed 工程类目标>    → 裸指针直赋
        // 与上方 Class 分支同形 (原生实例) 即处处正确。
        // 账 #305 第三百三十一刀: New <工程窗体> —— C3 的窗体默认实例是单例
        // (vb6_form_hwnd_<F>() 访问器, 首次引用即隐式 Load), 与 setlet_set_prop 的
        // `Set <窗体名> = New <窗体名>` no-op 同一模型。此前落到下面的
        // vb6_NewObject(L"frmMain") → 运行期 CLSIDFromProgID 必失败 (429), GUISample
        // Module1 Sub Main 的 `Set fMainForm = New frmMain` 直接炸。
        if (knownFormModuleNames_.count(clsLower)) {
            lastExpr_ = "(void*)vb6_form_hwnd_" + cIdent(node.className) + "()";
            return;
        }
        const std::string projClsNew = projectClassNameOf(node.className);
        if (!projClsNew.empty()) {
            std::string clsStructNew = "vb6_cls_" + cIdent(projClsNew);
            std::string innerNew;
            if (!node.args.empty()) {
                std::vector<std::string> emittedNew;
                for (auto& a : node.args) {
                    emitExpr(*a);
                    emittedNew.push_back(std::move(lastExpr_));
                }
                std::string joinedNew;
                for (auto& e : emittedNew) {
                    if (!joinedNew.empty()) joinedNew += ", ";
                    joinedNew += e;
                }
                innerNew = clsStructNew + "_NewParams(" + joinedNew + ")";
            } else {
                innerNew = clsStructNew + "_New()";
            }
            lastExpr_ = "(" + innerNew + ")";
        } else {
            // 外部/COM对象: 回退到运行时
            lastExpr_ = "vb6_NewObject(L\"" + node.className + "\")";
        }
    }
}

void CCodeGen::visit(TypeOfExpr& node) {
    emitExpr(*node.object);
    // 账 #257: 操作数是**成员访问**时, emitExpr 走 COM marker 那条路 —— lastExpr_ 只是
    // "基对象"串 (实测 `TypeOf o.Parent Is VB.MDIForm` 得 obj="o"), 真值必须在这里
    // 用 resolveComValue 收口。不收口的话外层会用 marker 发成一次属性读
    // (vb6_ComGetIntProp(o, L"Parent")), 把已写进 lastExpr_ 的 vb6_TypeOf(…) 整个盖掉
    // ⇒ 类型测试**静默消失**, 退化成"读 .Parent 当布尔" (StatusBar.ctl:506 的崩点)。
    // 要的是**对象指针**, 所以按 "Object" 档解 (cgen_util_com.cpp:348 → vb6_ComGetObjectProp)。
    std::string obj = isComMarker_ ? resolveComValue("Object") : std::move(lastExpr_);
    // tB Interface B06a: TypeOf x Is <新式接口> → 真 QueryInterface，经 RTL 的
    // vb6_IfaceSupports（QI 成功后立刻 Release，净效果只回答"支持不支持"）。
    // 左侧只认接口变量：类变量/COM 变量的 TypeOf 仍走 vb6_TypeOf 老路 —— 那个桩
    // 在 vb6rtl_conv.c 里恒返 0（既有工程的 TypeOf x Is <类> 一直恒假），改它是
    // 行为变更，另批处理，本批刻意不碰。
    if (const IfaceView* ivt = ivLookupIface(node.typeName)) {
        std::string objLower = obj;
        std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
        auto itClsTof = knownClassVars_.find(objLower);
        if (itClsTof != knownClassVars_.end()) {
            // 类变量的动态类型恒等于声明类型 → 静态 IID 归属判定即可（按类导出的
            // vb6_iv_test_iid_<C>，见 cgen_iface_vtbl.cpp），不需要减 offsetof，也就
            // 不会要求"这个类恰好实现了该接口"才编译得过（不实现时必须老实返回 False）。
            lastExpr_ = "vb6_iv_test_iid_" + cIdent(itClsTof->second) + "(" + obj + ", vb6_iv_iid_" +
                        cIdent(ivt->name) + ")";
            return;
        }
        if (!knownIvrefVars_.count(objLower)) {
            diag_.error(DiagnosticID::CodeGenUnsupportedFeature, node.loc,
                "TypeOf ... Is " + node.typeName + " needs an interface variable or a project"
                " class variable on the left side (tB Interface " + ivt->name + ")");
            lastExpr_ = "0";
            return;
        }
        lastExpr_ = "vb6_IfaceSupports(" + obj + ", vb6_iv_iid_" + cIdent(ivt->name) + ")";
        return;
    }
    // Fix 193: `TypeOf lhs Is <项目类>` —— 老路那一支 `vb6_TypeOf` 是**恒返 0 的桩**
    // (vb6rtl_conv.c: 注释写着"简化版, 始终返回 False"), 于是项目类这一位一直答"否"
    // (`TypeOf raw Is ShapeAct` 也 False, 与 CoClass 无关)。改成编译期按
    // **声明类 + 祖先链**判定: 声明类 D 的 chain (自根到叶, 末位是自身) 含目标类 → 真。
    //
    // 为什么是静态判定而不是运行时 RTTI: 项目类没有通用的运行时类型标记 ——
    // `__cvtbl` 只在**有虚槽**的类上生成 (cgen_inherit.cpp: "无虚槽的类连字段都不加 →
    // 零新语法逐字节不变"), 拿它当 RTTI 覆盖面不均; 给所有类加类型字段则要动
    // 每个类的结构体布局 (022 线有逐字节护栏), 代价与收益不成比例。
    //
    // 残留边界 (登记, 不静默): `Dim b As InhBase : Set b = New InhDerived` 之后
    // `TypeOf b Is InhDerived` 按声明类型答"否", 而 VB6 按实际类型答"是"。
    // 这是**假阴性**, 与改前恒假同向, 不会把原本对的翻成错的。
    if (node.object) {
        const Symbol* tofSym = lookupTypeSymbol(node.typeName);
        if (tofSym && tofSym->kind == SymbolKind::Class) {
            std::string declCls = inferClassTypeOfExpr(*node.object);
            if (!declCls.empty()) {
                const std::string want = Symbol::toLower(tofSym->name);
                bool isA = (Symbol::toLower(declCls) == want);
                if (!isA) {
                    if (const ClassChainView* cvD = classViewByName(declCls)) {
                        for (const auto& k : cvD->chain) {
                            if (k == want) { isA = true; break; }
                        }
                    }
                }
                // Nothing 不匹配任何类型 (VB6 语义) → 真也要判空, 不能发常量 1。
                // 假那一支用逗号表达式保留 obj 的求值 (副作用), 不是裸 0。
                lastExpr_ = isA ? ("(" + obj + ") != NULL") : ("(" + obj + ", 0)");
                return;
            }
        }
    }
    // 账 #446（§B218）: `TypeOf x Is <非项目类>` 这一位**恒答"否"** —— 走到这里 = 目标
    // 不是项目类（Fix 193 那条 `return` 拦的是项目类），于是落到下面 `vb6_TypeOf(obj, L"...")`，
    // 而那个出口是 vb6rtl_conv.c 里**恒返 0 的桩**（注释自写「简化版: 始终返回 False」）⇒
    // `TypeOf x Is Object` 也被答成"否"。语料里**真的会被走到**：`Common.bas` 的
    // `TypeOf .ParentControls(0) Is VB.VBControlExtender`、`TypeOf Form Is VB.MDIForm`、
    // `cTT.cls` 的 `TypeOf ParentControl Is TextBox`，以及 `If TypeOf v Is Object Then` 惯用写法。
    // 本机实测（尺 `.build/output/_tmp/tofx`）：`Set d = CreateObject("Scripting.Dictionary")`
    // 后 `TypeOf d Is Object` 交 False，而 VB6 为真。
    //
    // 这一刀只修**判得了**的那一位：`Object` 是基类 ⇒ `TypeOf x Is Object` ≡ x 是活的对象引用
    // （Nothing 不匹配任何类型，包括 Object —— 与 P4 实测一致）。判据与上面项目类那一支同形
    // `(obj) != NULL`；不命中仍走下面 `vb6_TypeOf` 老路。
    // ⚠ **不要顺手扩到 String/Integer/Long/Date/Control**：前四个要按实体的运行时类型判
    // （Variant 装箱那一层），后一个要控件的运行时类型标识 —— 都不是「判一下非空」能盖的。
    if (Symbol::toLower(node.typeName) == "object") {
        lastExpr_ = "(" + obj + ") != NULL";
        return;
    }
    // Fix 040b: vb6_TypeOf expects void* (IDispatch*). If the operand is a
    // Variant (vb6_VARIANT struct), extract the object pointer first.
    if (isVariantSlot(obj, nullptr)) {  // P1.3: ast 不可得 (obj 距 emitExpr 超 5 行)
        obj = "vb6_VariantToObjectVal(" + obj + ")";
    } else if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& ident = static_cast<IdentifierExpr&>(*node.object);
        std::string lower = ident.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownVariantVars_.count(lower)) {
            obj = "vb6_VariantToObjectVal(" + obj + ")";
        }
    }
    // 账 #305 §11.103 (第一百二十一... 刀): 项目类 + 声明类**推不出**那一格。
    // 走到这里 = 目标是项目类, 但左侧是 Object / Variant 槽 (或 ByVal Object 形参),
    // `inferClassTypeOfExpr` 无从答声明类 ⇒ 以前落下面 `vb6_TypeOf` 的恒假桩。
    // 实测 (尺 .temp/k121/typeprobe): `Set o = <TofC 实例>` 之后 `TypeOf o Is TofC`
    // 答 False, 而 VB6 答 True; 同一枚对象的 `TypeName(o)` 却已经答 "TofC" ——
    // 身份不是没有, 只是没人去问。改问**同一位主人**: vb6_TypeOfProject 只按
    // 包装器自报类名 (vb6_ComObject_ClassNameA) 与工程类反查表 (vb6_FindProjectClassDesc)
    // 正面命中, 其余一律 0 ⇒ 非包装器 / 外部 IDispatch 的读数与改前一字不差。
    // 残留边界 (与 Fix 193 同向的假阴性): 真实类型是派生类、目标写基类名时仍答 False。
    if (node.object) {
        const Symbol* tofSymRt = lookupTypeSymbol(node.typeName);
        if (tofSymRt && tofSymRt->kind == SymbolKind::Class) {
            lastExpr_ = "vb6_TypeOfProject(" + obj + ", L\"" + tofSymRt->name + "\")";
            return;
        }
    }
    lastExpr_ = "vb6_TypeOf(" + obj + ", L\"" + node.typeName + "\")";
}

void CCodeGen::visit(AddressOfExpr& node) {
    // Delegate (tB 扩展): 已绑定的 AddressOf 产出调用桩地址 (与 decl pass 的
    // 原型/定义同名), 而非裸过程地址 — 约定转换与签名匹配都收敛在桩上.
    if (!node.delegateTypeName.empty()) {
        std::string fn = node.funcName;
        size_t dot = fn.find('.');
        if (dot != std::string::npos) fn = fn.substr(dot + 1);
        lastExpr_ = "(intptr_t)" + delegateThunkName(node.delegateTypeName, fn)
                    + ovlCSuffixFromKey(node.funcOvlSuffix);
        return;
    }
    // Fix 086: AddressOf 跨模块函数解析. VB6 里 AddressOf DelayTimerProc 的
    // 目标可能定义在其他模块 (mDelay.DelayTimerProc), 或显式模块限定
    // (AddressOf ToolsTimer.TimerProc). 此前固定用当前模块前缀+Private,
    // 生成不存在的 vb6_<本模块>_<函数> → C2065/C2129.
    std::string fnName = node.funcName;
    size_t dot = fnName.find('.');
    if (dot != std::string::npos) fnName = fnName.substr(dot + 1);
    Symbol* aoSym = symTab_.lookupModule(fnName);
    if (!aoSym) aoSym = symTab_.lookup(fnName);
    if (aoSym && (aoSym->kind == SymbolKind::Sub || aoSym->kind == SymbolKind::Function)
        && aoSym->isExternal && !aoSym->sourceModule.empty()) {
        // 账 #184: 被取址过的过程交**桩**地址 (x86 下 OS/COM 按 __stdcall 回调)。
        lastExpr_ = "(void*)" + addressOfTargetCName(
                        aoSym, cProcName(fnName, aoSym->access, aoSym->sourceModule));
        return;
    }
    // 账 #184: 本模块自有的过程同样走这一处口径 (标记在定义模块的符号上)。
    {
        Symbol* selfSym = symTab_.lookupModule(node.funcName);
        std::string base = cProcName(node.funcName, AccessLevel::Private);
        lastExpr_ = "(void*)" + addressOfTargetCName(selfSym, base);
    }
}

void CCodeGen::visit(MeExpr& node) {
    // 类模块中: me 是方法参数
    if (isClassModule_) {
        lastExpr_ = "me";
    } else if (isFormModule_ && !knownFormName_.empty()) {
        // 窗体模块: Me => vb6_hwnd_<FormName> (保持原始大小写)
        auto it = knownFormControlOriginalNames_.find(knownFormName_);
        if (it != knownFormControlOriginalNames_.end()) {
            lastExpr_ = "vb6_hwnd_" + cIdent(it->second);
        } else {
            lastExpr_ = "vb6_hwnd_" + moduleName_;
        }
    } else {
        lastExpr_ = "vb6_Me";
    }
}

} // namespace vb6c3
