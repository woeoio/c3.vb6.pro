#include "semantics/semantic_analyzer.hpp"
#include <algorithm>
#include <cctype>
#include <functional>
#include <tuple>
#include <initializer_list>
#include "semantics/semantic_analyzer_internal.h"

namespace vb6c3 {

// --- semantic_analyzer_register.cpp: 注册声明 (Pass 1): registerDecl / registerVariable / registerConstant ---


// ============================================================
// 注册声明 (Pass 1)
// ============================================================

void SemanticAnalyzer::registerDecl(Decl& decl) {
    switch (decl.kind) {
        case ASTNodeKind::SubDecl:
        case ASTNodeKind::FunctionDecl:
        case ASTNodeKind::PropertyDecl:
        case ASTNodeKind::DeclareDecl:
        case ASTNodeKind::EventDecl:
            dispatchDecl(decl, *this);
            break;
        case ASTNodeKind::TypeDecl:
        case ASTNodeKind::EnumDecl:
            // 已在 Fix 049 预扫描中注册 (VB6 允许类型声明位于使用之后)
            break;
        case ASTNodeKind::VariableDecl:
            registerVariable(static_cast<VariableDecl&>(decl));
            break;
        case ASTNodeKind::ConstDecl:
            registerConstant(static_cast<ConstDecl&>(decl));
            break;
        default:
            break;
    }
}

void SemanticAnalyzer::registerVariable(VariableDecl& decl) {
    auto sym = std::make_unique<Symbol>(
        SymbolKind::Variable, decl.name,
        resolveTypeOrDefault(decl.name, decl.asType.get()),
        decl.loc, decl.access
    );
    sym->isStatic = decl.isStatic;
    sym->isNewVar = decl.isNew;  // Fix 183: 记录 As New 标志, 供跨模块惰性实例化
    sym->isArray = !decl.dimensions.empty() || decl.isDynamicArray;
    sym->dimCount = (int32_t)decl.dimensions.size();  // P8.1: 多维数组维度数
    // P6.5: 记录WithEvents标志和源类名
    if (decl.isWithEvents) {
        sym->isWithEvents = true;
        if (decl.asType && decl.asType->kind == ASTNodeKind::SimpleTypeRef) {
            sym->withEventsSourceClass = static_cast<SimpleTypeRef*>(decl.asType.get())->name;
        }
    }
    // Fix 010r-11: 记录变量的声明类型名 (用于跨模块解析)
    // 当变量声明为 As ClassName 时，存储类名以便 consuming 模块的 cgen 能正确识别类实例变量
    if (decl.asType && decl.asType->kind == ASTNodeKind::SimpleTypeRef) {
        sym->variableTypeName = static_cast<SimpleTypeRef*>(decl.asType.get())->name;
        sym->srcTypeName = sym->variableTypeName;  // tB B08c
    }
    symTab_.define(std::move(sym));
}

void SemanticAnalyzer::preRegisterExternalPublicArray(
    const VariableDecl& decl, const std::string& sourceModule) {
    const std::string lower = Symbol::toLower(decl.name);
    if (symTab_.lookupModule(lower)) return;
    auto sym = std::make_unique<Symbol>(
        SymbolKind::Variable, decl.name,
        resolveTypeOrDefault(decl.name, decl.asType.get()),
        decl.loc, AccessLevel::Public
    );
    sym->isArray = !decl.dimensions.empty() || decl.isDynamicArray;
    sym->dimCount = (int32_t)decl.dimensions.size();
    if (decl.asType && decl.asType->kind == ASTNodeKind::SimpleTypeRef) {
        sym->variableTypeName = static_cast<SimpleTypeRef*>(decl.asType.get())->name;
        sym->srcTypeName = sym->variableTypeName;
    }
    sym->isExternal = true;
    sym->sourceModule = sourceModule;
    symTab_.defineExternal(std::move(sym));
}

void SemanticAnalyzer::registerConstant(ConstDecl& decl) {
    auto sym = std::make_unique<Symbol>(
        SymbolKind::Constant, decl.name,
        resolveTypeOrDefault(decl.name, decl.asType.get()),
        decl.loc, decl.access
    );

    // Fix 046: If no explicit As Type, reset to Unknown so value derivation
    // can infer the type from the literal value. Without this, resolveTypeOrDefault
    // returns Variant (default), and the "if (sym->type == Vb6Type::Unknown)" checks
    // in value derivation never fire, leaving all untyped constants as Variant.
    // This causes false-positive Variant detection in codegen (e.g., vb6_VariantToLong
    // wrapping integer constants like HWND_TOPMOST = -1, keybd_event keys = 18, etc.).
    if (!decl.asType && sym->type == Vb6Type::Variant) {
        sym->type = Vb6Type::Unknown;
    }

    // 如果有值表达式，推导常量类型
    if (decl.value) {
        // 简单的常量值推导 (从字面量)
        if (auto* lit = dynamic_cast<LiteralExpr*>(decl.value.get())) {
            sym->hasConstValue = true;
            switch (lit->literalKind) {
                case LiteralKind::Boolean:
                    sym->constType = Vb6Type::Boolean;
                    sym->constBoolValue = lit->boolValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Boolean;
                    break;
                case LiteralKind::Integer:
                    sym->constType = Vb6Type::Integer;
                    sym->constIntValue = lit->intValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Integer;
                    break;
                case LiteralKind::Long:
                    sym->constType = Vb6Type::Long;
                    sym->constIntValue = lit->longValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Long;
                    break;
                case LiteralKind::LongPtr:  // Fix 082: ^ 后缀
                    sym->constType = Vb6Type::LongPtr;
                    sym->constIntValue = lit->longValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::LongPtr;
                    break;
                case LiteralKind::Single:
                    sym->constType = Vb6Type::Single;
                    sym->constFloatValue = lit->floatValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Single;
                    break;
                case LiteralKind::Double:
                    sym->constType = Vb6Type::Double;
                    sym->constFloatValue = lit->doubleValue;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Double;
                    break;
                case LiteralKind::String:
                    sym->constType = Vb6Type::String;
                    // Strip outer quotes and fold VB6 "" escape (two quotes → one)
                    {
                        std::string cv = lit->rawText;
                        if (cv.size() >= 2 && cv.front() == '"' && cv.back() == '"') {
                            cv = cv.substr(1, cv.size() - 2);
                        }
                        std::string cvFolded;
                        cvFolded.reserve(cv.size());
                        for (size_t ci = 0; ci < cv.size(); ci++) {
                            if (cv[ci] == '"' && ci + 1 < cv.size() && cv[ci + 1] == '"') {
                                cvFolded += '"';
                                ci++;
                            } else {
                                cvFolded += cv[ci];
                            }
                        }
                        sym->constStringValue = cvFolded;
                    }
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::String;
                    break;
                default:
                    sym->constType = Vb6Type::Variant;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Variant;
                    break;
            }
        } else if (auto* ident = dynamic_cast<IdentifierExpr*>(decl.value.get())) {
            // Const值引用另一个符号 - Pass2处理
        } else if (auto* unary = dynamic_cast<UnaryExpr*>(decl.value.get())) {
            // 负数: -42 -> Long
            if (unary->op == UnaryOp::Negate) {
                if (auto* innerLit = dynamic_cast<LiteralExpr*>(unary->operand.get())) {
                    sym->hasConstValue = true;
                    if (innerLit->literalKind == LiteralKind::Long ||
                        innerLit->literalKind == LiteralKind::LongPtr) {
                        sym->constType = Vb6Type::Long;
                        sym->constIntValue = -innerLit->longValue;
                        if (sym->type == Vb6Type::Unknown)
                            sym->type = Vb6Type::Long;
                    } else if (innerLit->literalKind == LiteralKind::Integer) {
                        sym->constType = Vb6Type::Integer;
                        sym->constIntValue = -innerLit->intValue;
                        if (sym->type == Vb6Type::Unknown)
                            sym->type = Vb6Type::Integer;
                    }
                }
            }
        } else if (auto* bin43 = dynamic_cast<BinaryExpr*>(decl.value.get())) {
            // Task #38: 整型字面量的位运算常量 (GHND = GMEM_MOVEABLE Or GMEM_ZEROINIT)。
            // 此前 BinaryExpr 不推导 → sym->type 停留 Unknown → 兜底 Variant;
            // 而 cgen 把它折叠成 #define GHND (66) (int), 使用点按 Variant 解包 →
            // vb6_VariantToLong(66) C2440 (cDlg.cls GlobalAlloc/ChooseFont hGlobal)。
            // 对两侧可求值 (字面量/一元负号) 的 Or/And/Xor 直接算出结果, 推导 Long —
            // 与 cgen 的常量折叠同一口径, 使用点不再包 Variant 转换。
            std::function<bool(Expr*, int64_t*)> fold43 =
                [&](Expr* e, int64_t* out) -> bool {
                if (auto* lit = dynamic_cast<LiteralExpr*>(e)) {
                    if (lit->literalKind == LiteralKind::Integer) {
                        *out = lit->intValue; return true;
                    }
                    if (lit->literalKind == LiteralKind::Long
                        || lit->literalKind == LiteralKind::LongPtr) {
                        *out = lit->longValue; return true;
                    }
                    return false;
                }
                if (auto* un = dynamic_cast<UnaryExpr*>(e)) {
                    int64_t v = 0;
                    if (un->op == UnaryOp::Negate && fold43(un->operand.get(), &v)) {
                        *out = -v; return true;
                    }
                    return false;
                }
                // 常量引用: GHND = (GMEM_MOVEABLE Or GMEM_ZEROINIT) 的操作数是
                // 本模块已注册的 Const (registerConstant 顺序执行, GMEM_* 在前,
                // constIntValue 已就绪)。仅接受整型常量。
                if (auto* id = dynamic_cast<IdentifierExpr*>(e)) {
                    Symbol* cs = symTab_.lookup(id->name);
                    if (cs && cs->kind == SymbolKind::Constant && cs->hasConstValue
                        && (cs->constType == Vb6Type::Integer
                            || cs->constType == Vb6Type::Long
                            || cs->constType == Vb6Type::LongPtr
                            || cs->constType == Vb6Type::Byte
                            || cs->constType == Vb6Type::Boolean)) {
                        *out = cs->constIntValue; return true;
                    }
                    return false;
                }
                // b975: 嵌套的常量表达式 (三四个常量 Or 起来的 OFS_FILE_SAVE_FLAGS,
                // AnimatedChart modDialog.bas:66)。此前只折字面量/单常量, 左边一出现
                // BinaryExpr 就整体不折 ⇒ 该 Const 停在 Variant, 使用点 (.flags = 常量)
                // 被包成 vb6_VariantToLong(常量宏) → C2440 int→vb6_VARIANT。
                // 与下列 bin43 的运算符口径一致 (算术 + 位运算), 递归求值。
                if (auto* nb = dynamic_cast<BinaryExpr*>(e)) {
                    int64_t nl = 0, nr = 0;
                    if (!fold43(nb->left.get(), &nl) || !fold43(nb->right.get(), &nr))
                        return false;
                    switch (nb->op) {
                        case BinaryOp::Or:  *out = nl | nr; return true;
                        case BinaryOp::And: *out = nl & nr; return true;
                        case BinaryOp::Xor: *out = nl ^ nr; return true;
                        case BinaryOp::Add: *out = nl + nr; return true;
                        case BinaryOp::Sub: *out = nl - nr; return true;
                        case BinaryOp::Mul: *out = nl * nr; return true;
                        case BinaryOp::IntDiv:
                            if (nr == 0) return false;
                            *out = nl / nr; return true;
                        case BinaryOp::Mod:
                            if (nr == 0) return false;
                            *out = nl % nr; return true;
                        default: return false;
                    }
                }
                return false;
            };
            if (bin43->op == BinaryOp::Concat) {
                // 无 As 的字符串拼接常量 (APIBible: Private Const ANY_TYPE_CONVERT_PROMPT =
                // "..." & vbCrLf & ...). 必须推导为 String, 否则保留 Variant 并在 MsgBox
                // 实参处被错包成 vb6_VariantToString(...) (C2440 BSTR→vb6_VARIANT).
                std::function<bool(const Expr*)> strLike43 = [&](const Expr* e) -> bool {
                    if (!e) return false;
                    if (auto* lit = dynamic_cast<const LiteralExpr*>(e)) {
                        return lit->literalKind == LiteralKind::String;
                    }
                    if (auto* id = dynamic_cast<const IdentifierExpr*>(e)) {
                        std::string lname = Symbol::toLower(id->name);
                        if (lname == "vbcrlf" || lname == "vbcr" || lname == "vblf"
                            || lname == "vbtab" || lname == "vbnullstring"
                            || lname == "vbmnemoniconstants" || lname == "vbformfeed")
                            return true;
                        Symbol* cs = symTab_.lookup(id->name);
                        return cs && cs->kind == SymbolKind::Constant
                            && (cs->type == Vb6Type::String || cs->constType == Vb6Type::String);
                    }
                    if (auto* b = dynamic_cast<const BinaryExpr*>(e)) {
                        if (b->op == BinaryOp::Concat)
                            return strLike43(b->left.get()) || strLike43(b->right.get());
                    }
                    return false;
                };
                if (strLike43(bin43)) {
                    sym->constType = Vb6Type::String;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::String;
                }
            } else if (bin43->op == BinaryOp::Add || bin43->op == BinaryOp::Sub
                || bin43->op == BinaryOp::Mul || bin43->op == BinaryOp::IntDiv
                || bin43->op == BinaryOp::Mod) {
                // b954: 整型常量算术表达式（WMDG_NOTIFY = WM_USER + 20 等）。
                // 之前只折位运算，算术常量跨模块使用时 type 仍为 Variant，
                // 使用点会被错包成 vb6_VariantToLong(常量) / 常量本身。
                int64_t l43 = 0, r43 = 0;
                if (fold43(bin43->left.get(), &l43)
                    && fold43(bin43->right.get(), &r43)) {
                    if ((bin43->op == BinaryOp::IntDiv || bin43->op == BinaryOp::Mod)
                        && r43 == 0) {
                        // 除零交给运行期报错，常量不折叠。
                    } else {
                        int64_t v43 = 0;
                        switch (bin43->op) {
                            case BinaryOp::Add:    v43 = l43 + r43; break;
                            case BinaryOp::Sub:    v43 = l43 - r43; break;
                            case BinaryOp::Mul:    v43 = l43 * r43; break;
                            case BinaryOp::IntDiv: v43 = l43 / r43; break;
                            default:               v43 = l43 % r43; break;
                        }
                        sym->hasConstValue = true;
                        sym->constType = Vb6Type::Long;
                        sym->constIntValue = v43;
                        if (sym->type == Vb6Type::Unknown)
                            sym->type = Vb6Type::Long;
                    }
                }
            } else if (bin43->op == BinaryOp::Or || bin43->op == BinaryOp::And
                || bin43->op == BinaryOp::Xor) {
                int64_t l43 = 0, r43 = 0;
                if (fold43(bin43->left.get(), &l43)
                    && fold43(bin43->right.get(), &r43)) {
                    int64_t v43 = 0;
                    switch (bin43->op) {
                        case BinaryOp::Or:  v43 = l43 | r43; break;
                        case BinaryOp::And: v43 = l43 & r43; break;
                        default:            v43 = l43 ^ r43; break;
                    }
                    sym->hasConstValue = true;
                    sym->constType = Vb6Type::Long;
                    sym->constIntValue = v43;
                    if (sym->type == Vb6Type::Unknown)
                        sym->type = Vb6Type::Long;
                }
            }
        }
    }

    // 没有As Type部分且未推导出类型，默认Variant
    if (sym->type == Vb6Type::Unknown || sym->type == Vb6Type::Empty) {
        sym->type = Vb6Type::Variant;
    }

    symTab_.define(std::move(sym));
}
} // namespace vb6c3
