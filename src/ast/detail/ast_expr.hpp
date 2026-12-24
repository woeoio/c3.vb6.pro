#pragma once
// ast_expr.hpp - 第七节 表达式节点
// 由 src/ast/ast.hpp 拆出（2026-09-17），内容与原文件对应区间逐字节相同。

#include "ast/detail/ast_base.hpp"

namespace vb6c3 {

// ============================================================
// 第七节 表达式节点
// ============================================================

class Expr : public ASTNode {
public:
    // 账 #305 第四百卅十一刀 (#1): 该表达式是否被**圆括号**直接裹住（`(x)` 分组 / VB6
    // 裸语句 `SubName (arg)` 使实参按表达式求值）。ByRef 形参收到被括号裹的可寻址实参时，
    // 应传**副本地址** `&(T){x}`（调用方变量不被回写）而非 `&x`。默认 false ⇒ 其余零影响。
    bool parenthesized = false;
    Expr(ASTNodeKind k, SourceLocation loc) : ASTNode(k, loc) {}
};

// 二元表达式: a + b, x And y 等
class BinaryExpr : public Expr {
public:
    BinaryOp op;
    ExprPtr left;
    ExprPtr right;

    BinaryExpr(SourceLocation loc, BinaryOp op, ExprPtr l, ExprPtr r)
        : Expr(ASTNodeKind::BinaryExpr, loc),
          op(op), left(std::move(l)), right(std::move(r)) {}
};

// 一元表达式: -x, Not y
class UnaryExpr : public Expr {
public:
    UnaryOp op;
    ExprPtr operand;

    UnaryExpr(SourceLocation loc, UnaryOp op, ExprPtr operand)
        : Expr(ASTNodeKind::UnaryExpr, loc),
          op(op), operand(std::move(operand)) {}
};

// 字面量: 42, 3.14#, "hello", #1/1/2026#, True, Nothing 等
class LiteralExpr : public Expr {
public:
    LiteralKind literalKind;
    std::string rawText;  // 原始文本 (保留用户写法)
    // C30-10 第三十三刀: 这枚字面量在 VB6 里是不是 **Integer** 档 —— 由 lexer 的
    // `Token::radixInt16` 原样带过来 (只有无后缀 `&H` 且位宽 <= 0xFFFF 那一形会置位)。
    // 只给装箱站问 (isNarrowIntExpr); 不进 inferExprType。
    bool radixInt16 = false;
    union {
        int32_t intValue = 0;
        int64_t longValue;
        float floatValue;
        double doubleValue;
        bool boolValue;
    };

    LiteralExpr(SourceLocation loc, LiteralKind k, std::string raw)
        : Expr(ASTNodeKind::LiteralExpr, loc),
          // 账 #172: 联合体**整体**清零。原来只写 intValue(0) —— 那清了 4 个字节，
          // 而 Date/Double 走的是 8 字节的 doubleValue，高 4 字节从没人写过
          // ⇒ Debug 下恰好读到 0、Release/带 /RTCu 的构建读到垃圾（#1/1/1900# 发成
          // -6.277e+66）。清零不等于「算对了」，值要由 parser 折进来。
          literalKind(k), rawText(std::move(raw)), doubleValue(0) {}
};

// 标识符: x, MyVar, [带空格的名称]
class IdentifierExpr : public Expr {
public:
    std::string name;        // 标识符名称 (保留原始大小写)
    bool bracketed = false;  // 是否使用方括号 [name]

    IdentifierExpr(SourceLocation loc, std::string n, bool br = false)
        : Expr(ASTNodeKind::IdentifierExpr, loc),
          name(std::move(n)), bracketed(br) {}
};

// 成员访问: obj.member
class MemberAccessExpr : public Expr {
public:
    ExprPtr object;
    std::string memberName;

    MemberAccessExpr(SourceLocation loc, ExprPtr obj, std::string member)
        : Expr(ASTNodeKind::MemberAccessExpr, loc),
          object(std::move(obj)), memberName(std::move(member)) {}
};

// 字典访问: obj!key (等价于 obj.Fields("key"))
class DictionaryAccessExpr : public Expr {
public:
    ExprPtr object;
    std::string key;

    DictionaryAccessExpr(SourceLocation loc, ExprPtr obj, std::string k)
        : Expr(ASTNodeKind::DictionaryAccessExpr, loc),
          object(std::move(obj)), key(std::move(k)) {}
};

// 命名参数
struct NamedArg {
    std::string name;   // 参数名
    ExprPtr value;      // 参数值
};

// 索引/调用: arr(i), func(x, y), call with named args
// VB6 在解析阶段不区分数组索引和函数调用, 统一为此节点
class IndexOrCallExpr : public Expr {
public:
    ExprPtr callee;                    // 被调用者 (IdentifierExpr 或 MemberAccessExpr)
    std::vector<ExprPtr> positional;   // 位置参数
    std::vector<NamedArg> named;       // 命名参数
    std::set<size_t> byvalOverrides;  // Fix 072: ByVal 覆盖的参数索引 (VB6 允许 ByVal x 覆盖 ByRef 声明)
    std::set<size_t> omittedArgs;     // Fix 142: 省略的位置实参索引 (VB6 a, , b) — 保留槽位, 代码生成按缺省值/IsMissing 处理
    // Delegate 直调: op(5, 6) 中 op 是 As <Delegate> 变量. 语义层识别并标记,
    // cgen 按委托签名的函数指针强转调用 (isDelegateCall=true 时 delegateTypeName 有效).
    bool isDelegateCall = false;
    std::string delegateTypeName;
    // 重载选择结果 (O2): 语义层 resolveOverload 选定的变体键后缀
    // ("" = 裸键 head / 非重载, 零改动; 否则 "$ov$<fp>", cgen 据此定形 C 名与形参表).
    std::string calleeOvlSuffix;
    // 账 #232④: `Line -(x, y)` —— **起点省略**那一形 (VB6: 从 CurrentX/CurrentY 起笔)。
    // 为什么必须是语法事实而不是发码侧按实参个数猜: 起点省略 + 可选 color/style 时
    // 实参个数与「起点终点都给」那一形撞车 (2 坐标 + color + style = 4 格 = 4 格坐标),
    // 按个数分派必然把 color/style 读成第二点的两格。只有 parser 知道源码里那个 `-`
    // 之后**没有** `(x1,y1)`。
    bool canvasStartOmitted = false;
    // 账 #232⑥: `Step` 前缀 —— VB6 里坐标相对 CurrentX/CurrentY（`PSet Step (x,y)` /
    // `Line [Step] (x1,y1) [Step] -(x2,y2)` / `Circle Step (x,y), r`）。**Line 的两个点各有一格**
    // Step，所以分两枚；其余动词只有第一格。
    // 为什么必须是语法事实而不是发码侧猜: `Step` 与不带 Step 走的是**同一串实参**（坐标个数一样），
    // 差别只有「相对/绝对」，发码侧看不到，只能由 parser 在**消费掉那枚 token 的那一刻**记下。
    bool canvasStep1 = false;
    bool canvasStep2 = false;
    // 账 b737: `Call Me.Scale(a, b, c, d)` —— 真 VB6 **收它**，但把四个参数**丢掉**
    // (一手实测: 先挂好坐标系再 Call ⇒ 读回默认 ⇒ 它等价于**复位**，不是「什么都不做」)。
    // 本仓以前照参数**设**坐标系 ⇒ 与 VB6 **方向相反**。这一位记的是「这枚调用是某条
    // `Call` 语句的直接被调者」⇒ 发码侧按 VB6 复位 (hasXY=0)，不照参数设。
    bool canvasCallStmt = false;
    // 账 #305 第四百卅九刀 (#4): `Debug.Print x;` 的**末尾分号** = 抑制本行换行（下一
    // Print 续在同一行）。仅 parser 在「无括号实参表以分号收尾、其后无更多参数」那一刻知道，
    // 发码侧看不到 → 由 parser 置位，cgen 的 Debug.Print/Console.WriteLine 据此跳过收尾
    // vb6_DebugWriteNewline()。默认 false ⇒ 绝大多数不带尾分号的 Print/其它调用零改动。
    bool printTrailingSemi = false;

    IndexOrCallExpr(SourceLocation loc, ExprPtr callee)
        : Expr(ASTNodeKind::IndexOrCallExpr, loc),
          callee(std::move(callee)) {}
};

// New 表达式: New ClassName
class NewExpr : public Expr {
public:
    std::string className;
    // C3 扩展 (084c): `New Cls(a, b)` 带参构造 — VB6 本体不允许 `New X(...)`，
    // 仅本工程类 (Class_Initialize 带形参) 生效; COM/外部类带实参在语义层报错。
    std::vector<ExprPtr> args;

    NewExpr(SourceLocation loc, std::string cls)
        : Expr(ASTNodeKind::NewExpr, loc), className(std::move(cls)) {}
};

// TypeOf 表达式: TypeOf obj Is ClassName
class TypeOfExpr : public Expr {
public:
    ExprPtr object;
    std::string typeName;

    TypeOfExpr(SourceLocation loc, ExprPtr obj, std::string typeName)
        : Expr(ASTNodeKind::TypeOfExpr, loc),
          object(std::move(obj)), typeName(std::move(typeName)) {}
};

// AddressOf 表达式: AddressOf funcname (用于回调)
class AddressOfExpr : public Expr {
public:
    std::string funcName;
    // 委托绑定标记: 当赋值/初始化目标为 As <Delegate> 变量且签名校验通过时,
    // 语义层填入委托类型名; cgen 据此生成/引用调用桩而非裸过程地址.
    std::string delegateTypeName;
    // 重载目标选择结果 (O2): 目标过程名所在组的变体键后缀 ("" = 裸键/非重载).
    std::string funcOvlSuffix;

    AddressOfExpr(SourceLocation loc, std::string fn)
        : Expr(ASTNodeKind::AddressOfExpr, loc), funcName(std::move(fn)) {}
};

// Me 表达式: Me (当前对象实例)
class MeExpr : public Expr {
public:
    MeExpr(SourceLocation loc)
        : Expr(ASTNodeKind::MeExpr, loc) {}
};

// With 块中的隐式成员访问: .Property (等价于 WithVar.Property)
class WithMemberExpr : public Expr {
public:
    std::string memberName;

    WithMemberExpr(SourceLocation loc, std::string member)
        : Expr(ASTNodeKind::WithMemberExpr, loc), memberName(std::move(member)) {}
};

} // namespace vb6c3
