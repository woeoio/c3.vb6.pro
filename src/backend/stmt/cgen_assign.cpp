#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <cstdlib>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_assign.cpp: 赋值语句生成 (Assignment / Set / Let / Mid$) ---
// 2026-09-17 拆分：原 1367 行单文件（visit(AssignmentStmt&) 函数体 1352 行）拆为
//   本文件（伞文件）                      —— 前置说明 + visit(AssignmentStmt&) 函数骨架
//   detail/cgen_assign_stmt_special.inc   —— 语句特殊形态：Date$/Time$ / Mid$ / LSet-RSet / 控件属性 / 跨模块变量（原 12~405 行）
//   detail/cgen_assign_host_pseudo.inc    —— 宿主伪对象 / Parent 成员写入（2026-09-29 新增，VBEclipse 定向）
//   detail/cgen_assign_prop_write.inc     —— 属性写入分派：类 Property Let / 默认属性 / With 块 / 链式 COM（原 406~828 行）
//   detail/cgen_assign_com_prop.inc       —— 参数化属性与 COM 写：P25/P25b / 类内 Property Let / COM SetProp / 返回值解封（原 829~1055 行）
//   detail/cgen_assign_value_sem.inc      —— 值语义：返回值变量 / BSTR / Variant 赋值（原 1056~1362 行）
// 五个 .inc 是「函数体片段」，在 visit() 函数体内被 #include（C++ 允许），故不用 .cpp/.hpp 后缀 ——
// 它们不是独立编译单元，单独 include 会编译不过。片段局部变量原样不动，逐行未改 → 零行为改动。

void CCodeGen::emitGuardedStore(const std::string& line) {
    // 本语句有守卫 ⇒ 只有「序号没变」才写目标（变了 = 本语句里 raise 过，VB6 语句级中止）。
    if (stmtAbortGuard_.empty()) { c_.emitLine(line); return; }
    if (stmtAbortTmp_ && !stmtAbortTmpType_.empty()) {
        // 右值自己会 raise（Asc/AscB/AscW 对空串报 5）：先算进临时量，再拿序号判是否写目标。
        // 只接二元形 "<target> = <expr>;"，接不上就退回旧行为（宁可不改形状，不造错码）。
        const std::string sep = " = ";
        const size_t eq = line.find(sep);
        if (eq != std::string::npos && line.size() > 2 && line.back() == ';') {
            const std::string tgt = line.substr(0, eq);
            const std::string rhs = line.substr(eq + sep.size(), line.size() - eq - sep.size() - 1);
            const std::string tmp = "_av" + std::to_string(stmtAbortSeq_);
            // 右值**先算**，但只在本语句还没 raise 时算 —— 否则 `Asc(<Null>)` 的上游 94
            // 会被 Asc 自己那句 5 盖掉（第七十八刀撤回的正是这个）。
            // §11.245 (第二百六十三刀): 守卫问 vb6_ErrSame —— 「序号没动」或「这一号已被某帧接住」。
            // 只比序号会把 callee 里被 Resume Next 吃掉的错误也当成「本语句 raise 过」（真机 P405 A2）。
            c_.emitLine(stmtAbortTmpType_ + " " + tmp + " = (vb6_ErrSame(" + stmtAbortGuard_ + ")) ? ("
                        + rhs + ") : (" + stmtAbortTmpType_ + ")0;");
            c_.emitLine("if (vb6_ErrSame(" + stmtAbortGuard_ + ")) " + tgt + " = " + tmp + ";");
            return;
        }
    }
    c_.emitLine("if (vb6_ErrSame(" + stmtAbortGuard_ + ")) " + line);
}

namespace {
// 第八十五刀: 这一枚除法节点会不会 raise（除数不是能静态看出非零的字面量）。
bool divRaises85(const BinaryExpr& b) {
    if (b.op != BinaryOp::Div && b.op != BinaryOp::IntDiv && b.op != BinaryOp::Mod)
        return false;
    const Expr* r = b.right.get();
    if (r && r->kind == ASTNodeKind::LiteralExpr) {
        const auto& l = static_cast<const LiteralExpr&>(*r);
        switch (l.literalKind) {
            case LiteralKind::Integer:  if (l.intValue != 0) return false; break;
            case LiteralKind::Long:     if (l.longValue != 0) return false; break;
            case LiteralKind::Single:   if (l.floatValue != 0.0f) return false; break;
            case LiteralKind::Double:   if (l.doubleValue != 0.0) return false; break;
            default: break;   // Boolean/Currency/其他挡位不猜，按会 raise 算
        }
    }
    return true;
}

// C30-11 第八十三刀 (§B227 续) / 第八十五刀: 右值表达式树里有没有「**本语句内直接 raise**」的东西。
// 三族：
//   ① Asc/AscB/AscW —— 空串直接 vb6_ErrRaiseNumber(5)（第八十三刀）;
//   ② `/` `\` `Mod` —— 除数为 0 时 vb6_Div/vb6_IntDiv/vb6_DivMod 直接报 11（第八十五刀）;
//   ③ Replace —— start < 1 或 count < -1 时直接报 5（§11.248）。
// 共性是它们都 raise 在**本语句自己的求值里**，不会被哪个被调方内部用 `On Error Resume Next`
// 吞掉，所以「序号一变 = 真中止」对它们成立。
// 不要再放宽成「任何嵌套调用」（见调用点注）：那一版把「被调方内部已处理的错误」也当成
// 中止信号，实测在 `[VBP] fdrawstate_x86` 上翻红。
bool raiseInTree85(const Expr* e) {
    if (!e) return false;
    switch (e->kind) {
        case ASTNodeKind::IndexOrCallExpr: {
            const auto& c = static_cast<const IndexOrCallExpr&>(*e);
            if (c.callee && c.callee->kind == ASTNodeKind::IdentifierExpr) {
                const std::string n =
                    Symbol::toLower(static_cast<const IdentifierExpr&>(*c.callee).name);
                // 第八十六刀: 除 Asc 族外，又把**实参越界就报 5** 的几枚应收进来
                // （RTL 侧本刀才补上 raise，之前它们是静默返回空串/截断值）。
                // 只收“命目在 RTL 里直接 raise”的内建，不收用户函数。
                if (n == "asc" || n == "ascb" || n == "ascw" ||
                    n == "chr" || n == "chr$" || n == "chrw" || n == "chrb" ||
                    n == "left" || n == "left$" || n == "leftb" ||
                    n == "right" || n == "right$" || n == "rightb" ||
                    n == "mid" || n == "mid$" || n == "midb") return true;
                // 第八十七刀: 起点 < 1 就报 5 的三枚查找族（真机 InStr(0,…) /
                // InStrRev(…,0) 都是 5，且目标不动）。
                if (n == "instr" || n == "instrb" || n == "instrrev") return true;
                // §11.269 (第二百八十七刀): 实参一非数/非法日期就 raise 的「转换型」内建。
                // 真机 P310/P311：`Str("abc")` / `Year("abc")` / `DateAdd("d","x",…)` 都是 13 且
                // 目标一个字不动；这一类以前不在名单里 ⇒ Variant 目标被“先清后写”抹成空值。
                if (n == "str" || n == "str$" || n == "year" || n == "month" || n == "day"
                    || n == "hour" || n == "minute" || n == "second" || n == "weekday"
                    || n == "dateadd" || n == "datediff" || n == "dateserial"
                    || n == "datevalue" || n == "timevalue" || n == "datepart"
                    || n == "weekdayname" || n == "monthname") return true;
                // §11.248: Replace 的 start < 1 或 count < -1 直接报 5，目标不动。
                if (n == "replace") return true;
            }
            if (raiseInTree85(c.callee.get())) return true;
            for (const auto& a : c.positional) if (raiseInTree85(a.get())) return true;
            for (const auto& a : c.named) if (raiseInTree85(a.value.get())) return true;
            return false;
        }
        case ASTNodeKind::BinaryExpr: {
            const auto& b = static_cast<const BinaryExpr&>(*e);
            // 除零：VB6 三枚除法算符在除数为 0 时都报 11（Division by zero），
            // 而 C3 的 RTL 照样会交回 0 —— 不中止就是「报 11 + 目标被写成 0」。
            // 除数能静态看出**非零字面量**时不可能 raise，不为此发守卫
            // （否则 `l = 7 / 2` 这类常量式子全要换形，纯噪声）。
            if (divRaises85(b)) return true;
            return raiseInTree85(b.left.get()) || raiseInTree85(b.right.get());
        }
        case ASTNodeKind::UnaryExpr:
            return raiseInTree85(static_cast<const UnaryExpr&>(*e).operand.get());
        case ASTNodeKind::MemberAccessExpr:
            return raiseInTree85(static_cast<const MemberAccessExpr&>(*e).object.get());
        case ASTNodeKind::DictionaryAccessExpr:
            return raiseInTree85(static_cast<const DictionaryAccessExpr&>(*e).object.get());
        case ASTNodeKind::NewExpr: {
            const auto& n = static_cast<const NewExpr&>(*e);
            for (const auto& a : n.args) if (raiseInTree85(a.get())) return true;
            return false;
        }
        case ASTNodeKind::TypeOfExpr:
            return raiseInTree85(static_cast<const TypeOfExpr&>(*e).object.get());
        default:
            return false;
    }
}
} // namespace

bool CCodeGen::exprCanRaiseDirect(Expr* e) const {
    return raiseInTree85(e);
}

void CCodeGen::visit(AssignmentStmt& node) {
    // 第396格: 左值档只罩**目标表达式**那一小段, 不再罩整条语句 ——
    //   392 的语句级 RAII 把右值读也算成左值, `v = o.Inner.X` / `Set t = .Inner`
    //   于是拿到裸字段 (NULL As New ⇒ 空指针调用)。
    //   目标发射点自己置位: cgen_assign_com_prop.inc 那一处。
    // C29-3: Let 赋值期间成员对象要取默认属性 (见 memObjLetScalar_ 的说明)。
    // `Set` 语句走 visit(SetStmt&)，不受影响。
    bool savedLetScalar = memObjLetScalar_;
    memObjLetScalar_ = true;

    // C30-11 第七十九刀 (§B227): 可能 raise 的赋值语句加一道「语句级中止」守卫。
    // 判据 = 右值是一枚调用、且它的某个实参静态类型是 Variant —— 那一步会发
    // vb6_CStrStrict(<变体>)，Null 进来就在赋值之前把 94 报掉（真机 W4b/W5b/W6b 的
    // `n = Len(...)` 全是这个形）。只给**整型标量目标**发守卫（String 目标那一族另开一刀，
    // 因为它的保存/恢复要连所有权一起算）。
    struct StmtAbortScope {
        CCodeGen* g;
        ~StmtAbortScope() {
            g->stmtAbortGuard_.clear();
            g->stmtAbortTmp_ = false;
            g->stmtAbortTmpType_.clear();
            g->variantGuard_.clear();
            g->nullFamIntTarget_ = false;
            g->nullFamDblTarget_ = false;
            g->lateBstrCom99_ = false;
        }
    } stmtAbortScope{this};
    stmtAbortGuard_.clear();
    stmtAbortTmp_ = false;
    stmtAbortTmpType_.clear();
    variantGuard_.clear();
    nullFamIntTarget_ = false;
    nullFamDblTarget_ = false;
    lateBstrCom99_ = false;
    {
        const Vb6Type tgtT79 = node.target ? inferExprType(*node.target) : Vb6Type::Unknown;
        const bool tgtInt79 = tgtT79 == Vb6Type::Integer || tgtT79 == Vb6Type::Long
                           || tgtT79 == Vb6Type::Byte;
        // 第九十七刀: Double 目标同属「转换 raise 之后目标不能动」那一族（真机 E4 `d = CLng(Null)`
        // ⇒ -1/94，改前本仓把 0 写了进去）。Double 只折这一档 —— Single/Currency/Date 还沒量。
        const bool tgtDbl97 = tgtT79 == Vb6Type::Double;
        const bool tgt79179 = tgtInt79 || tgtT79 == Vb6Type::String;
        bool mayRaise79 = false;
        // C30-11 第八十三刀：String 目标那一形（`s = CStr(Asc(""))`）在**顶层**看不见 ——
        // 右值的外套是 CStr/CLng 这类转换函数，实参档是 Integer（不是 Variant）⇒ 第七十九/
        // 八十一刀那条判据一律不 fire，语句照样把 "" 写进目标（真机：5 + 目标不动）。
        // 补一条**只认 Asc 族**的树扫描，理由见 ascCallInTree 顶注。
        // ⚠ 不要放宽成「右值里任何嵌套调用」：那一版实测在 `[VBP] fdrawstate_x86` 上翻红
        // （同一分片改前两次都是 2 红：c29listview + iface 那一枚争用）。成因是判据分不清
        // 两种「序号变了」——① 错误往外传（无处理器）⇒ 真机语句级中止，目标不动；
        // ② 错误在被调方内部被 `On Error Resume Next` 吃掉 ⇒ 真机语句照执行，目标该写。
        // `vb6_ErrSerial()` 对两者一视同仁地自增 ⇒ 递归一宽，② 就被误当成 ①；要宽到那一层
        // 得先给 RTL 一枚「错误是否还在往外爬」的信号，那是另一刀的事。
        // 第八十四刀: 同一判据扩到**整型标量目标** —— `n = CLng(Asc(""))`、
        // `n = Asc("") + 0`、`n2 = Len(CStr(Asc("")))` 三种形的顶层都不是 Asc（外套是转换函数
        // 或运算符），第七十九/八十一刀那条顶层判据一律不 fire ⇒ 目标被写成 0（真机：5 + 目标不动）。
        // 第八十五刀: 树里出现 `/` `\` `Mod` 同理 —— 除零报 11 之后 RTL 交回 0，目标照样被写。
        const bool raiseInRhs85 =
            (tgtInt79 || tgtT79 == Vb6Type::String || tgtT79 == Vb6Type::Variant)
            && raiseInTree85(node.value.get());
        if ((tgt79179 || tgtDbl97) && node.value && node.value->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& call79 = static_cast<IndexOrCallExpr&>(*node.value);
            // 第八十一刀: Asc/AscB/AscW 自己会在**空串**上报 5 —— 那条路不靠变体转换，
            // 所以上面的实参档判据看不见它。不把这三枚算进来的话，`n = Asc("")` 会是
            // 「先报 5、再把目标写成 0」（真机: 目标不动）。
            std::string cn79;
            if (call79.callee && call79.callee->kind == ASTNodeKind::IdentifierExpr) {
                cn79 = Symbol::toLower(static_cast<IdentifierExpr&>(*call79.callee).name);
            }
            // 第九十一刀: Len/LenB 那两枚先开的口子；第九十二刀把判据统一到「整只 Variant 槽」这一问上，
            // 不再按 callee 名分族（那两枚自然被包含在内）。
            if (!cn79.empty()) {
                // C30-11 第九十五刀: `n = Int(v)` / `n = Fix(v)` / `n = Abs(v)`（v 是整只 Variant 槽）
                // —— 真机 Null 进 ⇒ 94 + 目标不动（.temp/k93/vb6probe 真机 C3/C4），本仓改前 0/err0。
                // 这一形与 Len 不同：发码是 vb6_Int(vb6_VariantToDouble(v))，而 VariantToDouble
                // **宽松**（Null → 0.0、不报错）⇒ 下面那套守卫/临时量都白设。这里只**标一声**，
                // 真正的改道在 BuiltinPre 那一站（那里才知道 vb6_Int 的 C 形参是 double）。
                if ((tgtInt79 || tgtDbl97) && (cn79 == "int" || cn79 == "fix" || cn79 == "abs")
                    && call79.positional.size() == 1 && call79.positional[0]) {
                    Expr& a95 = *call79.positional[0];
                    if (a95.kind == ASTNodeKind::IdentifierExpr
                        || a95.kind == ASTNodeKind::MemberAccessExpr
                        || a95.kind == ASTNodeKind::WithMemberExpr) {
                        bool arr95 = false;
                        if (isDefinitelyVariantExpr(a95, &arr95) && !arr95) {
                            // 第九十七刀: 目标是 Double 时走另一条改道（保留小数语义），
                            // 由 nullFamDblTarget_ 带到 BuiltinPre。
                            if (tgtDbl97 && !tgtInt79) nullFamDblTarget_ = true;
                            else nullFamIntTarget_ = true;
                        }
                    }
                }
                if (cn79 == "asc" || cn79 == "ascb" || cn79 == "ascw") {
                    mayRaise79 = true;
                    // 它 raise 在**调用内部**（不是前置转换）⇒ 这一档要发临时量形。
                    // 只给整型标量目标发（BSTR 目标那一半由串档自己发临时量，见
                    // 第八十三刀的 emitBstrSlotStore）。
                    if (tgtInt79) {
                        stmtAbortTmp_ = true;
                        stmtAbortTmpType_ = mapType(tgtT79);
                    }
                }
                // §11.279 (第二百九十七刀): 七枚「静态 Object 实参」站 —— Abs/Int/Fix/Sgn/
                // Hex/Oct/LenB。真机 P331 十一格（目标预置非零 d=7 / s="Z" / n=7 / v=7）：
                // 报 91（Nothing）或 450（活对象）之后**目标一个字都不写**（全都还是 7 / "Z"），
                // 连 Variant 目标那一格（B11 `v = 7: v = Abs(lObj)`）也停在 `vt=2[7]`。
                // 值站本身在 BuiltinPre 里已改道到 vb6_ObjectScalarDouble/Long/Str（答 0 / 空串），
                // 所以**守卫必须在这里开** —— 否则目标会被写成那枚 0。
                if ((cn79 == "abs" || cn79 == "int" || cn79 == "fix" || cn79 == "sgn"
                     || cn79 == "hex" || cn79 == "oct" || cn79 == "lenb")
                    && call79.positional.size() == 1 && call79.positional[0]
                    && (tgtInt79 || tgtDbl97 || tgtT79 == Vb6Type::String
                        || tgtT79 == Vb6Type::Variant)
                    && isStaticObjectVarExpr(call79.positional[0].get())) {
                    mayRaise79 = true;
                    if (tgtInt79 || tgtDbl97) {
                        stmtAbortTmp_ = true;
                        stmtAbortTmpType_ = mapType(tgtT79);
                    }
                }
            }
            for (const auto& a79 : call79.positional) {
                if (mayRaise79) break;
                if (!a79) continue;
                const Vb6Type at79 = inferExprType(*a79);
                // Variant 实参要过 vb6_CStrStrict；`Null`/`Empty` 字面量也一样（转串就是 94）。
                // 字面量那一路 inferExprType 给的档位不稳（Null 可能落成 Empty/兜底），
                // 所以直接看语法形。
                bool lit79 = false;
                if (a79->kind == ASTNodeKind::LiteralExpr) {
                    const LiteralKind lk79 = static_cast<const LiteralExpr&>(*a79).literalKind;
                    lit79 = lk79 == LiteralKind::Null || lk79 == LiteralKind::Empty;
                }
                if (lit79 || at79 == Vb6Type::Variant || at79 == Vb6Type::Null
                    || at79 == Vb6Type::Empty) {
                    // C30-11 第九十一刀: 这一形（前置转换 raise）以前只发守卫、**不发临时量** —— 守卫是
                    // `if (_e0 == vb6_ErrSerial()) n = <RHS>;`，序号在**条件求值那一步**还没变，于是
                    // RHS 里 vb6_CStrStrict/vb6_VariantToLong 报出 94、语句照样把 0 写进目标
                    // （真机 `n = Len(Null)`：94 + 目标不动）。
                    //
                    // ⚠ 临时量那一半**不许按 inferExprType 放**：它对 UDT / 数组 / 属性读 / 对象一律
                    // 回退成 Variant（cgen_util_type.cpp:near 1530 那段注释记的就是这个坑）——
                    // 实测那样一放，`LenB(<UDT>)`（发的是 sizeof）、`UBound(arr, 1)`、`LenB(<定长串字段>)`
                    // 这些**根本不可能 raise** 的右值全部被套上 `_av` 中间量（750 行清单当场 54 行变动）。
                    // 这一半只认**真的整只 Variant 槽**：与发码站同一问 (isDefinitelyVariantExpr)，
                    // 数组本体那档它自己会用 isArr 标出来，不算。
                    // 第九十二刀: 本档**不再按 callee 名分族**。真机读数（.temp/k92/oracle_conv.vbs）：
                    // `n = CLng(Null)` / `CInt(Null)` ⇒ 94 + 目标不动；`n = CLng("abc")` / `UBound(<非数组>)`
                    // ⇒ 13 + 目标不动。本质上与 Len 同一句：**整只槽交给非 Variant 形参**那一步的
                    // 转换会 raise，而 raise 之后 RHS 仍会交回 0。所以判据 = 整型标量目标 + 顶层调用
                    // + 该调用某实参是整只 Variant 槽（或 Null/Empty 字面量）。
                    // 代价已量：750 行清单 24 行变动、57 个 `_av` 格；其中 `n = VarType(v)`（6 格，
                    // 形参本来就是 VARIANT、不转换）与 Declare 的 `DispCallFunc`（8 格）只是多一枚
                    // **无害**局部量，值一行不变（真机与改前逐格对照见 §11.70）。
                    bool varSlot91 = false;
                    if (!lit79 && (a79->kind == ASTNodeKind::IdentifierExpr
                                   || a79->kind == ASTNodeKind::MemberAccessExpr
                                   || a79->kind == ASTNodeKind::WithMemberExpr)) {
                        bool arr91 = false;
                        varSlot91 = isDefinitelyVariantExpr(*a79, &arr91) && !arr91;
                    }
                    if ((tgtInt79 || tgtDbl97) && (lit79 || varSlot91)) {
                        stmtAbortTmp_ = true; stmtAbortTmpType_ = mapType(tgtT79);
                    }
                    mayRaise79 = true; break;
                }
            }
        }
        // 第九十八刀 (b): 右值是晚绑定成员读/调用（接收者是 Object 档）—— COM 站现在会报 438
        // 第一百刀/第一百零一刀: 接收者判据收成**成员函数** lateBoundComReadExpr /
        // exprHasLateBoundComRead (cgen_util_scan.cpp) —— 赋值站与条件位同读一处。
        if ((tgtInt79 || tgtDbl97 || tgtT79 == Vb6Type::String) && node.value) {
            if (lateBoundComReadExpr(node.value.get())) {
                // 顶层就是那次成员读（98/99 两形）：标量走守卫+临时量，String 交 99 的出口。
                if (tgtT79 == Vb6Type::String) {
                    lateBstrCom99_ = true;
                } else {
                    mayRaise79 = true;
                    stmtAbortTmp_ = true;
                    stmtAbortTmpType_ = mapType(tgtT79);
                }
            }
        }
        // 第一百刀 (§11.78): 成员读落在表达式**内**（真机 G1/G2/G3/G6）：
        //   n = 1 + o.NoSuchProperty          ⇒ -1 / 438
        //   n = o.NoSuchProperty * 2          ⇒ -1 / 438
        //   n = Abs(o.NoSuchProperty)         ⇒ -1 / 438
        //   s = "x" & o.NoSuchStringProperty  ⇒ keep / 438
        // 机制不必改写子表达式 —— 守卫 + 临时量本来就能罩住整条右值：
        //   const int32_t _e = vb6_ErrSerial();
        //   <T> _t = (_e == vb6_ErrSerial()) ? (<整条右值>) : 0;
        //   if (_e == vb6_ErrSerial()) tgt = _t;
        // 右值里那次 438 发生在 `_t` 的计算里 ⇒ 目标那一步不写。String 目标的临时量与中止时的
        // 释放由 emitBstrSlotStore 的守卫支自己发（第八十三刀那条纪律，这里不碰所有权）。
        // 只在**顶层不是成员读**时才走这一条：顶层那两形（98/99）已各自接了。
        if (node.value && !lateBstrCom99_ && !lateBoundComReadExpr(node.value.get())
            && (tgtInt79 || tgtDbl97 || tgtT79 == Vb6Type::String)) {
            if (exprHasLateBoundComRead(node.value.get())) {
                mayRaise79 = true;
                if (tgtInt79 || tgtDbl97) {
                    stmtAbortTmp_ = true;
                    stmtAbortTmpType_ = mapType(tgtT79);
                }
            }
        }
        // 第八十三/八十四/八十五刀: 顶层判据没命中、但右值树里有「本语句内直接 raise」的东西
        //（Asc 族或除零算符）⇒ 发守卫。String 目标的临时量由 emitBstrSlotStore 的两支各自发
        //（见那里的第八十三刀注）; 整型目标必须显式打开 stmtAbortTmp_ —— 否则 emitGuardedStore
        // 只发 `if (ok) t = expr;`，而序号是 store 那一行才变的，挡不住右值自己 raise。
        if (raiseInRhs85) {
            mayRaise79 = true;
            if (tgtInt79) {
                stmtAbortTmp_ = true;
                stmtAbortTmpType_ = mapType(tgtT79);
            }
        }
        // 第一百九十二刀 (§11.175): 右值里**直接调用了自身没有 On Error 的工程过程** ——
        // 那次 raise 必然爬出被调方, 调用方这条语句随即被中止 (真机 .temp/k192p/P218.bas:
        // D1 x=-1 / D5 x=-1 / D7 arr0=-1 / D8 mPub=-1 / D11 x=-1 / D13 x=-1, Err 留 11)。
        // 反例是同一张表里的 D2 (被调方 On Error Resume Next 吞掉但不清 Err ⇒ x=5) 与
        // D10 (被调方自带 GoTo 处理器 ⇒ x=3): 它们的序号**也**变了, 所以只靠序号一变就
        // 中止的老判据会把这两格写错 —— 这一刀的区别全部落在「被调方有没有处理器」上,
        // 由 procHasErrHandler_ 静态给出。
        // 目标档只开到整型/Double/String: 这三档的守卫与临时量机制已在 (第七十九/八十四/
        // 八十五刀); Variant 目标的临时量要另造 (`(VARIANT)0` 不是合法初始化), 留作 backlog。
        if ((tgtInt79 || tgtDbl97 || tgtT79 == Vb6Type::String) && node.value
            && exprCallsUnprotectedProc(node.value.get())) {
            mayRaise79 = true;
            if (tgtInt79 || tgtDbl97) {
                stmtAbortTmp_ = true;
                stmtAbortTmpType_ = mapType(tgtT79);
            }
        }
        // §11.280 (第二百九十八刀): 右值里有「**静态 Object 参与二元运算**」那一形 ——
        // `n = o + 1` / `d = o * 2` / `s = o & "x"` / `v = o * 2`。
        // 真机 P333 十四格：`nObj` ⇒ 91、`lObj` ⇒ 450，且**目标一个字都不写**
        // （n=7 / d=7 / s="Z" / v=vt=2[7] / b=True 全部原样）。
        // 值站改道在 cgen_expr_binary.cpp（发码能跑），中止由这一道序号守卫兜。
        if (node.value
            && (tgtInt79 || tgtDbl97 || tgtT79 == Vb6Type::String
                || tgtT79 == Vb6Type::Variant)) {
            std::function<bool(const Expr*)> hasObj280 = [&](const Expr* e) -> bool {
                if (!e) return false;
                // 与发码站同一条正向证据：名表里确实登记成 Object 的才接。
                auto isObj280 = [&](const Expr* o) -> bool {
                    return isObjectValueSlot(o);
                };
                if (e->kind == ASTNodeKind::BinaryExpr) {
                    const auto& b280 = static_cast<const BinaryExpr&>(*e);
                    if (b280.op != BinaryOp::Is
                        && (isObj280(b280.left.get()) || isObj280(b280.right.get()))) {
                        return true;
                    }
                    return hasObj280(b280.left.get()) || hasObj280(b280.right.get());
                }
                return false;
            };
            if (hasObj280(node.value.get())) {
                mayRaise79 = true;
                if (tgtInt79 || tgtDbl97) {
                    stmtAbortTmp_ = true;
                    stmtAbortTmpType_ = mapType(tgtT79);
                }
            }
        }
        if (mayRaise79) {            const std::string gv79 = "_e" + std::to_string(stmtAbortSeq_++);
            c_.emitLine("const int32_t " + gv79 + " = vb6_ErrSerial();");
            stmtAbortGuard_ = gv79;
            // §11.269 (第二百八十七刀): Variant 目标也要一道守卫 —— 真机 P311 M05/M06/M12:
            //   v = Year("abc") / v = Str("abc") / v = DateAdd("d","x",…) ⇒ 13、**目标是上一枚值**；
            // 旧形是 `vb6_VariantClear(&v); v = rhs;`，一 raise 就把目标清空。
            if (tgtT79 == Vb6Type::Variant) variantGuard_ = stmtAbortGuard_;
        }
    }

    // 账 #611: 赋值左值是工程类**默认属性索引** (`writer("k") = v`) —— 把 callee
    // 换成 `writer.Item`, 后面 P6.4+ 那一支 (cgen_assign_com_prop.inc) 才会按写
    // 方向形参表发 prop_let_Item; 不改写则 emitExpr 产出 `writer(_own_N)` 这个非法
    // 左值, cl C2063 + C2106。读侧在 cgen_expr_call_prelude.inc 用同一个改写器。
    // 只换 callee、不换整枚节点 (同一枚节点会被多次 emitExpr, 掏空即崩)。
    if (node.target && node.target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& iocTgt611 = static_cast<IndexOrCallExpr&>(*node.target);
        if (ExprPtr calleeTgt611 = makeClassDefaultMemberCallee(iocTgt611)) {
            iocTgt611.callee = std::move(calleeTgt611);
        }
    }

    // 账 #305 第320刀 (账 #592): `App.Title = v` —— VB6 允许运行期改应用标题 (语料 16 行)。
    // 改前这里把读取侧的折算当左值: `vb6_App_EXEName() = vb6_BSTR_FromStr(L"...")` ⇒ C2106,
    // 整棵工程编不过。读写各一处出口: 写落 vb6_SetAppTitle (RTL 自持一份副本, 借入不交出),
    // 读走 vb6_App_Title。局部同名变量优先 (VB6 里局部遮蔽内建名), 与读取侧同一判据。
    // §11.218 (第二百三十五刀): 「右值按 BSTR 交给 setter」只有一位主人 —— `App.Title` 与
    // `Err.Source` / `Err.Description` 三处写面共用这一枚。两处各抄一遍的话，
    // `check_app_title_authority` 的 R7 会把它数成两处出口（实测：那次 CI 红在 R7 = 2）。
    // 数值/串的折算仍只走 wrapToBSTR（既有口径）。
    auto emitBSTRValue = [&]() -> std::string {
        emitExpr(*node.value);
        return wrapToBSTR(std::move(lastExpr_), *node.value);
    };

    if (node.target && node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maAt = static_cast<MemberAccessExpr&>(*node.target);
        if (maAt.object && maAt.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string objAt = Symbol::toLower(
                static_cast<IdentifierExpr&>(*maAt.object).name);
            const std::string memAt = Symbol::toLower(maAt.memberName);
            if (objAt == "app" && memAt == "title" && !knownLocalVars_.count(objAt)) {
                std::string rhsAt = emitBSTRValue();
                c_.emitLine("vb6_SetAppTitle(" + rhsAt + ");");
                memObjLetScalar_ = savedLetScalar;
                return;
            }
            // App 其余可写属性 (VB6Mini 实测可写集: Title/TaskVisible/OleServerBusy*/
            // OleRequestPending*/HelpFile)。其余 App 成员只读。
            if (objAt == "app" && !knownLocalVars_.count(objAt)) {
                auto emitAppBool = [&]() -> std::string {
                    emitExpr(*node.value);
                    if (isComMarker_) resolveComValue();
                    std::string v = std::move(lastExpr_);
                    Vb6Type vt = inferExprType(*node.value);
                    if (isVariantSlot(v, node.value.get()) || vt == Vb6Type::Variant)
                        return "vb6_VariantToBool(" + v + ")";
                    if (vt == Vb6Type::String)
                        return "vb6_VariantToBool(vb6_VariantString(" + v + "))";
                    return "(int32_t)(" + v + ")";
                };
                auto emitAppLong = [&]() -> std::string {
                    emitExpr(*node.value);
                    if (isComMarker_) resolveComValue();
                    std::string v = std::move(lastExpr_);
                    Vb6Type vt = inferExprType(*node.value);
                    if (isVariantSlot(v, node.value.get()) || vt == Vb6Type::Variant)
                        return "vb6_VariantToLong(" + v + ")";
                    if (vt == Vb6Type::String)
                        return "vb6_VariantToLong(vb6_VariantString(" + v + "))";
                    return "(int32_t)(" + v + ")";
                };
                if (memAt == "taskvisible") {
                    c_.emitLine("vb6_AppSetTaskVisible(" + emitAppBool() + ");");
                    memObjLetScalar_ = savedLetScalar;
                    return;
                }
                if (memAt == "oleserverbusyraiseerror") {
                    c_.emitLine("vb6_AppSetOleServerBusyRaiseError(" + emitAppBool() + ");");
                    memObjLetScalar_ = savedLetScalar;
                    return;
                }
                if (memAt == "oleserverbusytimeout") {
                    c_.emitLine("vb6_AppSetOleServerBusyTimeout(" + emitAppLong() + ");");
                    memObjLetScalar_ = savedLetScalar;
                    return;
                }
                if (memAt == "olerequestpendingtimeout") {
                    c_.emitLine("vb6_AppSetOleRequestPendingTimeout(" + emitAppLong() + ");");
                    memObjLetScalar_ = savedLetScalar;
                    return;
                }
                const char* appBstrSetter = nullptr;
                if (memAt == "helpfile") appBstrSetter = "vb6_AppSetHelpFile";
                else if (memAt == "oleserverbusymsgtitle") appBstrSetter = "vb6_AppSetOleServerBusyMsgTitle";
                else if (memAt == "oleserverbusymsgtext") appBstrSetter = "vb6_AppSetOleServerBusyMsgText";
                else if (memAt == "olerequestpendingmsgtitle") appBstrSetter = "vb6_AppSetOleRequestPendingMsgTitle";
                else if (memAt == "olerequestpendingmsgtext") appBstrSetter = "vb6_AppSetOleRequestPendingMsgText";
                if (appBstrSetter) {
                    std::string rhsApp = emitBSTRValue();
                    c_.emitLine(std::string(appBstrSetter) + "(" + rhsApp + ");");
                    memObjLetScalar_ = savedLetScalar;
                    return;
                }
            }
            // §11.218 (第二百三十五刀): `Err.Source = v` / `Err.Description = v`。
            // 真机 .temp/k226p/p330.txt 的 A1/A4/A5/A7/A10: 赋值只动那一格文本，`Err.Number` 不动；
            // `Err.Clear` 才把两格一起清掉。以前这里把读取侧的折算当左值：
            // `vb6_ErrSource() = ...` ⇒ error C2106（探针的两段就是这么报的）。读写各一处出口，
            // 写落 RTL 的两枚 setter（各自拷一份真 BSTR，理由见 vb6rtl.c 的所有权注释）。
            if ((objAt == "err" || objAt == "lasterror") &&
                (memAt == "source" || memAt == "description") &&
                !knownLocalVars_.count(objAt)) {
                std::string rhsErr = emitBSTRValue();
                c_.emitLine(std::string("vb6_ErrSet") +
                            (memAt == "source" ? "Source" : "Description") +
                            "(" + rhsErr + ");");
                memObjLetScalar_ = savedLetScalar;
                return;
            }
            // §11.219 (第二百三十六刀): `Err.HelpFile = v` / `Err.HelpContext = v`。
            // 真机 .temp/k227p/P331 的 B1/B6/B8: 赋值只动那一格文本/数，`Err.Number` 不动；
            // 真机 B7 显式赋空串/0 就是空串/0（与 A7 同口径）。
            if ((objAt == "err" || objAt == "lasterror") && memAt == "helpfile" &&
                !knownLocalVars_.count(objAt)) {
                std::string rhsHf = emitBSTRValue();
                c_.emitLine("vb6_ErrSetHelpFile(" + rhsHf + ");");
                memObjLetScalar_ = savedLetScalar;
                return;
            }
            if ((objAt == "err" || objAt == "lasterror") && memAt == "helpcontext" &&
                !knownLocalVars_.count(objAt)) {
                emitExpr(*node.value);
                c_.emitLine("vb6_ErrSetHelpContext((int32_t)(" + lastExpr_ + "));");
                memObjLetScalar_ = savedLetScalar;
                return;
            }
        }
    }
#include "backend/detail/stmt/cgen_assign_host_pseudo.inc"
#include "backend/detail/stmt/cgen_assign_stmt_special.inc"
#include "backend/detail/stmt/cgen_assign_prop_write.inc"
#include "backend/detail/stmt/cgen_assign_com_prop.inc"
#include "backend/detail/stmt/cgen_assign_value_sem.inc"
    memObjLetScalar_ = savedLetScalar;
}


} // namespace vb6c3
