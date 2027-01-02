#include "backend/cgen.hpp"
#include "driver/detail/phase_timing.hpp"   // ai/030 续: inferExprType 累计统计
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// Fix <VBFlexGridDemo/GA 36766856082>: 内置函数与"控件自己声明的同名 Property"撞名时的
// 类型裁决。
//
// 背景: Task #40 (40960eb) 给 parseIdentifierOrCall 加了"使用点剥类型后缀",
// `Left$(Value, 1)` 到 cgen 时名字已是 `Left`; VBFlexGrid.ctl 自己声明了
// `Public Property Get Left() As Single`, 于是 inferExprType 的符号表支路命中这个
// **属性**符号 ⇒ 答 Single ⇒ `float _vb6_select_81 = vb6_Left(Temp, 1)` 把 BSTR
// 强转 float → C2440 (27 处)。剥后缀前名字是 `Left$`, 查不到该属性符号, 天然不撞。
//
// 口径 (刻意收窄): 只有"符号 kind 是 Property* **且** 该名字在内置函数表里"才启用,
// 其余一切照旧 —— 用户 Function 同名、普通变量、真·属性访问都不受影响。
// 返回类型按 VB6 内置函数语义给: 字符串类答 String, 整数类答 Long, 其余答 Variant
// (Variant 是既有兜底, 不会引入新的硬错)。
#include "backend/detail/expr/cgen_expr_ident_builtin_table.inc"
// 内置函数返回档的后端兜底表 (只覆盖语义层没有符号的那 16 枚, 见该文件头注释)。
#include "backend/detail/expr/cgen_builtin_return_type_table.inc"

static Vb6Type builtinFuncReturnTypeForShadowedProp(const std::string& nameLower) {
    static const std::unordered_set<std::string> kStrFuncs = {
        "left", "mid", "right", "trim", "ltrim", "rtrim", "lcase", "ucase",
        "space", "string", "str", "chr", "hex", "oct", "format", "strconv",
        "input", "command", "curdir", "environ", "dir", "date", "time", "monthname",
        "weekdayname", "error"
    };
    if (kStrFuncs.count(nameLower)) return Vb6Type::String;
    static const std::unordered_set<std::string> kLongFuncs = {
        "len", "lenb", "instr", "instrb", "asc", "cint", "clng", "cbyte",
        "freefile", "erl", "hour", "minute", "second", "weekday", "day",
        "month", "year", "abs", "sgn", "int", "fix"
    };
    if (kLongFuncs.count(nameLower)) return Vb6Type::Long;
    return Vb6Type::Variant;
}

// 判据: 符号是 Property* **且** 该名字在内置函数表里 ⇒ 这是"属性遮蔽了内置函数",
// 类型要按内置函数答 (见上注释)。剥 $ 后缀后比, 与 ident_builtin 的 lookupName 同口径。
static bool isPropShadowingBuiltinFunc(const Symbol* sym, const std::string& idName) {
    if (!sym) return false;
    if (sym->kind != SymbolKind::PropertyGet && sym->kind != SymbolKind::PropertyLet
        && sym->kind != SymbolKind::PropertySet) return false;
    std::string n = Symbol::toLower(idName);
    if (!n.empty() && n.back() == '$') n.pop_back();
    return kBuiltinFuncNames.count(n) != 0;
}

static Vb6Type cgenTypeForShadowedBuiltin(const std::string& idName) {
    std::string n = Symbol::toLower(idName);
    if (!n.empty() && n.back() == '$') n.pop_back();
    return builtinFuncReturnTypeForShadowedProp(n);
}

// 账 #231: "`对象.成员` 的成员是什么类型" 的唯一出口。控件身份判定 (ctrlTypeOfMemberObject)
// 与类型表 (controlPropType) 各只被这里问一次 —— 两个调用点 (inferExprTypeImpl 与
// isDefinitelyVariantExpr) 都走这一格，别再各自问表。
//
// 宿主可以是窗体上的内建控件（单枚 / 控件数组元素），也可以是**跨模块窗体的默认实例**
// (`frmMain.hWnd`)：后者不是控件，但它的属性同样出自 controlPropType 那张表。少了这一腿，
// `hWnd` 会掉进"按裸成员名查模块符号"的兜底并答 Variant ⇒ 比较面把 HWND 装箱成
// VariantObject ⇒ vb6_VarCmpLongEq 答 0 ⇒ `focused` 恒为 False ⇒ VBWolf 吞掉所有按键。
bool CCodeGen::ctrlMemberPropType(const Expr* obj, const std::string& memberName,
                                  Vb6Type& outType, FrmControlType* outCtrlType) const {
    FrmControlType ctlType = FrmControlType::Unknown;
    if (!ctrlTypeOfMemberObject(obj, ctlType)) return false;
    Vb6Type pt = controlPropType(ctlType, memberName);
    if (pt == Vb6Type::Unknown) return false;
    outType = pt;
    if (outCtrlType) *outCtrlType = ctlType;
    return true;
}

// --- cgen_util_type.cpp: 表达式类型推断 + Variant 判定 + 运行时参数 C 类型 ---


// ============================================================
void CCodeGen::visit(SimpleTypeRef& node) {}
void CCodeGen::visit(ArrayTypeRef& node) {}
void CCodeGen::visit(FixedStringTypeRef& node) {}

// ============================================================
// 模块 visit (generate()已按类别分派, 此处为空)
// ============================================================

void CCodeGen::visit(Module& node) {}

// ============================================================
// ai/032: 四档无符号/窄整型 (SByte/UInteger/ULong/ULongLong) 的映射唯一入口。
// 位宽口径: 阶梯对齐 8/16/32/64 —— U<x> 恒等于「<x> 的无符号版」,
// 与既有 Vb6Type::ULong=19 → uint32_t 完全吻合 (LongLong=64 位 ⇒ ULongLong=64 位无符号)。
// C 型这一侧与 mapType (cgen_base_type.cpp) 是同一份答案, 两处必须同步。
// ============================================================
bool CCodeGen::isNarrowIntVbType(Vb6Type t) {
    return t == Vb6Type::SByte || t == Vb6Type::UInteger
        || t == Vb6Type::ULong || t == Vb6Type::ULongLong;
}

Vb6Type CCodeGen::narrowIntTypeOfCType(const std::string& cType) {
    if (cType == "int8_t")   return Vb6Type::SByte;
    if (cType == "uint16_t") return Vb6Type::UInteger;
    if (cType == "uint32_t") return Vb6Type::ULong;
    if (cType == "uint64_t") return Vb6Type::ULongLong;
    return Vb6Type::Unknown;
}

// ai/032: 把操作数按**无符号**口径交给 helper (形参是 uint32_t / uint64_t)。
// Variant 操作数先 vb6_VariantToLongPtr 解包 —— 不用 vb6_VariantToLong: 后者只认
// VT_I4 家族, 对 VT_I8/VT_UI8 会答 0 (vb6_Shl 那一族同理, 见 cgen_expr_binary.cpp)。
std::string CCodeGen::asUnsignedOperand(const std::string& cExpr, const Expr& astExpr,
                                        const char* ctype) const {
    // P2 (A2): 真问句是「这段 C 是不是整只槽」—— 解包函数 vb6_VariantToLongPtr 只收
    // vb6_VARIANT。数组本体 (Array/Split/Filter 的 vb6_SafeArray1D*) 的 VB 类型虽是
    // Variant, 但不是槽: 先按类型问句判出来, 走 vb6_VariantFromValue 的 SafeArray 臂装箱,
    // 再解包；不许把载体直接递给收 vb6_VARIANT 的出口 (C2440)。
    bool isSlot = variantOperandAST(&astExpr);
    if (!isSlot) isSlot = isVariantSlot(cExpr, nullptr);
    if (isSlot) {
        return "(" + std::string(ctype) + ")vb6_VariantToLongPtr(" + cExpr + ")";
    }
    if (isVariantType(&astExpr)) {
        return "(" + std::string(ctype) + ")vb6_VariantToLongPtr(vb6_VariantFromValue("
             + cExpr + "))";
    }
    return "(" + std::string(ctype) + ")(" + cExpr + ")";
}

Vb6Type CCodeGen::intDivResultType(Vb6Type lt, Vb6Type rt) const {
    // MSDN "Data Types of Operator Results" 的 \ 表: 两个窄整型 (Boolean/SByte/Byte/
    // Short/UShort/Integer/UInteger) 的结果一律是 Long(64) —— 映射到 C3 的阶梯就是
    // "窄档一律落 Long(32)"。再宽的档按 promote 走, 与 `+ - *` 同一份有符号/无符号
    // 提升规则, 免得同一个表达式里"商"与"和"两个口径。
    Vb6Type p = TypeSystem::promote(lt, rt);
    switch (p) {
        case Vb6Type::Long:      return Vb6Type::Long;       // 窄档统一落这里
        case Vb6Type::LongLong:  return Vb6Type::LongLong;
        case Vb6Type::ULong:     return Vb6Type::ULong;
        case Vb6Type::ULongLong: return Vb6Type::ULongLong;  // 含 64 位混符号的兜底
        // SByte/Byte/Integer/UInteger/Boolean → Long; 浮点/Currency/Decimal/Variant →
        // Long (VB: `\` 的操作数先转整型, 结果类型是 Long)。
        default:                 return Vb6Type::Long;
    }
}

// ============================================================
// 表达式类型推断 (简化版, 用于Select Case等场景)
// ============================================================

// ai/030 续 (§性能, 2026-10-14): inferExprType 的按节点缓存。
// 背景 (VBFlexGridDemo 读数): inferExprType 263,641 次 / 18.4s —— 70µs/次。根因是
// 同一枚节点在一条语句里被反复下潜重推 (对象子树 × 若干辅助各推一遍, 每推一遍还带
// 全符号表线性扫描与 toLower 分配)。缓存口径:
//   · epoch 单调不减且**全局** —— AST 节点可能被两个 CCodeGen 实例先后访问 (EXE 的
//     逐模块实例与 DLL 的 dll_entry 实例), 各实例自行计数会撞车;
//   · 推 epoch 的两个边界: 每个过程入口 (visit(Sub/Function/Property)) 与
//     emitStmtList 的每条语句 —— 会改推断答案的表 (known*Vars_) 在体内中途的注册
//     (Dim/For Each/With 临时) 全落在语句边界上, 语句内表格不动, 正是缓存可复用的窗口;
//   · epoch==0 (首次推之前) 只算不存 —— 该窗口的表格状态不保证稳定。
static uint32_t g_inferCacheEpoch = 0;

void CCodeGen::bumpInferEpoch() { ++g_inferCacheEpoch; }

/* 账 #305 §11.157 (第一百七十四刀): 数组元素读的**声明元素档** —— 本刀只问一格:
 * Boolean。为什么只问这一格: 其余档 (Long/Integer/Byte/Double) 现在都走
 * `vb6_CStr(vb6_VariantFromValue(VB6_SA_AT(...)))` 那条装箱路，格式化结果与
 * 直接 CStrLong/CStrDbl 碰巧相同 (实测 Q1..Q4)；Boolean 不同 —— VB6 拼串交
 * "True"/"False"，装箱走 int32 归档交 "-1"。加档会让每一格数组元素都换形状，
 * 那是另一个刀的事；这一刀只把有实证差异的那一格补上。 */
bool CCodeGen::arrayElemIsDeclaredBoolean(const IndexOrCallExpr& call) const {
    if (!call.callee || call.positional.empty()) return false;
    if (call.callee->kind == ASTNodeKind::IdentifierExpr) {
        auto& id = static_cast<const IdentifierExpr&>(*call.callee);
        auto it = arrayElemTypes_.find(Symbol::toLower(id.name));
        return it != arrayElemTypes_.end() && it->second == Vb6Type::Boolean;
    }
    if (call.callee->kind == ASTNodeKind::MemberAccessExpr
        || call.callee->kind == ASTNodeKind::WithMemberExpr) {
        bool isArr = false;
        Vb6Type et = inferUdtFieldVb6Type(call.callee.get(), &isArr);
        return isArr && et == Vb6Type::Boolean;
    }
    return false;
}

Vb6Type CCodeGen::inferExprType(Expr& expr) const {
    C3ScopeTimer _c3t(1);   // ai/030 续: 累计统计计在包装层 (缓存命中也算一次问)
    const uint32_t ep = g_inferCacheEpoch;
    if (ep != 0 && expr.inferCacheEpoch == ep) return static_cast<Vb6Type>(expr.inferCacheType);
    Vb6Type t = inferExprTypeImpl(expr);
    expr.inferCacheEpoch = ep;
    expr.inferCacheType = static_cast<uint16_t>(t);
    return t;
}

Vb6Type CCodeGen::inferExprTypeImpl(Expr& expr) const {
    // §11.197 (第二百一十四刀): 裸写的**零参日期内建** `Now` / `Date` / `Time` 一律答 Date。
    // 为什么要问在最前面: 这三枚名字在解析成**标识符**还是**零参调用**上并不稳定 (两种写法并发),
    // 而无论哪一种, 旧路径都会给出非 Date 的答案 —— 标识符落到栈底 Variant, 零参调用落到
    // 符号表里那份登记。后果是 `CStr(Now)` 发成 `vb6_CStr(vb6_VariantFromValue(vb6_Now()))`,
    // 真机打 `2026/11/27 10:22:18`, C3 打裸序列号 `46353.4325925926` (P264 的 N1/N2)。
    // 同名局部变量/形参由 knownLocalVars_ 否决 (它们真有自己的类型)。
    if (expr.kind == ASTNodeKind::IdentifierExpr || expr.kind == ASTNodeKind::IndexOrCallExpr) {
        const IdentifierExpr* id197 = nullptr;
        bool bareZeroArg197 = true;
        if (expr.kind == ASTNodeKind::IdentifierExpr) {
            id197 = static_cast<const IdentifierExpr*>(&expr);
        } else {
            const auto& ic197 = static_cast<const IndexOrCallExpr&>(expr);
            if (ic197.callee && ic197.callee->kind == ASTNodeKind::IdentifierExpr
                && ic197.positional.empty()) {
                id197 = static_cast<const IdentifierExpr*>(ic197.callee.get());
            } else {
                bareZeroArg197 = false;
            }
        }
        if (id197 && bareZeroArg197) {
            const std::string lb197 = Symbol::toLower(id197->name);
            if ((lb197 == "now" || lb197 == "date" || lb197 == "time")
                && !knownLocalVars_.count(lb197)) {
                return Vb6Type::Date;
            }
        }
    }
    switch (expr.kind) {
        case ASTNodeKind::IdentifierExpr: {
            auto& id = static_cast<IdentifierExpr&>(expr);
            // 优先检查已知的变量类型集合 (局部变量在符号表中作用域可能不可达)
            std::string lower = id.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // Fix 161f: 无 As Type 但整数可折叠的 Const (符号表里 type=Variant)。
            // C 侧已 emit 成 `#define NAME (4127)`, 标识符也内联为数值; 若这里
            // 仍答 Variant, Declare 调用的实参会被包成
            // vb6_VariantToLong(LVM_GETHEADER) → C2440 "无法从 int 转换为
            // vb6_VARIANT" (extlist MListView SendMessage 实测)。按 Long 答。
            if (moduleIntConstValues_.count(lower)) return Vb6Type::Long;
            if (knownBstrVars_.count(lower)) return Vb6Type::String;
            if (knownSingleVars_.count(lower)) return Vb6Type::Single;
            // Fix 175: Date 必须先于 Double 判 (Date 变量同时登记在 knownDoubleVars_
            // 里以复用既有 double 取值路径, 口径同 Fix 117c 的 Single)。
            if (knownDateVars_.count(lower)) return Vb6Type::Date;
            // 账 #305 §11.162 (第一百七十九刀): 同理 Currency 也登记在 knownDoubleVars_
            // 里 (C 侧同为 double), 必须**先于 Double** 判 —— 否则 `c * 1` 这类算术的
            // promote 看不到 Currency 档。真机 P179: c*1 / c+0 / -c 都是 Currency(6)。
            if (knownCurrencyVars_.count(lower)) return Vb6Type::Currency;
            if (knownDoubleVars_.count(lower)) return Vb6Type::Double;
            // ai/022 W1: 必须先于 knownLongVars_ 判 (口径同 Fix 175 的 Date) ——
            // As Boolean 的 C 型与 Integer 同串, 只按 C 类型登记就永远看不见布尔。
            if (knownBoolVars_.count(lower)) return Vb6Type::Boolean;
            // 账 #123: 口径同 Fix 175 的 Date / W1 的 Boolean —— 登记过就必须由这张表答 Byte,
            // 让局部/形参 Byte 与模块级 Byte (走符号表那条支路) 给出同一份答案。
            if (knownByteVars_.count(lower)) return Vb6Type::Byte;
            // ai/032: SByte/UInteger/ULong/ULongLong 的局部/形参/返回槽。C 型
            // (int8_t/uint16_t/uint32_t/uint64_t) 不在上面任何一支, 且局部变量在
            // symTab_ 里不可达 ⇒ 以前落到 default 答 Variant (CStr/Debug.Print 就
            // 因此按有符号 32 位打, &HFFFFFFFF 变 -1)。必须由专属表先答。
            if (auto itNI = knownNarrowIntVars_.find(lower); itNI != knownNarrowIntVars_.end())
                return itNI->second;
            if (knownLongVars_.count(lower)) return Vb6Type::Long;
            if (knownLongPtrVars_.count(lower)) return Vb6Type::LongPtr;
            // Fix <vbeclipse> rev20 → 账 #159: 设计器 (.ctl/.pag) 模块内裸写的宿主
            // 伪成员 (ScaleWidth / hDC / hWnd / ScaleMode / Enabled …) 在 C 侧是 RTL
            // 全局量 (extern int32_t 等, vb6rtl_userctl.h), **不是** vb6_VARIANT。
            // 此前它们落到下面的符号表回退 —— 符号表里没有 (不是 VB6 声明的变量),
            // 于是答 Variant, 比较就发成 `vb6_VarCmpLongLt(&vb6_UserControl_ScaleWidth,
            // …)` (ucTabStrip.ctl:146 实测): 拿 int32_t* 当 vb6_VARIANT* 传 (RTL 签名
            // 是 vb6_VARIANT*, 16 字节), 读 4 字节对象的头 16 字节当 vt + lVal ⇒ 比较
            // 结果是垃圾。此前能编过只是因为 MSVC 把它当 C4133 指针类型不兼容警告放行。
            // 成员名与类型现在由 kHostPseudoRows 一处回答; requireBare=true 与本文件
            // 发射侧的 HPF_BARE 门同口径 (两条路必须答同一个数)。判据要求无同名局部
            // (Dim ScaleWidth As Long 要保住自己的类型), 与发射侧的 knownLocalVars_ 门一致。
            if (isDesignerModule_ && !knownLocalVars_.count(lower)) {
                Vb6Type hpT = Vb6Type::Unknown;
                if (hostPseudoValueType(isPropertyPageDesigner_ ? "PropertyPage" : "UserControl",
                                        lower, hpT, true)) {
                    return hpT;
                }
            }
            if (knownVariantVars_.count(lower)) return Vb6Type::Variant;
            // 检查符号表
            auto* sym = symTab_.lookup(id.name);
            if (!sym) sym = symTab_.lookupModule(id.name);
            // Fix <VBFlexGridDemo>: 属性遮蔽内置函数时按内置函数的类型答 (见文件头注释)。
            // 但**函数体内 `Name = expr` 引用返回槽**这一支例外 —— VB6 里 `Left = Extender.Left`
            // 在 `Public Property Get Left() As Single` 内部指的是 vb6_ret_Left (float),
            // 不是内置 Left$()。判据同 cgen_assign_value_sem.inc:5-12 —— currentProc_ 是
            // Function/PropertyGet 且名字等于本标识符时, 走返回槽 (sym->type)。
            // 修前: inferExprType 答 String ⇒ vb6_BSTR_AssignMove(&vb6_ret_Left, vb6_CStrDbl(...))
            //       ⇒ BSTR_Free 把 float 位当指针 ⇒ MainForm Form_Resize 一调 VBFlexGrid1.Left
            //       即 0xC0000005, 启动看不到界面。
            // 只改 IdentifierExpr 分支; IndexOrCallExpr 那一支 (本文件 178 行附近) 不动 ——
            // 那里 Left(Temp, 1) 就是真·内置函数调用。
            if (sym && isPropShadowingBuiltinFunc(sym, id.name)) {
                const bool isRetSlotSelfRef =
                    currentProc_
                    && (currentProc_->kind == SymbolKind::Function
                        || currentProc_->kind == SymbolKind::PropertyGet)
                    && Symbol::toLower(currentProc_->name) == Symbol::toLower(id.name);
                if (!isRetSlotSelfRef) return cgenTypeForShadowedBuiltin(id.name);
            }
            if (sym) return sym->type;
            break;
        }
        case ASTNodeKind::LiteralExpr: {
            auto& lit = static_cast<LiteralExpr&>(expr);
            if (lit.literalKind == LiteralKind::String) return Vb6Type::String;
            // C30-10 第四十七刀: `!` 后缀那一档是真的 Single（真 VB6 SG01/SG11/SG17 = 4/Single）。
            // 改前它被下面那一行连带答成 Double —— 而 `!` 在词法里已被吃掉，
            // 于是 `1.5!` 从字面量到装箱一路都是 VT_R8。
            if (lit.literalKind == LiteralKind::Single) return Vb6Type::Single;
            if (lit.literalKind == LiteralKind::Double
                || lit.literalKind == LiteralKind::Decimal)
                return Vb6Type::Double;
            // 账 #305 §11.296 (第四百五十九刀): `12.34@` 是 **Currency**。真机 (VB6Mini,
            // .temp/cur_real 的 C01/C04..C06/C17/C27/C30..C33): TypeName(12.34@) = "Currency"、
            // VarType(c * 2@) = 6、VarType(1.1@ * 2@) = 6、VarType(3 * 19.9999@) = 6。
            // 改前这里答 Double ⇒ 字面量装箱走 vb6_VariantDouble (5|Double), 连
            // `c * 2@` / `1.1@ * 2@` 也被乘法那一条规则 (Currency × Single/Double ⇒ Double)
            // 判成 Double。与语义层 semantic_analyzer_expr.cpp 的 LiteralExpr 臂同口径
            // (那边一直答 Currency, 是后端这份 oracle 走散了)。
            if (lit.literalKind == LiteralKind::Currency) return Vb6Type::Currency;
            if (lit.literalKind == LiteralKind::Boolean) return Vb6Type::Boolean;
            if (lit.literalKind == LiteralKind::Date) return Vb6Type::Date;
            // 装不进 32 位的 Long 字面量, cgen 实际发的是 64 位 (LL 后缀), 这里
            // 必须跟着答 LongLong。原先一律答 Long, 于是收窄检查把它当成"装得下"
            // 跳过 —— `l As Long: l = -9223372036854775807` 就从 Error 6 变成
            // 静默截成 1。类型口径要和实际发出的位宽一致, 否则检查等于没做。
            if (lit.literalKind == LiteralKind::Long
                && (lit.longValue < INT32_MIN || lit.longValue > INT32_MAX))
                return Vb6Type::LongLong;
            return Vb6Type::Long;
        }
        case ASTNodeKind::BinaryExpr: {
            auto& bin = static_cast<BinaryExpr&>(expr);
            // 字符串连接运算符 → String
            // §11.225 (第二百四十三刀): 但**两侧都能是 Null** 时结果可以是 Null
            // （真机 .temp/k233p: v = Null: w = Null: y = v & w ⇒ IsNull(y)=True）。
            // 这一格必须答 Variant，否则下游会把「可能是 Null 的串」当必真串用：
            // String 目标该报 94，Variant 目标该拿到 Null。
            if (bin.op == BinaryOp::Concat) {
                if (concatOperandCanBeNull(*bin.left) && concatOperandCanBeNull(*bin.right))
                    return Vb6Type::Variant;
                return Vb6Type::String;
            }
            // §11.226 (第二百四十四刀): `+` 的 Null 传播 —— 任一侧能是 Null（或 Empty
            // 字面量）时，发码交 vb6_VarAddV，C 表达式是整只 vb6_VARIANT ⇒ 这里必须答
            // Variant。与发码站同问 addNeedsVarArith226（一枚判据，两处同一个答案）。
            if (addNeedsVarArith226(expr)) return Vb6Type::Variant;
            // §11.227 (第二百四十五刀): 一侧 String、另一侧数值的 `+` 是**数值加法**
            // （发码站交 vb6_VarAddV），结果档由 VarAdd 自己定 ⇒ 这里必须答 Variant。
            // 不接这一句时 String 目标会把一枚 VARIANT 当 BSTR 用（或反着）。
            if (bin.op == BinaryOp::Add) {
                const Vb6Type lt227 = inferExprType(*bin.left);
                const Vb6Type rt227 = inferExprType(*bin.right);
                auto num227 = [](Vb6Type t) {
                    return t == Vb6Type::Long || t == Vb6Type::Integer
                        || t == Vb6Type::Byte || t == Vb6Type::Boolean
                        || t == Vb6Type::Double || t == Vb6Type::Single
                        || t == Vb6Type::Currency || t == Vb6Type::LongPtr
                        || t == Vb6Type::ULong || t == Vb6Type::SByte
                        || t == Vb6Type::UInteger || t == Vb6Type::ULongLong
                        || t == Vb6Type::LongLong;
                };
                if ((lt227 == Vb6Type::String && num227(rt227))
                    || (rt227 == Vb6Type::String && num227(lt227)))
                    return Vb6Type::Variant;
            }
            // 比较运算符 → Boolean
            // §11.262 (第二百八十刀): Like 的一侧可能是 Null（Null 字面量 / Variant 槽 /
            //   同族 V 出口）⇒ 发码站交 vb6_LikeNullV(...)，C 表达式是整只 vb6_VARIANT。
            //   这里必须同步答 Variant，否则 Variant 目标会把结构体当 bool 存、条件位
            //   也不会包 vb6_VariantToBool。判据与发码站共用 likeOperandMayNull 一处。
            if (bin.op == BinaryOp::Like
                && (likeOperandMayNull(bin.left.get()) || likeOperandMayNull(bin.right.get())))
                return Vb6Type::Variant;
            if (bin.op == BinaryOp::Eq || bin.op == BinaryOp::Neq ||
                bin.op == BinaryOp::Lt || bin.op == BinaryOp::Gt ||
                bin.op == BinaryOp::Le || bin.op == BinaryOp::Ge ||
                bin.op == BinaryOp::Like || bin.op == BinaryOp::Is)
                return Vb6Type::Boolean;
            // VB6 的 And/Or/Xor/Eqv/Imp 是**位运算**，结果类型只在
            // TypeSystem::bitwiseResult 一处写 (账 #216：以前这份 oracle 无条件答
            // Boolean，于是 `CStr(a Or b)` 打成 True、`vb6_ComPack*(hDC Or 0)` 装箱成
            // VT_BOOL —— 值一直是位的数，只是类型被问错)。
            if (bin.op == BinaryOp::And || bin.op == BinaryOp::Or ||
                bin.op == BinaryOp::Xor || bin.op == BinaryOp::Eqv ||
                bin.op == BinaryOp::Imp) {
                return TypeSystem::bitwiseResult(inferExprType(*bin.left),
                                                  inferExprType(*bin.right));
            }
            // 浮点除法 → Double。**但有一侧是 Variant 时必须答 Variant**（账 #305 §B145）：
            // 那一族的发码自第三十六刀起交运行期出口 vb6_VarDivV(...)，C 表达式的类型是整只
            // vb6_VARIANT；这里再答 Double 就是「oracle 与 C 表达式的型不一致」，实物 = 门 #517
            // 唯一那条真红：Charts 2020 ClsResizer.cls 的 COM 实参打包按 inferExprType 选型 ⇒
            // `vb6_ComPackDouble(一枚槽)` ⇒ C2440，两架构同形。
            // ⚠ 第三十七刀的订正（§B147）：这一问**必须与发码改道共用同一条判据的 AST 那一半**
            // (variantOperandAST)，不能拿 inferExprType 的递归答案当「操作数是槽」。改前就是两
            // 条答案：oracle 看 inferExprType、改道看 C 文本前缀表，于是「AST 说是 Variant 而
            // 文本表读不出」那一族（实测：Variant 数组的元素访问、UC 宿主伪成员 TextHeight、
            // Screen_TwipsPerPixelY）压根没改道，却被这条 oracle 答成 Variant ⇒ 消费点不提取
            // 也不取整 ⇒ 浮点进窄整型目标静默截断。改吃 AST 那一半之后方向性是构造性的：
            // 改道 = AST ∪ 文本 ⊇ oracle = AST。
            // P2 (A1): 这一问是「操作数的 **VB 类型**是不是 Variant」—— 数组本体也算
            // (Array/Split/Filter、Variant() 返回)。改道站 (cgen_expr_binary.cpp 的
            // routeOperand86) 必须吃它的超集 (文本 ∪ 已知变量 ∪ isVariantType)，于是
            // 「oracle 答 Variant」仍然蕴含「改道接走了、两侧都装箱成交出的槽」。
            if (bin.op == BinaryOp::Div) {
                if (isVariantType(bin.left.get()) || isVariantType(bin.right.get()))
                    return Vb6Type::Variant;
                // C30-10 第四十七刀: Single 参与时 `/` 仍答 **Single**（真 VB6 SG07
                // `1.5!/2` = 4/Single、SG08 `1.5!/1.5!` = 4）；纯整型才升 Double
                // （F10 `7/2`、F18 = 5/Double）。Double/Currency/Decimal 参与时按原口径答
                // Double —— 那三档没在真 VB6 上量过，不猜。
                {
                    Vb6Type lt = inferExprType(*bin.left);
                    Vb6Type rt = inferExprType(*bin.right);
                    const bool lSingle = (lt == Vb6Type::Single);
                    const bool rSingle = (rt == Vb6Type::Single);
                    auto widerThanSingle = [](Vb6Type t) {
                        return t == Vb6Type::Double || t == Vb6Type::Currency ||
                               t == Vb6Type::Decimal;
                    };
                    if ((lSingle || rSingle) && !widerThanSingle(lt) && !widerThanSingle(rt))
                        return Vb6Type::Single;
                }
                return Vb6Type::Double;
            }

            // 移位 Shl/Shr: 结果类型 = **左操作数**类型, 窄整型抬到 32 位。
            // MSDN 的移位表就是"把移位当一元运算作用在左操作数上" —— 右操作数只是
            // 计数, 不参与结果类型; 改前这里走 promote(左, 右) 会把 `u >> 4`
            // (u As ULong) 按"混符号"提升成 LongLong, 与发码层投回的 uint32_t 两个口径。
            // 口径与 cgen_expr_binary.cpp 的 castBack 同一份 (那边也只看左操作数)。
            if (bin.op == BinaryOp::Shl || bin.op == BinaryOp::Shr) {
                Vb6Type lS = inferExprType(*bin.left);
                switch (lS) {
                    case Vb6Type::SByte: case Vb6Type::Byte:
                    case Vb6Type::UInteger: case Vb6Type::Integer:
                    case Vb6Type::Boolean: case Vb6Type::Long:
                        return Vb6Type::Long;          // 窄档抬到 32 位
                    case Vb6Type::ULong: case Vb6Type::LongLong:
                    case Vb6Type::ULongLong: case Vb6Type::LongPtr:
                        return lS;
                    default: return Vb6Type::LongLong; // 浮点/Variant/Unknown: C 侧是 int64 中间量
                }
            }

            // 算术运算符: 提升左右类型
            {
                Vb6Type lt = inferExprType(*bin.left);
                Vb6Type rt = inferExprType(*bin.right);
                // C30-10 第四十七刀: `^` 恒答 **Double**，与操作数档无关 —— 真 VB6
                // F13 `2^2` = 5/Double（刀四十六已钉）、SG10 `1.5!^2` = 5/Double。
                // 改前它走 promote ⇒ Single 参与时答 Single（SG10 实测 4）。
                if (bin.op == BinaryOp::Pow) {
                    if (inferExprType(*bin.left) == Vb6Type::Variant ||
                        inferExprType(*bin.right) == Vb6Type::Variant)
                        return Vb6Type::Variant;
                    return Vb6Type::Double;
                }
                // Fix 175: VB6 日期算术 —— `Date ± 数值` 仍是 Date, `Date - Date` 是
                // 天数差 (Double), `*` `\` `Mod` `^` 无日期语义按数值处理。
                // TypeSystem::isNumeric(Date)==false, 交给 promote 会掉出数值阶梯。
                if (lt == Vb6Type::Date || rt == Vb6Type::Date) {
                    if (bin.op == BinaryOp::Add) return Vb6Type::Date;
                    if (bin.op == BinaryOp::Sub)
                        return (lt == Vb6Type::Date && rt == Vb6Type::Date)
                                   ? Vb6Type::Double : Vb6Type::Date;
                    return Vb6Type::Double;
                }
                // ai/032: `\` / `Mod` 的结果类型与"发哪一条 helper"必须是**同一份判据**
                // (intDivResultType, 定义在 cgen_util_type.cpp 的 asUnsignedOperand 旁)。
                // 改前这里自带一套"任一侧 ULong/ULongLong 就答无符号", 与 promote 的
                // 有符号/无符号提升规则各写一遍 —— `2 \ u` 这类换边写法就会漂移。
                if (bin.op == BinaryOp::IntDiv || bin.op == BinaryOp::Mod)
                    return intDivResultType(lt, rt);
                // 账 #305 §11.162 (第一百七十九刀): `*` 的货币规则与 `+` `-` 不同。
                // 真机 P179: c*1.5 (A8) / 1.5*c (A9) / c*d (B2) 都是 **Double(5)**
                // 且不圈 (B2 打 102.48525225); 而 c*1 (A1) / c*2 (A6) / c*i (A7) /
                // c*10000& (C1) 是 Currency(6)。+ - 则相反: c+0.5 (A10) / c+d (B1) /
                // c+s (B3) 都回到 Currency 并圈到 4 位 (B3 真机 20.247, 改前我们打
                // 20.2469998703003)。promote 的 Currency 档比 Double 高, 对 + - 正好
                // 是想要的, 对 * 会把浮点乘法也算回币 —— 所以只在 * 这里拦一道。
                // ⚠ 只拦「Currency × Single/Double」这一对。不能写成「有一侧是
                // Single/Double 就答 Double」—— 那会把 Single*Single (VB6 仍是
                // Single 4) 一并拉成 Double, 实测全语料 16 条发码漂移全是这个误伤。
                // EBuilder FrmMain: `num * CStr(...)` / `num - CStr(...)` — VB6 treats a
                // String operand of `-` / `*` as a number (cgen folds it via vb6_NumVal ⇒
                // double). Without this, promote(Long, String) answered Variant and the
                // enclosing Trim(...) saw a Variant arg and skipped numeric→BSTR folding.
                if (bin.op == BinaryOp::Sub || bin.op == BinaryOp::Mul) {
                    if (lt == Vb6Type::String) lt = Vb6Type::Double;
                    if (rt == Vb6Type::String) rt = Vb6Type::Double;
                }
                if (bin.op == BinaryOp::Mul) {
                    const bool lCur15 = (lt == Vb6Type::Currency);
                    const bool rCur15 = (rt == Vb6Type::Currency);
                    const bool lFloat15 = (lt == Vb6Type::Single || lt == Vb6Type::Double);
                    const bool rFloat15 = (rt == Vb6Type::Single || rt == Vb6Type::Double);
                    if ((lCur15 && rFloat15) || (rCur15 && lFloat15))
                        return Vb6Type::Double;
                }
                return TypeSystem::promote(lt, rt);
            }
        }
        case ASTNodeKind::UnaryExpr: {
            auto& un = static_cast<UnaryExpr&>(expr);
            // 同上：`Not` 对数值是按位取反，口径只在 TypeSystem::logicalNotResult 一处。
            if (un.op == UnaryOp::Not) {
                return TypeSystem::logicalNotResult(inferExprType(*un.operand));
            }
            return inferExprType(*un.operand);
        }
        case ASTNodeKind::IndexOrCallExpr: {
            // 函数调用: 返回函数返回类型
            auto& call = static_cast<IndexOrCallExpr&>(expr);

            // 账 §56.59（C2440 桶 F）: 控件数组元素的档位 = 该控件的**默认成员**档。
            // 通用控件默认按 Text（String）答，而工程内 UC 的 VB_UserMemId=0 默认成员
            // 可以是数值（PhotoDemon pdSpinner.Value ⇒ Double）：读发码按默认成员交
            // double，实参站却按 String 直通 ⇒ BSTR 形参收到裸 double = C2440
            // （FormCustomFilter.c 1209/1213）。String/Variant/Unknown 保持原判。
            // 这里只问 ctrlDefaultPropForSpec（规格档），不走 ctrlDefaultPropOf ——
            // 后者是发码站的**唯一消费者**，判据 A7 钉着它的调用面，类型推断不新增。
            if (call.callee && !call.positional.empty()
                && call.callee->kind == ASTNodeKind::IdentifierExpr) {
                const std::string caLow = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*call.callee).name);
                auto itFC = knownFormControls_.find(caLow);
                if (itFC != knownFormControls_.end()) {
                    std::string tnFC;
                    auto itTN = knownFormControlTypeNames_.find(caLow);
                    if (itTN != knownFormControlTypeNames_.end()) tnFC = itTN->second;
                    const CtrlDefaultProp fcCA = ctrlDefaultPropForSpec(itFC->second, tnFC);
                    if (fcCA.folds
                        && fcCA.valueType != Vb6Type::Unknown
                        && fcCA.valueType != Vb6Type::Variant
                        && fcCA.valueType != Vb6Type::String) {
                        return fcCA.valueType;
                    }
                }
            }

            // §11.157 (第一百七十四刀): Boolean 数组元素读 = Boolean。
            // 声明侧那一问在 arrayElemIsDeclaredBoolean 一处 (表 = arrayElemTypes_ /
            // inferUdtFieldVb6Type)。答 Boolean 之后: 拼串站走 vb6_CStrBool
            // ("True"/"False")，而 `元素 And True` 这一形也跟着回到 Boolean
            // (以前元素答 Variant ⇒ And 降成 int32 ⇒ 拼串打 "-1")。
            if (arrayElemIsDeclaredBoolean(call)) return Vb6Type::Boolean;

            // 账 #305 §11.164 (第一百八十一刀): Currency 数组元素读 = Currency。
            // 不答 Currency 就两处都错: 元素赋值不套 vb6_CCur（10.123456 直接存）、
            // 装箱走 _Generic 答 VT_R8。真机 P186: A1 6|Currency|10.1235。
            // 表与 Boolean 那一问同一张 (arrayElemTypes_ / inferUdtFieldVb6Type)。
            if (call.callee && !call.positional.empty()) {
                bool isArr164 = false;
                Vb6Type et164 = Vb6Type::Unknown;
                if (call.callee->kind == ASTNodeKind::IdentifierExpr) {
                    auto& id164 = static_cast<const IdentifierExpr&>(*call.callee);
                    auto it164 = arrayElemTypes_.find(Symbol::toLower(id164.name));
                    if (it164 != arrayElemTypes_.end()) {
                        et164 = it164->second;
                        isArr164 = true;
                    }
                } else if (call.callee->kind == ASTNodeKind::MemberAccessExpr
                           || call.callee->kind == ASTNodeKind::WithMemberExpr) {
                    et164 = inferUdtFieldVb6Type(call.callee.get(), &isArr164);
                }
                if (isArr164 && et164 == Vb6Type::Currency) return Vb6Type::Currency;
            }

            // C30-11 第八十刀 (§B228): `Len(<数值变量>)` 的真机档位是 **Integer**。
            // 真机探针 (`.temp/k78/lena.bas` D1/D2): Len(Integer 变)=2 / Len(Long 变)=4，
            // TypeName 都答 **Integer**；Len("abc") 与 Len(<Variant>) 仍答 **Long**。
            // 为什么是 Integer: 这两格在 VB6 里是**编译期常量**（存储宽度），而 VB6 把
            // 装得下的常量定为 Integer—— 与 Len 的声明返回 Long 不矛盾。
            // 只认「一个实参 + 数值档」，字符串/Variant/对象一概不拦（那两档仍走 Long）。
            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr
                && call.positional.size() == 1) {
                auto& idLen80 = static_cast<IdentifierExpr&>(*call.callee);
                if (Symbol::toLower(idLen80.name) == "len") {
                    const Vb6Type tArg80 = inferExprType(*call.positional[0]);
                    if (tArg80 == Vb6Type::Byte || tArg80 == Vb6Type::Boolean
                        || tArg80 == Vb6Type::Integer || tArg80 == Vb6Type::Long
                        || tArg80 == Vb6Type::LongPtr || tArg80 == Vb6Type::LongLong
                        || tArg80 == Vb6Type::Single || tArg80 == Vb6Type::Double
                        || tArg80 == Vb6Type::Currency || tArg80 == Vb6Type::Date) {
                        return Vb6Type::Integer;
                    }
                }
            }

            // C3 扩展 (ai/032): `If(cond, a, b)` 三元的结果类型必须**自己算**, 不能
            // 沿用 addBuiltinFunc 登记的 Variant 兜底 —— 那个登记只是让语义层知道
            // "这个名字存在"。发码层发的是 C 的 `?:`, 真实 C 类型由两个分支按通常
            // 算术转换决定; 判成 Variant 会让下游套 vb6_VariantToString(<BSTR>) →
            // C2440 (实测: `P If(0 > 0, "p", "n")` 传给 String 形参时炸)。
            // 口径与 C 对齐: 同型取该型; 都数值取提升; 任一支 String 取 String;
            // 其余 (对象/UDT/混不入) 回 Variant, 由调用点自己想办法。
            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr
                && call.positional.size() == 3) {
                auto& idIf = static_cast<IdentifierExpr&>(*call.callee);
                if (Symbol::toLower(idIf.name) == "if") {
                    Vb6Type tTrue = inferExprType(*call.positional[1]);
                    Vb6Type tFalse = inferExprType(*call.positional[2]);
                    if (tTrue == tFalse) return tTrue;
                    if (TypeSystem::isNumeric(tTrue) && TypeSystem::isNumeric(tFalse))
                        return TypeSystem::promote(tTrue, tFalse);
                    if (tTrue == Vb6Type::String || tFalse == Vb6Type::String)
                        return Vb6Type::String;
                    return Vb6Type::Variant;
                }
            }

            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<IdentifierExpr&>(*call.callee);
                auto* sym = symTab_.lookup(id.name);
                if (!sym) sym = symTab_.lookupModule(id.name);
                // Fix <VBFlexGridDemo>: 同上 —— 属性遮蔽内置函数时按内置函数的类型答,
                // 否则 `float _vb6_select_81 = vb6_Left(Temp, 1)` 把 BSTR 强转 float (C2440)。
                if (sym && isPropShadowingBuiltinFunc(sym, id.name)) {
                    return cgenTypeForShadowedBuiltin(id.name);
                }
                // 账 #305 §B219 (第七十一刀): 六枚 Null 传播族 (Len/Trim/LTrim/RTrim/UCase/LCase)
                // 在实参是整只 Variant 槽时, 发码站改道到 *V 出口 —— 交回来的是整只 VARIANT,
                // 所以**返回档就是 Variant** (不是 Long/String)。判据只许问 nullFamilyVExitCName
                // (发码站同用), 不许在这里另写一份名单。
                // 缺这一格时实测: `For i = 1 To Len(nv)` ⇒ `int32_t i_end = vb6_LenV(nv)`,
                // `Debug.Print UCase(nv)` ⇒ vb6_DebugWriteBSTR(VARIANT), `If Trim(nv) = "a"`
                // ⇒ vb6_StrCmp(VARIANT, BSTR) —— 三形都是 C2440。
                if (!nullFamilyVExitCName(call).empty()) return Vb6Type::Variant;
                // 账 #305 §11.166 (第一百八十三刀): Abs/Int/Fix/Round 在 **Currency 实参**上
                // 保持 Currency（真机 P191: M1..M4/M6/M7/M9/M10 全部 6|Currency）。
                // §11.204 (第二百二十一刀): Date 实参保持 Date（真机 P283: VarType(Int(t)) = 7、
                // CStr(Int(t)) = "2021/3/4"、IsDate(Int(t)) = True）；§11.205 把 Abs/Round 也接进来。
                // §11.207 (第二百二十四刀): 把这两条前账**合并成一条**——「返回子类型 = 实参子类型」
                // 本来就是一个决定，继续按名字长名单只会越接越碎。真机 .temp/k224p/P298 十档矩阵：
                //   Integer→2  Long→3  Single→4  Currency→6  Byte→17  Double→5  Date→7
                //   Boolean→2（值为 -1），Int(2.5)/Round(2.5) 这种字面量仍是 5|Double。
                // 语料里没有人重定义这四个名字（门 §R19 钉着），所以这一问不看符号种类。
                {
                    const std::string lb183 = Symbol::toLower(id.name);
                    if ((lb183 == "abs" || lb183 == "int" || lb183 == "fix" || lb183 == "round")
                        && !call.positional.empty() && call.positional[0]
                        && call.positional.size() <= 2) {
                        // `Dim i As Integer` 在符号表里记成 Long（C 侧 int32_t），真正的
                        // Integer 身份住在 knownIntVars_（与 isNarrowIntExpr 同一枚尺）——
                        // 先问它，否则 Round(i) 会答 3|Long（真机 K5 = 2）。
                        if (isNarrowIntExpr(call.positional[0].get())) return Vb6Type::Integer;
                        switch (inferExprType(*call.positional[0])) {
                        case Vb6Type::Integer:
                        case Vb6Type::Long:
                        case Vb6Type::Single:
                        case Vb6Type::Double:
                        case Vb6Type::Currency:
                        case Vb6Type::Date:
                        case Vb6Type::Byte:
                            return inferExprType(*call.positional[0]);
                        case Vb6Type::Boolean:
                            return Vb6Type::Integer;   /* VB6: Int(CBool(True)) = 2|Integer */
                        default:
                            break;
                        }
                    }
                }
                if (sym) return sym->type;
                // 语义层 builtin_funcs.inc 没登记、但 cgen 发射表里有名字的那一族
                // (LenB / InStrB / LeftB / TypeOf / LoadRes* …)。没有这一问时它们一律
                // 落到函数末尾的 Variant 兜底, 消费点会把标量/串按整只槽处理。见
                // cgen_builtin_return_type_table.inc 的逐名依据与移除前提。
                {
                    Vb6Type fb = builtinReturnTypeFallback(id.name);
                    if (fb != Vb6Type::Unknown) return fb;
                }
            }
            // P26: 类实例方法调用 a.Method(args) → callee是MemberAccessExpr
            // 需要查询成员函数的返回类型, 而非直接fallback到Variant
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                return inferExprType(*call.callee);
            }
            break;
        }
        case ASTNodeKind::MemberAccessExpr: {
            auto& ma = static_cast<MemberAccessExpr&>(expr);
            // C30-11 后记: 前期绑定 COM 成员的 **Boolean 返回** —— 只开这一档, 其余返回类型
            // 保持原判 (整张表一键放宽影响面太大)。为什么要答: `v = fso.FileExists(p)` /
            // CStr(...) / Debug.Print 都按 inferExprType 选档, 以前一律答 Variant ⇒
            // 装箱成 VT_I4(-1) / CStr 答 "-1", 而 VB6 是 Variant(Boolean) / "True"。
            {
                if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                    auto& ro = static_cast<IdentifierExpr&>(*ma.object);
                    auto itc = knownTypedComVars_.find(Symbol::toLower(ro.name));
                    // C4 口径: comMethods 只有 comSigViewOf 一个读出口 —— 这里问
                    // comMemberReturnsBoolean (它内部转调那一个出口)。
                    if (itc != knownTypedComVars_.end()
                        && comMemberReturnsBoolean(itc->second, ma.memberName)) {
                        return Vb6Type::Boolean;
                    }
                    // Raw WebView2 getters: mirror the companion TLB return type so the
                    // caller's argument/coercion pass does not mistake a Long pointer
                    // return (e.g. DocumentTitle) for a same-named class String property
                    // via the lookupModule(memberName) fallback below.
                    if (itc != knownTypedComVars_.end()
                        && isRawVtableSymbol(itc->second)) {
                        ComSigView sv = comSigViewOf(itc->second, ma.memberName);
                        if (sv.found && sv.sig && sv.sig->returnType != Vb6Type::Unknown) {
                            return sv.sig->returnType;
                        }
                    }
                }
            }
            // C30-2: TabStrip 集合链的类型 —— 必须排在下面所有分支之前。
            // 为什么要紧：`CStr(TabStrip1.Tabs.Count)` 这形若判成 Unknown/Variant,
            // 发码就套 `vb6_CStr(vb6_VariantFromValue(void*))` ⇒ 真跑打**空**（实测改前
            // `"cap=" & Tabs(n).Caption` 就是这么空的）。
            // 与读/写侧共用 tabStripChainViewOf 这一条判形，不另开名单。
            {
                TabChainView tvTs;
                if (tabStripChainViewOf(&expr, tvTs)) {
                    if (tvTs.sub == "tabs" && tvTs.member == "count") return Vb6Type::Long;
                    if (tvTs.member == "index" || tvTs.member == "image") return Vb6Type::Long;
                    if (tvTs.member == "caption" || tvTs.member == "key"
                        || tvTs.member == "tooltiptext" || tvTs.member == "tooltip") return Vb6Type::String;
                    if (tvTs.member == "selected") return Vb6Type::Boolean;
                }
            }
            // C29-1a + P20-42 + 账 #229 + 账 #231: 对象是窗体上的已知控件 (单枚**或**数组
            // 元素) 时, 属性类型**只问 controlPropType 这一张表**。
            // 为什么必须问在这条 case 的**最前面**: 兜底那条 lookupModule(memberName) 按成员
            // **裸名**查模块级符号, 凡是与模块级/内置符号同名的控件属性都会被顶掉 ——
            // 实测 `SSTab1.Tab` 撞上返回 BSTR 的内置函数 `Tab` → 判成 String → Debug.Print
            // 拼接不套 vb6_CStr(vb6_VariantFromValue(...)) → 而 RTL 的 vb6_SSTab_GetTab 返回
            // int32_t → 整数当 BSTR 指针解引用 → 0xC0000005。控件数组那一形 (`uArr(0).Left`)
            // 以前根本不进这条规则, 掉进同一个坑 (账 #229)。
            // 只认内建控件类型: 工程内 .ctl 宿主同名属性由它自己的符号表说话 (表内那道闸)。
            {
                Vb6Type pt = Vb6Type::Unknown;
                if (ctrlMemberPropType(ma.object.get(), ma.memberName, pt)) return pt;
            }
            // P24-12: Err对象特殊处理
            if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& objId = static_cast<IdentifierExpr&>(*ma.object);
                std::string objLower = objId.name;
                std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
                if (objLower == "err") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "number") return Vb6Type::Long;
                    if (memLower == "description" || memLower == "source") return Vb6Type::String;
                    if (memLower == "helppath" || memLower == "helpfile") return Vb6Type::String;
                    // §11.219 (第二百三十六刀): HelpContext 是 **Long**, 不是 String。
                    // 旧行把它与 HelpFile 排在一条“一律 String”的臂里 ⇒ `"n=" & Err.HelpContext`
                    // 拼接不套 vb6_CStrLong, 整数 42 当 BSTR 指针传 ⇒ 0xC0000005（本刀探针实测）。
                    if (memLower == "helpcontext") return Vb6Type::Long;
                    if (memLower == "lastdllerror") return Vb6Type::Long;
                }
                // 第二步: App 的四个 BSTR 成员 —— 删掉 C 出口名表之后, 读侧折叠
                // (cgen_expr_member_form_builtin.inc 折成 vb6_App_Title() 等) 的类型
                // 必须由这里答 String, 否则 Print #/Write # 会把 BSTR 指针当数值截断。
                // 权威 = src/rtl/core/vb6rtl/vb6rtl_system.c 的 vb6_App_Title/EXEName/Path/HelpFile
                // (四个出口都返回 BSTR); 不是按名字猜。
                if (objLower == "app") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "title" || memLower == "exename" ||
                        memLower == "path" || memLower == "helpfile") return Vb6Type::String;
                    // 第387/388格: 信息串六枚与 LogPath 也是 BSTR 出口（与 Title 同形折叠）。
                    // 不登记它们的话, `Print #f, App.CompanyName` 这种**直递**形会把 BSTR
                    // 指针当数值截断（拼接形因为走 VariantFromValue 看不见）；
                    // PrevInstance 在 VB6 里是 Boolean —— 第388格实测：拼串答 False、
                    // CStr 答 False、Integer 赋值答 0、TypeName 答 Boolean。
                    if (memLower == "logpath" || memLower == "companyname" ||
                        memLower == "productname" || memLower == "filedescription" ||
                        memLower == "legalcopyright" || memLower == "legaltrademarks" ||
                        memLower == "comments" ||
                        memLower == "oleserverbusymsgtitle" ||
                        memLower == "oleserverbusymsgtext" ||
                        memLower == "olerequestpendingmsgtitle" ||
                        memLower == "olerequestpendingmsgtext") return Vb6Type::String;
                    if (memLower == "previnstance" ||
                        memLower == "taskvisible" ||
                        memLower == "oleserverbusyraiseerror" ||
                        memLower == "nonmodalallowed" ||
                        memLower == "unattendedapp" ||
                        memLower == "retainedproject") return Vb6Type::Boolean;
                    // 第389格: 版本三档在 VB6 里是 **Integer**、hInstance 是 **Long**
                    // （真机 TypeName 读数 A/B/C=Integer、D=Long）。不登记时它们答 Unknown，
                    // `TypeName(App.Major)` 会经 VariantFromValue(int32) 答 Long。
                    if (memLower == "major" || memLower == "minor" ||
                        memLower == "revision" || memLower == "startmode") return Vb6Type::Integer;
                    if (memLower == "oleserverbusytimeout" ||
                        memLower == "olerequestpendingtimeout" ||
                        memLower == "logmode" || memLower == "threadid") return Vb6Type::Long;
                    // 句柄档：**LongPtr**，不是 Long。VB6 是 32 位，但 C3 要同时出 x86/x64；
                    // x64 上的句柄/指针是 64 位，按 Long 截断会丢高ز 32 位。
                    // （TypeName 因此会随架构变，夹具不断言这一点。）
                    if (memLower == "hinstance" || memLower == "hinstancehnd") return Vb6Type::LongPtr;
                }
                // b990: Screen 的 ActiveControl / ActiveForm 是 HWND (指针宽);
                // Printer.hDC 是 HDC (指针宽). x64 不许答 Long 被截断.
                if (objLower == "screen") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "activecontrol" || memLower == "activeform") return Vb6Type::LongPtr;
                }
                if (objLower == "printer") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "hdc") return Vb6Type::LongPtr;
                    // b996: _Printer remaining properties (types mirror the typelib).
                    if (memLower == "devicename" || memLower == "port" || memLower == "drivername"
                        || memLower == "fontname" || memLower == "fonts") return Vb6Type::String;
                    // NOTE: ScaleWidth/ScaleHeight are host pseudo-member names of the form
                    // table; the dedicated Printer type inference is omitted for those two so
                    // check_host_pseudo_table stays clean (RTL getters return float anyway).
                    // b996-new Single members only: ScaleX/Y, TextWidth/Height and
                    // ScaleMode predate this blade and keep their legacy emitted shape.
                    if (memLower == "fontsize" || memLower == "scaleleft" || memLower == "scaletop"
                        || memLower == "twipsperpixelx" || memLower == "twipsperpixely") return Vb6Type::Single;
                    if (memLower == "fontbold" || memLower == "fontitalic" || memLower == "fontstrikethru"
                        || memLower == "fontunderline" || memLower == "fonttransparent"
                        || memLower == "trackdefault" || memLower == "righttoleft") return Vb6Type::Boolean;
                    // ScaleMode left unknown on purpose: pd_printer_data_props pins
                    // its legacy emitted shape (vb6_ChkLong(vb6_Printer_ScaleMode())).
                    if (memLower == "page" || memLower == "fontcount"
                        || memLower == "drawstyle" || memLower == "fillstyle" || memLower == "drawmode"
                        || memLower == "orientation" || memLower == "papersize"
                        || memLower == "paperbin" || memLower == "colormode" || memLower == "duplex") return Vb6Type::Integer;
                    if (memLower == "zoom" || memLower == "fillcolor") return Vb6Type::Long;
                }
                // Clipboard 对象成员返回档: GetText -> String, GetFormat -> Boolean,
                // GetData -> Variant (句柄数值按 Variant 返回，同 VB6Mini 实测 TypeName=Long)。
                if (objLower == "clipboard") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "gettext") return Vb6Type::String;
                    if (memLower == "getformat") return Vb6Type::Boolean;
                    if (memLower == "getdata") return Vb6Type::Variant;
                    if (memLower == "clear" || memLower == "settext" || memLower == "setdata")
                        return Vb6Type::Unknown;
                }
            }
            // 账 #159: 限定形态的宿主伪成员 (<UserControl|PropertyPage|Extender|
            // Ambient>.<成员>) 与裸名那一路**同源** —— 都问 kHostPseudoRows。
            // 此前这里是第五份成员名清单 (7 枚, 一律答 Long, 且不含 hWnd/hDC/
            // ScaleMode/Extender/Ambient) ⇒ 同一个值写 `ScaleWidth` 答 Long、写
            // `UserControl.hWnd` 两边都不答 ⇒ 装箱比较恒假。MouseUp 里
            // `X < ScaleWidth` 恒假 → RaiseEvent Click 永不触发 (czUI 实测) 就是它。
            if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                const IdentifierExpr& objIdHp = static_cast<const IdentifierExpr&>(*ma.object);
                const std::string objLowerHp = Symbol::toLower(objIdHp.name);
                if (hostPseudoIsObject(objLowerHp)) {  // 账 #278 §B120: 这一问由那张表答
                    Vb6Type hpT = Vb6Type::Unknown;
                    if (hostPseudoValueType(objLowerHp, ma.memberName, hpT, false)) {
                        return hpT;
                    }
                }
            }
            // Fix 220d: `<宿主>.<宿主对象>` 形 (UserControl.Ambient / UserControl.Extender /
            // PropertyPage.Ambient …) —— 这个成员访问的结果**仍是宿主伪对象本身**, 它的成员
            // (如 .Font / .Left) 在生成码里是结构体字段/独立全局 (vb6_UserControl_Ambient.Font),
            // 不是后期绑定读。
            // 必须在这里返回 Unknown 拦住下面的 Fix 220: 否则 Fix 220 会顺着
            // `inferExprType(UserControl) == Variant` (兜底) 把 `.Ambient` 答成 Variant,
            // 外层 `.Font` 再答 Variant ⇒ comPackExpr 选 vb6_ComPackValue 而非
            // vb6_ComPackObject ⇒ 生成的 exe 起来即崩。
            // 实测 Charts 2020 生成码 diff 的残留就是这个形状
            //   `- vb6_ComPackObject(vb6_UserControl_Ambient.Font)`
            //   `+ vb6_ComPackValue(vb6_UserControl_Ambient.Font)`
            // (LabelPlus.c / ucTreeMaps.c)。
            if (hostPseudoIsObject(Symbol::toLower(ma.memberName))) return Vb6Type::Unknown;
            // Fix 081i: UDT字段访问 — 先查找UDT成员类型，避免lookupModule
            // 匹配到内置函数(如Left→String)导致类型推断错误
            {
                std::string udtCType = inferUdtTypeOfExpr(*ma.object);
                if (!udtCType.empty()) {
                    const std::string prefix = "vb6_type_";
                    if (udtCType.size() > prefix.size()
                        && udtCType.compare(0, prefix.size(), prefix) == 0) {
                        std::string udtName = udtCType.substr(prefix.size());
                        Symbol* udtSym = symTab_.lookupModule(udtName);
                        if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                            std::string memLower = ma.memberName;
                            std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                            for (auto& mi : udtSym->udtMembers) {
                                std::string miLower = mi.name;
                                std::transform(miLower.begin(), miLower.end(), miLower.begin(), ::tolower);
                                if (miLower == memLower) {
                                    return mi.type;  // 找到UDT字段，返回其Vb6Type
                                }
                            }
                            // Fix 084o-2: UDT 已确认但字段未找到 → 字段类型未知, 返回 Unknown.
                            // 不要回退 lookupModule(memberName): 成员名是字段名而非模块符号,
                            // 可能误匹配模块级同名符号 (如 SourceFile 变量) 导致类型误判为 String.
                            // Fix 090ab: 也不应返回 Variant — 否则 UDT 字段 (如 COMSTAT.fBitFields,
                            // 跨模块 Type 符号缺失) 被 isDefinitelyVariantExpr 误判为 Variant,
                            // 实参生成时套 vb6_VariantToLong(int32 字段) → C2440.
                            return Vb6Type::Unknown;
                        }
                    }
                    // Fix 090ab: UDT C 类型已知 (knownUdtVars_) 但符号不可解析 (跨模块
                    // Public Type 在符号表注册表不可达) → 字段类型未知, 保守返回 Unknown,
                    // 禁止回退到模块级同名符号或默认 Variant (否则 COMSTAT.fBitFields 等
                    // 会被误判为 Variant 而错误套用 vb6_VariantToLong → C2440).
                    return Vb6Type::Unknown;
                }
            }
            // 账 #476 §B190: 类成员的**动态数组**整体读 (`v = o.Items`) —— VB6 语义是
            // 「Variant 装一只数组」(VarType 8204), 所以本站答 Variant, 让装箱站走
            // boxToVariant → `vb6_VariantFromValue` → _Generic 的 `struct vb6_SafeArray1D*`
            // 臂 (vb6_VariantArray)。以前这一形没有答案, 落到底下那张按返回类型的表之外,
            // 最终被答成 Long ⇒ 发 `vb6_VariantLong(o->Items)` (cl C2440, 实测两处)。
            // 只做「是不是动态数组成员」的投影; 档位与元素类型问那一枚出口 (与元素访问 /
            // ReDim 同一处), 本站不另答一份。
            if (ma.object) {
                const std::string cls476 = inferClassTypeOfExpr(*ma.object);
                if (!cls476.empty()) {
                    MemberArrayDecl mad476;
                    if (resolveMemberArrayDecl(std::string(), cls476, ma.memberName, mad476)) {
                        return Vb6Type::Variant;
                    }
                }
            }
            // 类实例成员函数返回类型 (tB 泛型类特化高发的跨类同名碰撞):
            // 按 object 推断出的宿主类查 memberReturnTypes, 内置标量名直接映射.
            // 下面的裸名 lookupModule(memberName) 在多个类同名成员时只命中
            // storageKey 去重胜出的第一个模块版本 (如 box_g1_long 的 GetVal→Long),
            // String 版被误判 → Debug.Print 把 BSTR 指针截断成垃圾数 (Fix 176 同源).
            if (ma.object && symTab_.moduleScope()) {
                std::string clsName = inferClassTypeOfExpr(*ma.object);
                if (!clsName.empty()) {
                    const std::string clsLower = Symbol::toLower(clsName);
                    const std::string memLowerCls = Symbol::toLower(ma.memberName);
                    for (const auto& [k, csym] : symTab_.moduleScope()->symbols()) {
                        if (csym->kind != SymbolKind::Class) continue;
                        bool hit = csym->isExternal
                            ? (Symbol::toLower(csym->sourceModule) == clsLower)
                            : (Symbol::toLower(csym->name) == clsLower);
                        if (!hit) continue;
                        auto it = csym->P().memberReturnTypes.find(memLowerCls);
                        if (it != csym->P().memberReturnTypes.end()) {
                            std::string rn = Symbol::toLower(it->second);
                            if (rn == "string")  return Vb6Type::String;
                            if (rn == "long")    return Vb6Type::Long;
                            if (rn == "integer") return Vb6Type::Integer;
                            if (rn == "boolean") return Vb6Type::Boolean;
                            if (rn == "single")  return Vb6Type::Single;
                            if (rn == "double")  return Vb6Type::Double;
                            if (rn == "date")    return Vb6Type::Date;
                            if (rn == "byte")    return Vb6Type::Byte;
                            if (rn == "currency")return Vb6Type::Currency;
                            if (rn == "variant") return Vb6Type::Variant;
                            if (rn == "object")  return Vb6Type::Object;
                        }
                        break;
                    }
                }
            }
            // 账 #305 §B170 (第六十一刀): 「这枚成员读是哪一档」先问**宿主类**那张字段表
            // (classFieldKind = §B168 那趟预扫描建的表, §B169 收成一处的那一问), 再落到底下
            // 那条按**裸成员名**查模块级符号的兜底。兜底那一问不认识宿主: 字段名撞上内置函数名
            // 时它交回的是内置函数的返回档 —— 实测 `Public PV As Variant` 撞上 PV() (金融函数,
            // builtin_funcs.inc:317 答 Double) ⇒ `CStr(h.PV)` 发 vb6_CStrDbl(那枚槽), RTL 的
            // _Generic 按数值解它 (VarR8) ⇒ 串值读回 0|1 (探针 K61-2, 两架构同形); 同一形里
            // `Public PV As String` 也答 Double (K61-4) —— 声明档整个被吞掉。350 行控件那一档
            // 早就按宿主问表 (账 #229/#231: SSTab1.Tab 撞内置 Tab), 本刀把同一条口径补到类字段。
            // 只在表答得出 (非 Unknown) 时接管: 数组/定长串/对象字段不入表 (§B168 那条刻意口径),
            // 同名方法/属性也不许被字段答案抢走 ⇒ 与 §B169 同一枚 resolveClassMemberCall 否决。
            if (ma.object) {
                const std::string cls61 = inferClassTypeOfExpr(*ma.object);
                if (!cls61.empty() && resolveClassMemberCall(cls61, ma.memberName).empty()) {
                    const Vb6Type fld61 = classFieldKind(cls61, ma.memberName);
                    if (fld61 != Vb6Type::Unknown) return fld61;
                }
            }
            // Fix 220: 对象是 **Variant 载体** (集合 .Item(i) 返回 Variant / Variant 局部变量
            // 持有对象 / ComCall 结果 …) 时, 成员访问是后期绑定属性读, 结果**本身也是
            // Variant** —— 必须与 codegen 侧 Fix 219 (cgen_expr_member_class_fallback.inc /
            // cgen_expr_member_voidptr_com.inc) 发出的
            //   `vb6_VariantFromComResult(vb6_ComGetProp(vb6_VariantToObjectVal(obj), L"member"))`
            // (返回 vb6_VARIANT 值) 严格一致。
            // 若这里落到下方 `lookupModule(memberName)` 用成员的**声明类型** (如 Long) 答, 两条路
            // 就错位: comPackExpr 据此选 vb6_ComPackInt, 生成
            //   `vb6_ComPackInt(vb6_VariantFromComResult(...))`
            // → C2440 "vb6_VARIANT 无法转换为 int32_t" (CoolBar.c:1230/1235 等, 共约 170 处
            // VARIANT→int32_t/float/double)。本修复与早期绑定互不干扰: 早期绑定只在 codegen 侧
            // 已知对象类时触发, 那时 inferExprType(object) 会答出该类而非 Variant, 不会进此分支。
            // Fix 220b/c/f: **必须先把三类"其实不是 Variant 载体"的对象摘出去**,
            // 否则下面那条规则会把它们的成员访问也答成 Variant, 下游 (comPackExpr /
            // 赋值转换 / 实参包装) 据此生成错代码, 生成的 exe 起来就崩。
            //   220b —— 裸标识符若符号表里查不到, 它更可能是**命名空间/库限定符**
            //          (VBA / Constants …): `VBA.DateAdd(...)`。若答 Variant,
            //          cgen_assign_com_prop.inc 的 Fix 159-B (isScalarImplicitStr159)
            //          不命中 ⇒ 裸拼 vb6_DateAdd(...) 给 BSTR 形参 ⇒ C2440
            //          (VBFlexGridDemo UserEditingForm.c 2 处)。
            //   220c —— **宿主伪对象本身** (Ambient / Extender / UserControl /
            //          PropertyPage): `Ambient.Font` / `Extender.Left` 在生成码里是
            //          结构体字段/独立全局 (vb6_Ambient_Font / vb6_Extender_Left),
            //          不是后期绑定读。若答 Variant, comPackExpr 选 vb6_ComPackValue
            //          而非 vb6_ComPackObject ⇒ Charts 2020 起来即崩 (0xC000041D)。
            //   220f —— 对象能被推成**具体类** ⇒ 早期绑定的直接调用, 同样不是后期
            //          绑定读 (Charts 2020 PropPagLP.pag:401
            //          `m_oUCImage.PictureFromStream LabelPlus1.PictureGetStream`)。
            // `Me` 例外保留 (它同样可能不在符号表里, 但确是实例载体)。
            {
                bool objIsRuntimeEntity = true;
                if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                    const std::string& objNm =
                        static_cast<IdentifierExpr&>(*ma.object).name;
                    const std::string objLower220 = Symbol::toLower(objNm);
                    if (objLower220 == "me") {
                        // `Me` 例外保留
                    } else if (hostPseudoIsObject(objLower220)) {
                        objIsRuntimeEntity = false;                 // 220c
                    } else if (!inferClassTypeOfExpr(*ma.object).empty()) {
                        objIsRuntimeEntity = false;                 // 220f
                    } else {
                        const Symbol* objSym = symTab_.lookup(objNm);
                        if (!objSym) objSym = symTab_.lookupModule(objNm);
                        if (!objSym) objIsRuntimeEntity = false;    // 220b
                    }
                }
                if (objIsRuntimeEntity
                    && inferExprType(*ma.object) == Vb6Type::Variant) {
                    return Vb6Type::Variant;
                }
            }
            // 查找成员函数/属性的返回类型
            auto* memSym = symTab_.lookupModule(ma.memberName);
            if (memSym) return memSym->type;
            break;
        }
        // Fix 084o-2: With 块内 UDT 字段访问 (.SourceFile 等) 的类型推断.
        // WithMemberExpr 由 With 语句展开 (_vb6_with_N->field), 必须按 UDT 字段查
        // udtMembers, 且不能回退 lookupModule(memberName) — 与 MemberAccessExpr 同理.
        case ASTNodeKind::WithMemberExpr: {
            auto& wm = static_cast<WithMemberExpr&>(expr);
            if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return Vb6Type::Variant;
            const auto& winfo = withObjectInfoStack_.back();
            if (winfo.kind != WithObjKind::Unknown) {
                // 非 UDT With (类实例/COM 对象): memberName 是属性/方法 → 查成员符号
                // 账 #305 §B170 (第六十一刀): With 体内那一读与点号那一路同一个病、同一个问 ——
                // 下面按裸成员名查, 于是 `With h` 里的 `CStr(.PV)` 也发成数值档 (探针 K61-6)。
                // 宿主类名在 With 元信息栈里就有 (winfo.className, Fix 011r-1; 只有类实例那一档
                // 非空, 控件/COM/内置那一档交空 ⇒ 既有答案一字不动)。
                if (!winfo.className.empty()
                    && resolveClassMemberCall(winfo.className, wm.memberName).empty()) {
                    const Vb6Type fld61w = classFieldKind(winfo.className, wm.memberName);
                    if (fld61w != Vb6Type::Unknown) return fld61w;
                }
                auto* memSym2 = symTab_.lookupModule(wm.memberName);
                if (memSym2) return memSym2->type;
                return Vb6Type::Variant;
            }
            std::string tempLower = Symbol::toLower(withObjectVars_.back());
            auto it = knownUdtVars_.find(tempLower);
            if (it == knownUdtVars_.end()) return Vb6Type::Variant;
            const std::string prefix = "vb6_type_";
            const std::string& udtCType = it->second;
            if (udtCType.size() <= prefix.size()
                || udtCType.compare(0, prefix.size(), prefix) != 0) return Vb6Type::Variant;
            std::string udtName = udtCType.substr(prefix.size());
            Symbol* udtSym = symTab_.lookupModule(udtName);
            if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                std::string memLower = Symbol::toLower(wm.memberName);
                for (auto& mi : udtSym->udtMembers) {
                    if (Symbol::toLower(mi.name) == memLower) return mi.type;
                }
            }
            return Vb6Type::Variant;
        }
        default:
            break;
    }
    return Vb6Type::Variant;
}


// Fix 029: 严格 Variant 推断. 仅当表达式明确为 Variant 时返回 true.
// 与 inferExprType 的差异: 内置函数 (sym==null) 与 UDT 字段访问 (lookupModule 失败) 等
// 通过 fallback 返回 Variant 的情形, 此处视为非 Variant, 避免对 int/BSTR 等实参误包装.
bool CCodeGen::isDefinitelyVariantExpr(Expr& expr, bool* isArrOut) const {
    C3ScopeTimer _c3t(3);   // ai/030 续: isDefinitelyVariantExpr 累计统计 (slot 3)
    if (isArrOut) *isArrOut = false;
    uint16_t variantArrRaw = static_cast<uint16_t>(Vb6Type::Variant)
                           | static_cast<uint16_t>(Vb6Type::Array);

    // 多态内置函数 denylist: symTab 注册为 Variant, 但 codegen 按上下文
    // 发出类型化版本 (vb6_IIfBSTR/Long/Double, Choose 嵌套三元, Switch 嵌套三元),
    // 实际 C 返回类型不是 vb6_VARIANT. 视为非 Variant 以避免错误包装.
    //
    // "if"(VB.NET 三元 If(c,t,f), 账 #256 新增): 与 iif 同族 —— 同样在
    // builtin_funcs.inc 注册为 Variant (仅为"名字存在"以便表达式解析放行), 实际
    // 由 cgen 发**裸 C 三目** ((cond) ? a : b), 真 C 类型由两支共同决定
    // (两 String 支 → BSTR, 两数值支 → 提升后的数值). 若不在此处否认, 会落到
    // symTab_.lookup("If") 命中 Variant → 对 BSTR 结果套 vb6_VariantToString
    // → C2440 "无法从 BSTR 转换为 vb6_VARIANT" (FeatSem.bas if_nested 实测).
    // 注: 真结果类型由 inferExprType 的 IndexOrCallExpr 分支同一份 denylist 语义
    // 配套算出, 两处口径必须一致.
    auto isPolymorphicBuiltin = [](const std::string& name) -> bool {
        std::string lower = name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        return lower == "iif" || lower == "if";
    };

    auto checkSym = [&](Symbol* sym) -> bool {
        if (!sym) return false;
        if (sym->type == Vb6Type::Variant) return true;
        if (static_cast<uint16_t>(sym->type) == variantArrRaw) {
            if (isArrOut) *isArrOut = true;
            return true;
        }
        return false;
    };

    switch (expr.kind) {
        case ASTNodeKind::IdentifierExpr: {
            auto& id = static_cast<IdentifierExpr&>(expr);
            std::string lower = id.name;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            // 已知数组变量: C 类型已是 vb6_SafeArray1D* (元素为具体类型或 VARIANT),
            // 不是 vb6_VARIANT. 防止 symTab_ lookupModule 回退命中其他模块同名
            // Variant 符号, 导致 UBound(arr) 被错误包装成 vb6_VariantToSafeArray1D(arr)
            // (C2440: 无法从 vb6_SafeArray1D* 转换为 vb6_VARIANT, 如 cDataBase WhereIn).
            if (knownArrays_.count(lower)) {
                return false;
            }
            // 已知 Variant 局部变量集合
            if (knownVariantVars_.count(lower)) {
                // 无法区分 Variant 与 Variant(), 视作普通 Variant
                return true;
            }
            // Fix 161f: 无 As Type 但整数可折叠的 Const — 符号表里 type=Variant,
            // 走下面的回退会被当成 Variant 表达式。C 侧是数值 (见 inferExprType
            // 同 Fix), 不是 Variant (extlist MListView SendMessage 实参 C2440)。
            if (moduleIntConstValues_.count(lower)) return false;
            // Fix 049b: 如果已知为非 Variant 具体类型 (BSTR/Long/Double),
            // 不应回退到符号表查找 (可能命中其他模块的同名 Variant 符号)
            // 账 #123: 补 Byte 那一档。缺它时局部 `Dim bt As Byte` 掉到下面的符号表回退 ⇒
            // 被判成 Variant ⇒ 比较发成 vb6_VarCmpLongEq(&bt, …) (拿 1 字节对象的地址当
            // vb6_VARIANT* 传) ⇒ 实测 `(bt = 65)` 返回 False。
            // Fix 运行期第二十六层同批: knownObjectVars_ (Dim X As Control/Object) 与
            // knownClassVars_ (Dim X As <项目类>) 同样必须在符号表回退之前挡掉 ——
            // 否则同名 Property Get X() As Variant 的符号被 checkSym 命中 ⇒ 返回 true
            // ⇒ void* 形参分支误套 vb6_VariantToObjectVal(X) → C2440。
            // (ComCtlsDemo TvwNodes.cls:132 `Dim Item As TvwNode` 遮蔽 :53 `Dim Item As Variant`;
            //  UpDown.ctl:803 `Dim BuddyControl As Control` 遮蔽 :719 `Property Get BuddyControl() As Variant`.)
            if (knownBstrVars_.count(lower) || knownLongVars_.count(lower)
                || knownDoubleVars_.count(lower) || knownSingleVars_.count(lower)
                || knownByteVars_.count(lower)
                // ai/032: SByte/UInteger/ULong/ULongLong 的局部/形参/返回槽同样是
                // 具体标量, 不是 Variant —— 不显式挡一道的话会落到下面的符号表回退,
                // 命中不住时虽然仍答 false, 但命中同名 Variant 符号时就会误包装。
                || knownNarrowIntVars_.count(lower)
                || knownObjectVars_.count(lower)
                || knownClassVars_.count(lower)
                // 账 #b851 (KafraDesk 簇 A4): 类型化 COM 接口形参/变量 (`Owner As WinSubHook.iSubclass`)
                //   C 侧是 vb6_ComIface_<I>* 薄指针, 不是 vb6_VARIANT。限定类型名让
                //   typeSys_.resolveTypeName 落空回 Variant, 形参登记时又进了 knownVariantVars_
                //   (cgen_decl_proc.cpp:272 等), 于是 ObjPtr(Owner) 被包
                //   vb6_VariantToObjectVal((*Owner)) ⇒ C2440 (cSubclass.c:112/114)。
                //   与 knownObjectVars_/knownClassVars_ 同一条挡板: 确定不是 Variant。
                || knownTypedComVars_.count(lower)) {
                return false;
            }
            // b938: 与 inferExprType 同口径 — 设计器模块裸写的宿主伪成员 (含
            // HPF_BARE 的 Picture) 是 RTL 全局 (Picture 是 void*)，不是 Variant。
            // 放在局部/形参集合之后、符号表回退之前：同名形参/局部 (如 Variant
            // 参数 Width) 仍保留 Variant；这里只挡住被别类外泄的 Picture 符号
            // (Property Get Picture As Variant) 或符号表回退误判，否则 COM 实参位多发
            // vb6_VariantToObjectVal(vb6_UserControl_Picture) → C2440 (MySysTray.c:167)。
            if (isDesignerModule_ && !knownLocalVars_.count(lower)) {
                Vb6Type hpT = Vb6Type::Unknown;
                if (hostPseudoValueType(isPropertyPageDesigner_ ? "PropertyPage" : "UserControl",
                                        lower, hpT, true)) {
                    return hpT == Vb6Type::Variant;
                }
            }
            // 符号表查询
            auto* sym = symTab_.lookup(id.name);
            if (!sym) sym = symTab_.lookupModule(id.name);
            // Fix <ComCtlsDemo>: 属性遮蔽内置函数时按内置函数类型答 (非 Variant) ——
            // 与 inferExprType 的 IdentifierExpr 护栏同口径. 例: DTPicker 自带
            // `Property Get Month() As Variant` 与内置 Month 撞名, 裸引用 Me 之外的
            // `Month` 若落到该 Variant 属性符号会被误判 Variant.
            if (sym && isPropShadowingBuiltinFunc(sym, id.name)) return false;
            return checkSym(sym);
        }
        case ASTNodeKind::IndexOrCallExpr: {
            auto& call = static_cast<IndexOrCallExpr&>(expr);
            if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& cid = static_cast<IdentifierExpr&>(*call.callee);
                // 多态内置函数: 实际返回类型与 symTab 注册不同, 不视为 Variant
                if (isPolymorphicBuiltin(cid.name)) return false;
                auto* sym = symTab_.lookup(cid.name);
                if (!sym) sym = symTab_.lookupModule(cid.name);
                // Fix <ComCtlsDemo>: 名字在内置函数表 (kBuiltinFuncNames) 的**调用**一律
                // 按内置 (typed) 处理, 不当 Variant —— 发码侧就是发这个内置 RTL
                // (vb6_Month 返回 int32_t 等), 与"是否撞名类模块的 Variant 属性"无关.
                // 旧护栏 isPropShadowingBuiltinFunc 只认 PropertyGet/Let/Set 符号, 而
                // DTPicker 自带的 Property Get Month()/Year()/Day()/... As Variant 其
                // 符号 kind 未必是 PropertyGet (可能为 Function/Variable 装载 Variant),
                // 于是漏判 → 误当 Variant → vb6_VariantToLong(vb6_Month(...)) C2440
                // "无法从 int32_t 转换为 vb6_VARIANT". 这里直接按"名字是内置"判,
                // 覆盖面更全, 且与发码侧 (cgen_expr_ident_builtin_table) 同一张表、同一口径.
                // 注: 多态内置 (IIf/Choose/Switch/If) 不在此表, 仍由上方 isPolymorphicBuiltin
                // 处理; 此表只含具类型内置, 返回非 Variant.
                std::string bname = Symbol::toLower(cid.name);
                if (!bname.empty() && bname.back() == '$') bname.pop_back();
                // P2 (C1): Array/Split/Filter 的 VB 类型是 Variant —— VarType(Array(1,2)) = 8204
                // (vbVariant + vbArray), Split/Filter 同理。它们的 C 返回值是 vb6_SafeArray1D*
                // (数组本体), 所以：**类型问句答 true**, 但槽问句 (variantOperandAST) 因
                // `isArrOut` 为真仍答 false —— 这两句必须分开, 不许合并。
                if (bname == "array" || bname == "split" || bname == "filter") {
                    if (isArrOut) *isArrOut = true;
                    return true;
                }
                // 账 #305 §B219 (第七十一刀): Len/Trim/LTrim/RTrim/UCase/LCase 的实参是整只
                // Variant 槽时, 发码站改道到 *V 出口 (交回整只 VARIANT) ⇒ oracle 必须同步
                // 答 Variant。判据与发码站同一处 (nullFamilyVExitCName), 不许在这里另问一遍。
                if (!nullFamilyVExitCName(call).empty()) return true;
                if (kBuiltinFuncNames.count(bname)) return false;
                // 账 §56.40 校准: **对象变量的默认属性调用** (`obj(9)`) —— 调用结果的
                // 类型是**那个属性的返回档**, 不是变量自己的存储档 (类实例变量在符号表里
                // 常记成 Variant/Object)。此前这一格直接 checkSym ⇒ 把 `m_up(9)` 答成
                // 「整只 Variant 槽」⇒ 读腿给它套 vb6_VariantToString ⇒ C2440
                // (tests/cls_inh InhHolder.ItemDefault: 那个默认属性返回 String, 交出去的
                //  已经是 BSTR, 再包一层就是 BSTR→vb6_VARIANT 的反向 C2440)。
                // 判据: 这枚符号是个**变量** (不是 Function/PropertyGet), 且它的类型是
                // Object / 指向工程类 ⇒ 它身上的 `()` 是默认属性(或方法)调用, 不是取槽。
                // 答否 = 保守方向 (与改前文本投影同答案), 不会把真 Variant 漏箱。
                if (sym && sym->kind != SymbolKind::Function
                    && sym->kind != SymbolKind::PropertyGet) {
                    if (sym->type == Vb6Type::Object) return false;
                    if (!sym->variableTypeName.empty()) {
                        const Symbol* clsSymCall = lookupTypeSymbol(sym->variableTypeName);
                        if (clsSymCall && clsSymCall->kind == SymbolKind::Class) return false;
                    }
                }
                // 关键差异: sym==null (内置函数) 视为非 Variant
                return checkSym(sym);
            }
            // Fix <ComCtlsDemo>: callee 是成员访问调用 (形如 VBA.Month(x) / obj.Month(x))
            // 且成员名是内置函数 (Month/Year/Day/Hour/Minute/Second 等) 时, 按内置
            // (typed) 处理, 不当 Variant —— 发码侧就是发这个内置 RTL (vb6_Month 返回
            // int32_t 等), 与"是否撞名类模块的 Variant 属性"无关.
            // 例: DTPicker.ctl:1546 `DateSerial(Value, VBA.Month(PropValue), ...)`.
            // 此前 callee 是 MemberAccessExpr, 落到下方递归分支, lookupModule("Month")
            // 命中 DTPicker 自带 `Property Get Month() As Variant` → 误判 Variant →
            // vb6_VariantToLong(vb6_Month(...)) C2440 "无法从 int32_t 转换为 vb6_VARIANT".
            // 这里按"成员名是内置"判 (kBuiltinFuncNames), 与上方 IdentifierExpr 分支
            // 同一张表、同一口径; 上方 IdentifierExpr 分支只覆盖裸名 Month(...), 此处
            // 补上带限定符 VBA.Month(...) 这一形.
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& ma2 = static_cast<MemberAccessExpr&>(*call.callee);
                std::string mname = Symbol::toLower(ma2.memberName);
                if (!mname.empty() && mname.back() == '$') mname.pop_back();
                if (kBuiltinFuncNames.count(mname)) return false;
            }
            // C30-10 第五十五刀: §56.41 那条「限定形态 `VBA.Choose`/`VBA.Switch` 答不是槽」
            // 已撤销 —— 发码侧现在**两形都发整只 VARIANT**（逐支装箱 + Null 兜底），问句与
            // 发码必须同一口径；留着它就把 `hToolTip = VBA.Choose(...)` 排到裸标量读腿
            // ⇒ C2440（VBFlexGrid.ctl:3824 实测）。
            // 类方法调用 a.Method(): 递归推断 callee 类型
            if (call.callee && call.callee->kind == ASTNodeKind::MemberAccessExpr) {
                bool arr = false;
                bool v = isDefinitelyVariantExpr(*call.callee, &arr);
                if (v && isArrOut) *isArrOut = arr;
                return v;
            }
            return false;
        }
        case ASTNodeKind::MemberAccessExpr: {
            auto& ma = static_cast<MemberAccessExpr&>(expr);
            // Err 对象特殊处理 (与 inferExprType 一致)
            if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                auto& objId = static_cast<IdentifierExpr&>(*ma.object);
                std::string objLower = objId.name;
                std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
                if (objLower == "err") {
                    // Err.* 的具体类型见 inferExprType, 均为具体类型 (Long/String), 非 Variant
                    return false;
                }
                if (objLower == "clipboard") {
                    std::string memLower = ma.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    return memLower == "getdata";   // GetData 交整枚 Variant; GetText/GetFormat 是标量
                }
            }
            // Fix 090l: UDT 字段访问 — 字段声明 As Variant (如 cZipArchive
            // ZipVfsType.BufferArray / SourceFileInfo) 是明确 Variant 表达式.
            // 此前 memSym==null (UDT 字段) 被一律视为非 Variant, 导致
            // UBound(vb6_ret_X.BufferArray) 等不包装 vb6_VariantToSafeArray1D →
            // C2440 (无法从 vb6_VARIANT 转 vb6_SafeArray1D*).
            //
            // 账 §56.40: 这一格问的是 inferExprType, 它对 UDT 字段走的是
            // symTab_.lookupModule(UDT 名) —— **跨模块 Public Type 解析不到** ⇒
            // 答 Unknown ⇒ 整格答否 ⇒ 读腿不拆箱 ⇒ C2440 (PhotoDemon
            // pdDictionary.c 239/248: `dItem As Variant` 读进 String 变量)。
            // 字段**声明档位**的既有唯一出口是 inferUdtFieldVb6Type (它走
            // lookupTypeSymbol, 带 $ty 回退与按 kind 查找) —— 与调用实参那条路
            // (cgen_expr_call_arg_emit.inc 的 inferUdtFieldVb6Type(...) == Variant)
            // 同一枚问句。先问它, 再落回原来的 inferExprType 那一格。
            // 账 §56.59（C2440 桶 D）: UDT 的**变体数组字段**（`imgSpriteSheets() As Variant`
            // 这类）档位也是 Variant，但 C 侧交回的是 `vb6_SafeArray1D*` 数组本体 —— 必须把
            // isArray 一并交回，否则 variantOperandAST 把它当整只槽，UBound 站再套一层
            // `vb6_VariantToSafeArray1DStrict(vb6_SafeArray1D*)` ⇒ C2440
            // （PhotoDemon pdSpriteSheet.c 371）。第二次调用只为取 isArray 输出位
            // （与档位同一枚出口，不另开判据）。
            if (inferUdtFieldVb6Type(&expr) == Vb6Type::Variant) {
                bool arr1175 = false;
                inferUdtFieldVb6Type(&expr, &arr1175);
                if (arr1175 && isArrOut) *isArrOut = true;
                return true;
            }
            if (!inferUdtTypeOfExpr(*ma.object).empty()) {
                return inferExprType(expr) == Vb6Type::Variant;
            }
            // 账 #305 §B171 (第六十二刀): 宿主是工程类时, 这一问先问 §B168 那张字段表 ——
            //   与 §B170 给 inferExprType 补的那一格同一条口径、同一枚否决。下面那条按**裸成员名**
            //   查模块符号的兜底不认识宿主: 成员名撞上内置函数名时它交回内置函数的档位
            //   (实测 `Public PV As Variant` 撞 PV() ⇒ 这里答「不是槽」⇒ `Len(h.PV)` 发裸的
            //   vb6_VARIANT 进 vb6_Len(BSTR) = C2440; 不撞名的 PZ 一直答对)。
            //   表答得出 (非 Unknown) 才接管: 数组 / 定长串 / 对象字段不入表, 仍归兜底。
            if (ma.object) {
                const std::string cls62 = inferClassTypeOfExpr(*ma.object);
                if (!cls62.empty() && resolveClassMemberCall(cls62, ma.memberName).empty()) {
                    const Vb6Type fld62 = classFieldKind(cls62, ma.memberName);
                    if (fld62 != Vb6Type::Unknown) return fld62 == Vb6Type::Variant;
                }
            }
            // 符号表查找成员 (Property/Function)
            // Same table as inferExprType: a built-in control, or a cross-module form
            // default instance (`frmMain.hWnd`). Without this the bare-member-name
            // fallback below answers Variant for `hWnd`, the compare boxes the HWND as
            // VariantObject and vb6_VarCmpLongEq yields 0 -> `focused` is always False
            // -> every KeyHit is swallowed (VBWolf title screen ignores the keyboard).
            {
                Vb6Type pt = Vb6Type::Unknown;
                if (ctrlMemberPropType(ma.object.get(), ma.memberName, pt))
                    return pt == Vb6Type::Variant;
            }
            // 账 §56.40: 工程类成员的**方法**返回 Variant (`Evaluator.Evaluate(...)` /
            // `pdLayer.GetTextLayerProperty(...)`) —— 上面那条字段表只管**字段**, 方法的
            // 返回档在类符号的 memberReturnTypes 里。此前这一问落到下面那条「按裸成员名
            // 查模块符号」⇒ 答否 ⇒ 实参/赋值不拆箱 ⇒ 整只 vb6_VARIANT 递给
            // BSTR/double/int32_t 形参 ⇒ C2440 (PhotoDemon Evaluator.c 474/494/514、
            // pdSpinner.c 919、TextSupport.c 357/370/386/398、toolpanel_TextBasic.c 1811)。
            if (ma.object) {
                // 探针 ai/probes/c2197_propset (ComCtlsDemo OLEDraggedItem): form 上放置的
                // **UserControl 控件**的属性读 —— 类型视图必须与发码同源。emit 侧 (cgen_expr_member_form_builtin.inc:621 → emitUcInstanceMemberExpr)
                // 按 knownUserControlCtrlVars_ 解出**具体 _prop_get_** (返回 int32/int16/BSTR/类指针);
                // 但 inferClassTypeOfExpr **不查那张表** ⇒ 上面两条类感知块都跳过 ⇒ 落到下面
                // symTab_.lookupModule(裸成员名) 兜底。ComCtlsDemo 里五个 UC 同名 `OLEDraggedItem`
                // (ListBoxW/VListBox=Long, ListView/TreeView/ImageCombo=类指针): 兜底命中碰撞到的
                // 对象返回符号 → 误判 Variant → 赋值套 vb6_VariantToLong(int32) C2440。
                // 修法: 接收者是 UC 控件名时, 用同一张 knownUserControlCtrlVars_ 解析类; 若该成员
                // 确解析到**具体 _prop_get_** 且 memberReturnTypes 已登记, 按其声明返回档定案, 不再下坠。
                std::string clsVar = inferClassTypeOfExpr(*ma.object);
                if (clsVar.empty() && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                    const std::string ucLower =
                        Symbol::toLower(static_cast<const IdentifierExpr&>(*ma.object).name);
                    auto itUc = knownUserControlCtrlVars_.find(ucLower);
                    if (itUc != knownUserControlCtrlVars_.end()) clsVar = itUc->second;
                }
                if (!clsVar.empty()) {
                    bool retKnown = false;
                    const bool retVar =
                        classMemberMethodReturnsVariant(clsVar, ma.memberName, &retKnown);
                    if (retVar) return true;   // 明写 Variant → 维持原判
                    if (retKnown
                        && resolveClassMemberCall(clsVar, ma.memberName)
                               .find("_prop_get_") != std::string::npos) {
                        // 具体 getter 交回的是**声明的标量/类指针**, 不是整只 vb6_VARIANT 槽
                        return false;
                    }
                }
            }
            auto* memSym = symTab_.lookupModule(ma.memberName);
            // 关键差异: memSym==null (UDT 字段访问或外部类成员) 视为非 Variant
            return checkSym(memSym);
        }
        default:
            // 其他表达式 (BinaryExpr/UnaryExpr/LiteralExpr 等) 不会明确返回 Variant,
            // 除非其子表达式明确为 Variant. 此处不递归, 保持严格性.
            return false;
    }
}

// 账 #238: 比较发码那一族"能不能把这个操作数按 vb6_VARIANT* 交出去"的唯一判据。
// 只回答**裸名字**那一形 (其余形状今天的取址判据不动, 交给调用方自己的形状测试):
// 名字是否 vb6_VARIANT 那份存储, 问 isDefinitelyVariantExpr —— 它读声明那几张表
// (knownVariantVars_ / knownBstrVars_ / knownLongVars_ / knownDoubleVars_ /
// knownSingleVars_ / knownByteVars_ / knownArrays_ / moduleIntConstValues_) 再加符号表,
// 正是这几张表把 `Dim d As Double` 钉成 double 的。以前 vb6_VarCmp*(&A, &B) 的四个取址点
// 各自按"看着像左值"就 &，于是标量局部的地址被当 VARIANT* 递进 RTL: 按 VARIANT 的布局读一个
// 8 字节标量 ⇒ 相等的两个数答 False (实测), 且读过头 (越界读)。
bool CCodeGen::cmpOperandMayTakeAddr(const std::string& c, Expr* ast) const {
    if (c.empty()) return true;
    if (!(std::isalpha(static_cast<unsigned char>(c[0])) || c[0] == '_')) return true;
    for (char ch : c) {
        if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') return true;
    }
    return ast && isDefinitelyVariantExpr(*ast);
}


// ============================================================
// Fix 038b-1: 基于 C 表达式字符串的 Variant 检测
// ============================================================
// 补充 isDefinitelyVariantExpr 的 AST 级检测. 当 codegen 生成的 C 表达式
// 包含已知返回 vb6_VARIANT 的函数调用时, 判定为 Variant.
// 仅检查顶层表达式 (去除前导括号/空白后), 避免对子表达式误判.

// 账 #305 §B172 (第六十三刀): 「把一枚类数据字段的读发出去」的唯一出口 —— 尾注由这一处拼,
// 三站只递参数。为什么必须收在这里: §B171 把「认槽」那一问教成「看尾注那个 variant 词」,
// 而词当时只有**两条**发码路会盖 (点号走 knownClassVars_ 的那一站 + With 体内那一站);
// 第三条 (Fix 088c: 接收者是"文本没进 knownClassVars_ 的类实例" —— 类形参 `UseAll(h As K63Holder)`
// 的标识符发成 `(*h)`) 连尾注都不写, 于是同一枚字段换一种接收者声明方式就一律答「不是槽」,
// InStr(h.PV, …) 直接把整只 vb6_VARIANT 递给 BSTR 形参 = C2440 (两台实测, 都没 exe)。
// 档位与 voidptr 都仍由 §B169 那张表回答: 本函数只是把那张表的答案**投影**成 C 文本。
std::string CCodeGen::classFieldReadExpr(const std::string& objC, const std::string& clsName,
                                         const std::string& memberName, bool isVoidPtr,
                                         const std::string& markerLabel,
                                         bool lazyAsNew) const {
    // Fix 092p 的口径留在这一处: VB6 大小写不敏感, 源码拼写要规范化回声明名, 否则
    // `...->socket` (声明 Socket) 是 C2039。
    const std::string base = objC + "->" + cIdent(canonicalClassFieldName(clsName, memberName));
    // 第392格回归：这个函数**同时充当左值**（`Set o.F = x` 要用 `&o->F` 放旧值、再写回），
    // 所以默认只发“裸字段读”，三元 `(p->F ? p->F : (p->F = …))` 不是左值（VBMAN 的
    // cWinsock.c 实测直接 C2102 / C2106）。As New 惰性实例化只允许在**右值专用**的
    // 调用点打开 lazyAsNew —— 那三个站点（class_fallback ×2 / voidptr_com ×1）只读不写。
    // 左值路径（Set 目标）必须保持默认 false。
    if (lazyAsNew && !memberLvalue_) {
        const std::string tgt = classFieldNewTarget(clsName, memberName);
        if (!tgt.empty()) {
            const std::string tId = cIdent(tgt);
            const std::string made = isVoidPtr
                ? "(void*)vb6_cls_" + tId + "_New()"
                : "(struct vb6_cls_" + tId + "*)vb6_cls_" + tId + "_New()";
            return "(" + base + " ? " + base + " : (" + base + " = " + made + "))"
                 + "  /* " + markerLabel + " ." + memberName + " As New auto */";
        }
        // 第400格续: 外部 COM 的 As New 字段同样在**每个右值读点**惰性构造。
        // 工程类那张表（classFieldNewTarget）管不到外部 COM；这里问第398格那张
        // 「类 → COM 字段 → COM 类型名」表，建对象仍交 comNewObjectExpr 三档。
        const std::string comType = classComNewFieldTarget(clsName, memberName);
        if (!comType.empty()) {
            const Symbol* comSym = symTab_.lookupModule(comType);
            if (!comSym) comSym = lookupModuleDotted(comType);
            if (comSym) {
                const std::string made = comNewObjectExpr(comSym);
                if (!made.empty()) {
                    const std::string cond =
                        "(" + base + " ? " + base + " : (" + base + " = " + made + "))";
                    return cond + "  /* " + markerLabel + " ." + memberName
                         + " As New COM auto voidptr */";
                }
            }
        }
    }
    if (isVoidPtr) {
        return base + "  /* " + markerLabel + " ." + memberName + " field voidptr */";
    }
    return base + "  /* " + markerLabel + " ." + memberName + " field"
         + (classFieldIsVariantSlot(clsName, memberName) ? " variant" : "") + " */";
}

// 账 #305 §B174 (第六十五刀): 「数值实参交进 VB 的字符串形参 ⇒ VB6 会隐式 CStr」这一条规则,
// 发码侧此前有**两位主人**，本刀收成一位：
//   主人一 = Fix 175 (cgen_expr_call_arg_emit.inc) —— 按**形参表**那一档答的 (ByVal String)，
//             形状走 wrapToBSTR (全仓唯一的"数值→BSTR"形状出口)。
//   主人二 = Fix 108c (cgen_expr_call_builtin_argtype.inc) —— 按一张 13 枚名单答的, 形状自己
//             写了一遍 if/else, 而且做在 argList **已拼成一整串之后** (靠"从上次命中往后找下
//             一次出现"对齐实参下标)。
// 本站点只留主人一，且它以前答不到的那一格补上了：InStr 这类**故意不声明形参表**的内在函数
// (builtin_funcs.inc:74-76 写明原因 = 可选 start 会让位号错位) 没有形参可问 ⇒ 改问下面那张表。
// 档位集合 = 两位主人原来两份清单的**并集** (13 枚名单的 SByte/UInteger/ULong/ULongLong/Decimal
// + Fix 175 的 Byte/LongPtr) —— 每一档都有一条现成的清单作底, 没量过的 (如 LongLong) 不加。
// 返回 false = 这一档不折 (串 / 对象 / 数组 / Variant / 未知, 以及清单外没量过的档)。
bool CCodeGen::typeTakesImplicitCStr(Vb6Type t) const {
    switch (t) {
        case Vb6Type::Date:
        case Vb6Type::Double:
        case Vb6Type::Single:
        case Vb6Type::Currency:
        case Vb6Type::Decimal:
        case Vb6Type::Long:
        case Vb6Type::Integer:
        case Vb6Type::Byte:
        case Vb6Type::Boolean:
        case Vb6Type::LongPtr:
        case Vb6Type::SByte:
        case Vb6Type::UInteger:
        case Vb6Type::ULong:
        case Vb6Type::ULongLong:
            return true;
        default:
            return false;
    }
}

// 账 #305 §B174 (第六十五刀): 「**没有形参表**的内在函数 callee 的第 pos 位 (VB 实参下标) 是不是
// VB 语义上的字符串形参」。只管 builtin_funcs.inc 里用 addBuiltinFunc (只登记返回类型) 那一族,
// 带类型化形参表的内在函数与工程过程都由 Fix 175 直接问形参表, 不吃这张表。
// 这一问**不许**从运行时 C 签名表 (getRuntimeParamCType) 反推, 两条都在本刀里实测过:
//  ① `vb6_LenB` 在表里那格 "BSTR" 只是 _Generic 宏的第一个分支 (vb6rtl_builtin.h:19) —— VB6 的
//     Len/LenB 对数值交**字节宽度**、不做 CStr, 发码侧另有按类型的 sizeof 分派 (Fix 065/084h/125/160w)。
//     草稿按那张表裸答时, A/B 在 VBFlexGridDemo 上当场打出 `LenB(Version)` 的
//     `sizeof(vb6_type_DLLVERSIONINFO)` 变成 `sizeof(int32_t)` (折出来的串让那条按名字认 UDT 的分派失手)。
//  ② 那张表也答不对**位号**: InStr 的 C 签名是 (start, haystack, needle), 而 VB 写两个实参时 cgen
//     要补 start=1、写三个而首参是串时又换一条路 (见 builtin_fixup 选 InStr/InStrC 那段)。
// ⇒ 表按 VB 手册一枚枚写, 每行都是"这一位收了数值实参 VB6 会隐式 CStr"那条事实。
// Len / LenB / Asc / StrPtr 刻意**不进表** —— ①就是理由, 不是来不及。
// InStrB 不进表: RTL 那两形是 void* (Byte() 或 BSTR), 数值进不去也就没人折; 没量过 = 不加。
// 账 #305 §B176 (第六十七刀): 「**没有类型化形参表**的那批内在函数, 第 pos 位(按**写出来的**
// arity 数)要什么 C 档」 —— 这一问现在只有这一位主人。返回 "" = 这一位我不知道 (调用方维持原样)。
// 为什么必须是「档」而不是「是不是字符串位」: 上一格 (§B175) 那只答了 BSTR 的一半, 于是同一站
// 剩下的方向 (Variant 交进**数值**形参) 没人答, 而 `getRuntimeParamCType` 那张按 callee 名登的
// C 签名表**按写出来的位号**答 InStr 的 start 位时给出 BSTR (它的行是按 VB 两参形登的) ⇒
// `InStr(vA, s1, "7")` 把该转数值的实参解成了串, 交进 `int32_t start` —— cl 只是 warning,
// 运行时 start 是个被截断的指针 ⇒ 静默答 0 (`.build/k67_probe2.bas` 五形实测, 见 §B176)。
// 账 #305 §B177 (第六十八刀): 「这一位是不是那枚 _Generic 宏的**分派位**」—— 位号只在这里数
// **一遍**, 上面那两问 (档 / Variant 能不能裸交) 都只是它的投影。为什么要有第三问:
// needle 这一位对两种实参要两种答案 —— 数值实参 VB6 会隐式 CStr (要折), 而 Variant 实参宏自己
// 选 `vb6_InStrVar` 解包**并 free** (`vb6rtl_string.c:235-247`) (要裸交)。一枚 C 档串说不完,
// 六十七刀按「裸交」那一半把这一位答成空, 于是**数值那一半跟着掉了** ——
// `InStr(2, s, 7)` 发成 `vb6_InStr(2, s, 7)` (裸 int 进 `wchar_t*`, cl 不报, x64 跑到那行 AV,
// RC=139; `.build/k68_probe4.bas` 两台对照: 六十六刀那台答 4、六十七刀这台崩),
// 而两参形 `InStr(s, v)` 反过来还**多折一层** (20000 次调用漏 753664 字节, `.build/k68_lp`)。
// 全仓 21 枚 `_Generic` 宏里「分派位不是第一参」的就 `vb6_InStr` / `vb6_InStrC` 两枚
// (§B176 ①.1 量的), 而 `vb6_InStrC` 这一形在**改道之前**的 callee 名仍是 `vb6_InStr`
// (`builtin_fixup` 才换成 InStrC), 所以这一问只认这一个名字。返回 SIZE_MAX = 这一族以外。
size_t CCodeGen::builtinNoParamTableDispatchSlot(const std::string& callee, size_t argc,
                                                 Vb6Type firstArgType) const {
    if (callee != "vb6_InStr") return SIZE_MAX;
    // §11.263 (第二百八十一刀): 位号改成**结构位**，不再看首参类型。
    // VB6 的 InStr 形参位置固定（四个全可选）：(Start, String1, String2, Compare)，
    // 真机 P299 把「三参形首参是串就当 (s1,s2,compare)」那条启发式钉成 13（Type mismatch）。
    // 旧答法 `argc == 3 ? (firstArgType == String ? 1 : 2)` 与它同生：三参形首参是串时
    // 把 needle 答到第 1 位，于是 `InStr("ab", Null, 1)` 这形在 Null 改道成 vb6_InStrV 后
    // needle 那枚整数 1 没被装箱 —— cl C2440 (int → vb6_VARIANT)。
    (void)firstArgType;   // 保留形参：三处调用点与「位号只在一处答」的口径不变
    if (argc == 2) return 1;   // InStr(hay, needle)
    if (argc == 3) return 2;   // InStr(start, hay, needle)
    if (argc == 4) return 2;   // InStr(start, hay, needle, compare)
    return SIZE_MAX;
}

bool CCodeGen::builtinNoParamTableVariantMayStayRaw(const std::string& callee, size_t argc,
                                                    size_t pos, Vb6Type firstArgType) const {
    const size_t slot = builtinNoParamTableDispatchSlot(callee, argc, firstArgType);
    return slot != SIZE_MAX && slot == pos;
}

// 账 #305 §B180 (第六十九刀): 「这一位要不要收整枚槽而不是收串」= 一枚出口，读者恰好两枚
// (arg_variant 撤回解包 / builtin_fixup 改 callee 名，见 cgen_helpers.inc 那一问的注释)。
// 病在发码形状 `vb6_StrPtr(vb6_VariantToString(v))`：`vb6_VariantToString` 的定义就一句
// `return vb6_CStr(v)` (vb6rtl.c:484) = `vb6_Format(...)` ⇒ **每调用现造一枚 BSTR**，
// 地址交给 Win32 之后那枚串没人回收 (实测 18000 次 = x64 1089536 / x86 909312 字节，
// 同形状普通 String 基线增量 0；真语料 18 份文件 41 处，全在指针交接位)。
// 为什么不能并进 §B176 那张按位号答档的表 (那是本节上面两问的家): `vb6_StrPtr(` 全语料 1720 处
// 里 **1478 处交的是普通 String 变量** (`.build/k69_strptr_census.txt`) —— 按位号无条件答槽会把
// 它们一并打坏 (BSTR 进 vb6_VARIANT 形参 = C2440)。所以这一问**看实参**，且只认 AST 那一半。
bool CCodeGen::builtinWantsRawSlotFromVariant(const std::string& callee, size_t argc, size_t pos,
                                              Expr& actual) const {
    if (callee != "vb6_StrPtr") return false;
    if (argc != 1 || pos != 0) return false;
    // P2 (A3): 问句是「实参是不是整只槽」—— StrPtr 的裸槽出口收 vb6_VARIANT，
    // 数组本体 (SafeArray 载体) 不在其列, 由 variantOperandAST 的 !isArr 排除。
    return variantOperandAST(&actual);
}

std::string CCodeGen::builtinNoParamTableFormalCType(const std::string& callee, size_t argc,
                                                     size_t pos, Vb6Type firstArgType) const {
    // §B174 的正主: InStr 的位随"有没有写 start"整体移位, 依据与 builtin_fixup 选
    // vb6_InStr / vb6_InStrC 时那一问同源 (首参是不是串 —— 那里问 AST, 这里也问 AST)。
    //   InStr(s1, s2)                   → 0,1 = BSTR
    //   InStr(s1, s2, compare)          → 0,1 = BSTR, 2 = int32_t
    //   InStr(start, s1, s2)            → 0 = int32_t (start), 1,2 = BSTR
    //   InStr(start, s1, s2, compare)   → 0,3 = int32_t, 1,2 = BSTR
    // 位号由上面那一问给出; needle 这一位**照答 BSTR** (数值实参要折, §B175 那一站),
    // Variant 实参则在那一站里被 `builtinNoParamTableVariantMayStayRaw` 拦下裸交。
    if (callee == "vb6_InStr") {
        const size_t needle177 = builtinNoParamTableDispatchSlot(callee, argc, firstArgType);
        if (needle177 == SIZE_MAX || pos >= argc) return "";
        // 位号只从那一问推: needle 与其前一位 (haystack) 都是 VB 语义上的串, 剩下的位就是
        // start / compare 那一类数值位。`firstArgType` 因此只在那一枚出口里用一次 ——
        // 这一族每一位的答案都由「有没有写 start」决定, 而那个问句只有一处 (§B177)。
        if (pos == needle177 || pos == needle177 - 1) return "BSTR";
        return "int32_t";
    }
    // 账 #305 §B175 (第六十六刀) 那张「哪几位是字符串」的名单, 这一格按同一批读数**扩成档**:
    // 每一行的依据 = ① RTL 的 C 形参 (vb6rtl_registry.h / vb6rtl_dialog.h / vb6rtl_builtin.h 实读),
    // ② `--emit-c` 实测这一形今天裸送 (`.build/k66_probe{2,3}.bas`、`.build/k67_probe.bas`),
    // ③ VB6 收了数值/Variant 会隐式折算 (手册口径 + 真语料写法)。
    // 刻意**不进**这张表的, 每条都有理由:
    //   vb6_AppActivate —— 数值那一形到底是「CStr 当标题」还是「按 PID 激活」没定 (RTL 另有
    //     `vb6_AppActivateByPid`、全仓 0 调用者; 语料 8 处实写全是串) ⇒ 口径等拍, §B175 记着。
    //   Len / LenB / Asc / StrPtr —— 字节宽度那一问 (§B174 教训①: 这张表按 C 签名反推会答错)。
    //   InStrB —— RTL 两形是 void* (Byte() 或 BSTR), 数值进不去。
    //   带类型化形参表的那一族 (InStrRev / Mid / Filter / Left / Right …) —— 它们不落这张表,
    //     Fix 175 与 arg_variant 那一站直接问 `calleeParams`。
    static const std::unordered_map<std::string, std::vector<std::string>> kNoTableFormalKinds176 = {
        // 账 #305 第三百三十刀 (续): Clipboard.SetText 只收 BSTR (vb6rtl_builtin.h:393
        // `void vb6_Clipboard_SetText(BSTR text)`)。链式 COM 读的实参
        // (GUISample frmMain:574 `Clipboard.SetText ActiveForm.rtfText.SelRTF`)
        // 交回 vb6_VARIANT —— Fix 175 闸按 cExprIsVariant 让位, 但本表此前没这
        // 一行, VARIANT 那条提取臂也进不来 ⇒ C2440。VB6 语义按当前子类型折字符串。
        {"vb6_Clipboard_SetText", {"BSTR", "int32_t"}},
        {"vb6_Clipboard_GetText", {"int32_t"}},
        {"vb6_Clipboard_GetData", {"int32_t"}},
        {"vb6_Clipboard_GetFormat", {"int32_t"}},
        {"vb6_Clipboard_SetData", {"", "int32_t"}},
        // ucSlider (Proyecto1.vbp): `UserControl.TextWidth(i + Min)` —— TextWidth 的原型是
        // `vb6_UC_TextWidthOf((void*)me, BSTR)`, 数值实参在 VB6 里按 CStr 隐式折算;
        // 此前这一位没有登记 ⇒ 裸送 float ⇒ C2440 (ucSlider.c TextW = ...)。
        {"vb6_UserControl_TextWidth", {"BSTR"}},
        {"vb6_UserControl_TextHeight", {"BSTR"}},
        // b995: Printer static TextWidth/TextHeight/ScaleX/ScaleY (RTL prototypes
        // in vb6rtl_builtin.h) so Variant/numeric actuals convert to the right C type.
        {"vb6_Printer_TextWidth", {"BSTR"}},
        {"vb6_Printer_TextHeight", {"BSTR"}},
        {"vb6_Printer_ScaleX", {"double", "int32_t", "int32_t"}},
        {"vb6_Printer_ScaleY", {"double", "int32_t", "int32_t"}},
        // b996: Printer.Fonts(index) accepts Variant/numeric indices.
        {"vb6_Printer_Fonts", {"int32_t"}},
        // b976 (AnimatedChart): `UserControl.Print (X)` (X As Long) —— RTL 原型
        // `void vb6_UserControl_Print(BSTR)`; 没这一行时数值实参裸递当 BSTR 指针 (X=0 ⇒ NULL)。
        {"vb6_UserControl_Print", {"BSTR"}},
        {"vb6_GetSetting",    {"BSTR", "BSTR", "BSTR", "BSTR"}},   // (app, section, key[, default])
        {"vb6_SaveSetting",   {"BSTR", "BSTR", "BSTR", "BSTR"}},   // (app, section, key, setting)
        {"vb6_DeleteSetting", {"BSTR", "BSTR", "BSTR"}},           // (app, section[, key])
        {"vb6_GetAllSettings", {"BSTR", "BSTR"}},                  // (app[, section])
        {"vb6_App_StartLogging", {"BSTR", "int32_t"}},             // App 日志: 目标, 模式
        {"vb6_App_LogEvent", {"BSTR", "int32_t"}},                 // App 日志: 消息, 事件类型(缺省由 conv_output 补 4)
        // b989: `Call Width(1, 80)` deliberately has no semantic Function symbol
        // (registering Width in the global builtin table made symTab_.lookupModule("Width")
        // answer Void in WithMemberExpr/comPackExpr and changed every `.Width` read).
        // RTL prototype is `void vb6_Width(int32_t filenumber, int32_t width)`.
        {"vb6_Width", {"int32_t", "int32_t"}},
        {"vb6_MsgBox",        {"BSTR", "int32_t", "BSTR", "BSTR", "int32_t"}},  // 账 #490 §B178:
                                                                    //   1 = buttons; 3/4 = helpfile/context
                                                                    //   (原型已收满五参, 缺位由 conv_output 补)
                                                                    //   两形 C 出口不收 (MsgBox1)
        {"vb6_InputBox",      {"BSTR", "BSTR", "BSTR", "int32_t", "int32_t", "BSTR", "int32_t"}},
        {"vb6_SendKeys",      {"BSTR", "int32_t"}},                // 1 = wait
        {"vb6_SetAttr",       {"BSTR", "int32_t"}},                // 1 = attributes
        {"vb6_SavePicture",   {"", "BSTR"}},                      // 0 = picture(void*) —— 不是串也不是数值
        {"vb6_Format",        {"", "BSTR", "int32_t", "int32_t"}}, // 0 是 VARIANT 形参, 由 conv_output
                                                                    //   的装箱那腿办, 这里刻意留空
        // 账 #432 §B206 (第一百零三刀): 这一站之前**两级答案全空** (这张表没有它 +
        // `getRuntimeParamCType` 也没有), 于是 `FormatDateTime(<一枚槽>, n)` 把整枚
        // vb6_VARIANT 裸交进 `double` 形参 = cl C2440, **整份工程编不过**。真语料 44 处里
        // 13 处吃这一格; 逐形真编译读数 = 十二形里**八形硬错误 / 四形编得过**
        // (`.build/k672_k103_readings.md`)。两档都按 RTL 的 C 形参答
        // (`vb6rtl_builtin.h:72` `vb6_FormatDateTime(double dateSerial, int32_t namedFormat)`)，
        // 下游现成会发 `vb6_VariantToDouble` / `vb6_VariantToLong` —— 零新形状。
        {"vb6_FormatDateTime", {"double", "int32_t"}},
        // 账 #433 §B207 (第一百零五刀): 承面量测发现「date 形参吃 As String 实参」这一格**不止
        // FormatDateTime 一枚** —— 十二形探针里 Year/Month/Day/Weekday/Hour/DateAdd/DatePart/
        // DateDiff 连同 FormatDateTime 共 9 处**全部** C2440(无法从 BSTR 转换为 double)，两台同形。
        // 本来只有 FormatDateTime 在这张表里(§B206 补的)，所以只有它走 rtParamType 这条臂;
        // 其余 8 枚两张表都答不出这一位要 double ⇒ rtParamType 为空 ⇒ 整条臂跳过 ⇒ BSTR 裸递。
        // 下面的 C 档**逐枚照 RTL 的 C 形参实读** (vb6rtl_builtin.h:332-344)，不是按名字推的。
        // ⚠ 登这张表只让 **Variant 实参**那一半走既有提取 (vb6_VariantToDouble，本来就红、
        //   登表即修)；**文本实参**那一半由 `builtinNoParamTableFormalIsDate` + arg_variant
        //   里新加的那条臂办 (走 vb6_CDate 按日期解析)，两件事刻意分开记。
        {"vb6_Year",        {"double"}},
        {"vb6_Month",       {"double"}},
        {"vb6_Day",         {"double"}},
        {"vb6_Hour",        {"double"}},
        {"vb6_Minute",      {"double"}},
        {"vb6_Second",      {"double"}},
        {"vb6_Weekday",     {"double", "int32_t"}},
        {"vb6_DateAdd",     {"BSTR", "double", "double"}},
        {"vb6_DateDiff",    {"BSTR", "double", "double", "int32_t", "int32_t"}},
        {"vb6_DatePart",    {"BSTR", "double", "int32_t", "int32_t"}},
    };
    auto it176 = kNoTableFormalKinds176.find(callee);
    if (it176 == kNoTableFormalKinds176.end()) return "";
    if (pos >= it176->second.size()) return "";
    return it176->second[pos];
}

// 账 #433 §B207 (第一百零五刀): 「这一位要的是不是日期」—— 自带名单，**不从 C 签名反推**。
// 为什么必须自带: C 侧全叫 `double`，而引擎对文本实参的答案**按 builtin 分两种**。实测
// (cscript 代理, 尺 `.build/k207d_fdt.vbs`): `FormatDateTime("46027", 0)` = 2026/1/5 (纯数字
// 文本按序列号那天, err=0)、`"2026/1/5"` = 2026/1/5、`"abc"` = 空串 + err=13 —— 全都按**日期
// 解析**；而 `Sqr("4")` = 2、`Pow("2", 3)` = 8 是**数值折算**。拿 `rtParamType == "double"`
// 当「这是日期位」的判据会把后者一起误伤，所以名单与 C 签名各走各的。
//
// 名单的位次照上面 kNoTableFormalKinds176 同一口径 (**发码位号**)，且逐枚对过 RTL 的 C 形参。
// ⚠ 名单里故意**只有日期形参**：`vb6_DateAdd` 的 `number` 位也是 double，但它是**加的个数**
//   不是日期 —— 引擎 `DateAdd("d", "3", d)` 的 "3" 是数量(3 天)，按日期解析成 1900-01-03 再加
//   会答出别的日子。这一位不在名单里(见 arg_variant 那条臂的判据)，文本实参仍是 C2440。
bool CCodeGen::builtinNoParamTableFormalIsDate(const std::string& callee, size_t argc,
                                               size_t pos) const {
    static const std::unordered_map<std::string, std::vector<int>> kDateFormalPos433 = {
        {"vb6_FormatDateTime", {0}},
        {"vb6_Year",     {0}}, {"vb6_Month",    {0}}, {"vb6_Day",   {0}},
        {"vb6_Hour",     {0}}, {"vb6_Minute",   {0}}, {"vb6_Second",{0}},
        {"vb6_Weekday",  {0}},
        {"vb6_DateAdd",  {2}},                       // 位 2 是 date; 位 1 的 number 是「个数」
        {"vb6_DateDiff", {1, 2}},                    // 两个 date 位
        {"vb6_DatePart", {1}},
    };
    auto it = kDateFormalPos433.find(callee);
    if (it == kDateFormalPos433.end()) return false;
    if (pos >= argc) return false;
    for (int p : it->second) { if (static_cast<size_t>(p) == pos) return true; }
    return false;
}

// 账 #434 §B208 (第一百零六刀): 「这一位要的是不是数值」—— 自带名单，与日期那一问**逐位互斥**。
// 出口 `vb6_CDbl`：八格与引擎逐格相同(尺 .build/k434_oracle.vbs)——
//   Sqr("4")=2 / Abs("-4")=4 / Int("3.7")=3 / Sqr("1,234.5")=35.135…(区域化数字**也收**) /
//   Abs(" 42 ")=42(空白**也收**) / Sqr("abc")=err13 / Sqr("")=err13 / **Sqr("2026/1/5")=err13**。
// 最后一格是**判别格**：日期串进数值形参要**报错**，所以这一族绝不许复用 vb6_CDate
//   (§B207 那一族才是日期解析)。`vb6_Val` 也不行 —— 它是 Val 的宽松语义(遇非数字就停、
//   永不报错)，引擎这一格要的是 13。
// ⚠ 位次照发码位号，且**逐位**登记：同一枚 vb6_DateAdd 的位 1 与位 2 答案不同(见上面那一问)。
bool CCodeGen::builtinNoParamTableFormalWantsNumericFold(const std::string& callee, size_t argc,
                                                        size_t pos) const {
    static const std::unordered_map<std::string, std::vector<int>> kNumericFoldPos434 = {
        // 一元数值族：位 0。RTL 的 C 形参逐枚实读 (vb6rtl_builtin.h:332-344 之外那一批)。
        {"vb6_Sqr",  {0}}, {"vb6_Abs",  {0}}, {"vb6_Sgn",  {0}},
        {"vb6_Int",  {0}}, {"vb6_Fix",  {0}}, {"vb6_Round", {0}},
        {"vb6_Sin",  {0}}, {"vb6_Cos",  {0}}, {"vb6_Tan",  {0}},
        {"vb6_Atn",  {0}}, {"vb6_Log",  {0}}, {"vb6_Exp",  {0}},
        // 位 1 是**个数**(引擎 DateAdd("d","3","2026/1/5") = 2026/1/8)，位 2 才走日期名单。
        {"vb6_DateAdd", {1}},
    };
    auto it = kNumericFoldPos434.find(callee);
    if (it == kNumericFoldPos434.end()) return false;
    if (pos >= argc) return false;
    for (int p : it->second) { if (static_cast<size_t>(p) == pos) return true; }
    return false;
}

bool CCodeGen::builtinNoParamTableStringSlot(const std::string& callee, size_t argc, size_t pos,
                                             Vb6Type firstArgType) const {
    // 「哪一位是字符串形参」= 上面那一问在 BSTR 档上的投影 (不是第二份名单)。
    return builtinNoParamTableFormalCType(callee, argc, pos, firstArgType) == "BSTR";
}

// 账 #305 §B171 (第六十二刀): 「按 C 文本认槽」这一问漏认的那一族 —— 类字段的 Variant 槽读。
// 两条发码路 (§B168/§B169 那张表的两处成员读) 现在在尾注里带上 ` variant` 这个词, 而**只有**
// Variant 那一档带 —— 所以这一问的答案仍然只有那张表一个来源, 这里只是把它读回来。
// 判据钉在**串尾**: 成员读的 C 就是 `obj->fld  /* ... */`, 尾注后头什么都不许有 ——
// 拿 "包含" 判会把 `vb6_CStr(h->PZ /*...*/)` 那种**已经消费过槽**的表达式也答成槽 (反向 C2440)。
bool CCodeGen::cExprIsVariantSlotFieldRead(const std::string& cExpr) const {
    static const std::string tail = " field variant */";
    return cExpr.size() >= tail.size()
        && cExpr.compare(cExpr.size() - tail.size(), tail.size(), tail) == 0;
}

// §B172 同一出口的识别半: 「这枚 C 文本是不是类数据字段的读」。三种形态都由
// classFieldReadExpr 拼出 (见上), 后缀只差 ` variant` / ` voidptr` 那一档 ——
// 判据钉在**串尾**: 表达式可能是「内层调用 + 实参里的字段尾注」(Layers.c 两条 C2143
// 就是这么长出来的), 按「包含」判会把它一并答成读。
bool CCodeGen::cExprIsClassFieldRead(const std::string& cExpr) const {
    static const char* const kTails[] = {
        " field */", " field variant */", " field voidptr */",
    };
    for (const char* t : kTails) {
        const std::string tail(t);
        if (cExpr.size() >= tail.size()
            && cExpr.compare(cExpr.size() - tail.size(), tail.size(), tail) == 0) {
            return true;
        }
    }
    return false;
}

// 账 #305 第二百四十四刀: 「这发交回的 C 是不是裸晚绑定调用的结果」—— 唯一主人。
//   口径 = 位置 0 的严格前缀 (不剥外层括号, 见 cgen_helpers.inc 那两条声明的理由)。
// 账 #305 第二百四十六刀: 名单从四条缩成三条 —— 撤掉属性读那枚交回**对象指针**的出口。
//   理由不是新决定的: 「哪个 COM 出口交回的是 calloc 出来的 VARIANT 包装、哪个交回的是对象本身」
//   这一问在账 #255 就有一位主人 (comObjectRefFromCallExpr, 它的注释直接写着那两个交回对象的
//   出口「不在清单里, 再套一层就错」)。本名单与它必须同答: 把交回对象指针的那一枚递进
//   vb6_ComResultToBool = 拿 IDispatch* 当 VARIANT* 解引用, 还顺手 free 一个 COM 指针。
//   ⚠ 哨兵 R3 钉住这一点: 名单里恰好三条带引号的前缀, 属性读那一枚出现即红。
bool CCodeGen::cExprIsBareComResult(const std::string& cExpr) const {
    static const char* const kLateCallResults[] = {
        "vb6_ComCall(",
        "vb6_ComCallByDispid(",
        "vb6_ComGetProp(",
    };
    for (size_t i = 0; i < sizeof(kLateCallResults) / sizeof(kLateCallResults[0]); ++i) {
        std::string lit(kLateCallResults[i]);
        if (cExpr.size() >= lit.size() && cExpr.compare(0, lit.size(), lit) == 0) return true;
    }
    return false;
}

// 第394格: 对象出口与标量站的换算主人搬到了 cgen_expr_binary_util.cpp
// (本文件是 condition_truth_authority 的哨兵区: 名单只许住在 cExprIsBareComResult 那里,
//  再写一份就是第二百四十六刀撤掉的那类事故之源)。

// 账 #305 第二百四十四刀: 「把这条 C 表达式折成 VB6 的真值测试」的唯一主人。
//   落地前只有装箱那一站 (boxToVariant) 认得「裸晚绑定调用」这一档; 条件那一族问的是
//   cExprIsVariant (认「是不是槽」), 而那一头发出去的是指针 ⇒ 答否 ⇒ 一行都不包 ⇒
//   if (ptr) 恒真 (真语料按产物 82 处 / 27 份文件, 读数见账 #305 第二百四十三刀)。
// §11.277 (第二百九十五刀): 静态 Object 变量的唯一判据 —— 符号表类型，不按名表。
//   名表（knownObjectVars_）是按**名字**收的，与另一个过程里同名的 `newValue As Boolean`
//   撞车时会把 int16_t 当指针发出去（ucTreeView 主窗当场起不来）。
bool CCodeGen::isStaticObjectVarExpr(const Expr* e, const std::string& cExpr) const {
    if (!e || e->kind != ASTNodeKind::IdentifierExpr) return false;
    const std::string nm = Symbol::toLower(static_cast<const IdentifierExpr&>(*e).name);
    // 三张 per-过程 表先否决：变体槽 / 布尔 / 字符串各有主人。
    if (knownVariantVars_.count(nm) || knownBoolVars_.count(nm)
        || knownBstrVars_.count(nm)) return false;
    // 文本守卫：发出去的 C 文本必须就是这个变量本身（或它的解引用）。
    // `If Err Then` 的 cond 文本是 `vb6_ErrNumber()` —— 按名字认会把它当对象站
    // （实测 9 份存量工程的发码里蹦出 vb6_ObjectScalarBool((void*)(vb6_ErrNumber()))）。
    if (!cExpr.empty()) {
        const std::string low = Symbol::toLower(cExpr);
        if (low != nm && low != "(*" + nm + ")") return false;
    }
    Symbol* sym = symTab_.lookup(nm);
    if (!sym) sym = symTab_.lookupModule(nm);
    // §11.279 (第二百九十七刀): 类模块里的**同名碰撞**先否决 ——
    // VBFlexGrid.ctl(16205) `If Fix(Value) > MaxDate`，`Value As Date` 是过程形参，
    // 而类自己还有一个 `Value` 属性；`symTab_.lookup("value")` 在那份工程里拿到的是
    // 属性那一枚（Object）⇒ 发码出 `vb6_ObjectScalarDouble((void*)(Value))` ⇒ C2440 /
    // C2198（本机 89s 复现）。所以先问一遍表达式档位：**明确是标量就一律否决**。
    // 静态 Object 变量这一档 inferExprType 答的不是标量（Object/Unknown/Variant 族），
    // 所以两条既有针脚（b306/b307）逐行不变。
    switch (inferExprType(const_cast<Expr&>(*e))) {
    case Vb6Type::Integer: case Vb6Type::Long: case Vb6Type::Byte:
    case Vb6Type::Double:  case Vb6Type::Single: case Vb6Type::Currency:
    case Vb6Type::Date:    case Vb6Type::Boolean: case Vb6Type::String:
        return false;
    default: break;
    }
    if (sym) {
        // 有符号就只信符号：`newValue As Boolean` 这种同名参数绝不能再被名表误判。
        return sym->type == Vb6Type::Object && !sym->isArray
            && (sym->kind == SymbolKind::Variable || sym->kind == SymbolKind::Parameter);
    }
    // 符号表查不到（比如被包在 With / 工厂里的局部）才退回名表 —— 名表按名字收，
    // 只在“确实找不到声明”时当兜底。
    return knownObjectVars_.count(nm) || knownTypedComVars_.count(nm)
        || knownClassVars_.count(nm);
}

// §11.280 (第二百九十八刀): 严格版 —— `ucScrollbar.ctl` 的 `Property Let Value(ByVal New_Value As Long)`
// 在整工程里被发成 `vb6_ObjectScalarDouble((void*)(New_Value))`（Long 强转指针）：
// 那个名字在**别的类**里也是 Object 参数，名表/递归查找都命中它。
// 这里改成「本作用域先问」：当前过程里声明了这个名字（参数/局部）就以它的档位为准，
// 只有本作用域查不到才问模块级；两条都必须是 `Vb6Type::Object` 的变量/参数。
// 带类型 COM 变量（knownTypedComVars_）不在本刀的实测面内，一律不接。
bool CCodeGen::isStaticObjectVarExact(const Expr* e, const std::string& cExpr) const {
    if (!e || e->kind != ASTNodeKind::IdentifierExpr) return false;
    const std::string nm = Symbol::toLower(static_cast<const IdentifierExpr&>(*e).name);
    if (knownVariantVars_.count(nm) || knownBoolVars_.count(nm)
        || knownBstrVars_.count(nm)) return false;
    if (!cExpr.empty()) {
        const std::string low = Symbol::toLower(cExpr);
        if (low != nm && low != "(*" + nm + ")") return false;
    }
    // 明确标量就一律否决（同 isStaticObjectVarExpr 的上一条加固）。
    switch (inferExprType(const_cast<Expr&>(*e))) {
    case Vb6Type::Integer: case Vb6Type::Long: case Vb6Type::Byte:
    case Vb6Type::Double:  case Vb6Type::Single: case Vb6Type::Currency:
    case Vb6Type::Date:    case Vb6Type::Boolean: case Vb6Type::String:
        return false;
    default: break;
    }
    const auto isObjVar = [](const Symbol* s) {
        return s && s->type == Vb6Type::Object && !s->isArray
            && (s->kind == SymbolKind::Variable || s->kind == SymbolKind::Parameter);
    };
    (void)isObjVar;
    // §11.280: 只信**本过程**那张表（`procObjectVars_`，每过程入口清一次）——
    // knownObjectVars_ 是模块级累积的，同名参数会串到别的过程去（`New_Value As Long` 那次就是）。
    if (procObjectVars_.count(nm)) return true;
    // §11.281: 模块级 `Public o As Object` 不在过程表里（它每过程入口被清）。
    // 回符号表问**模块作用域的那一枚变量**（kind==Variable，不是 Parameter/Property）——
    // 这样既接住模块级对象，又不会把别的过程的同名形参请回来。
    if (const Symbol* ms = symTab_.lookupModule(nm)) {
        return ms->kind == SymbolKind::Variable && ms->type == Vb6Type::Object && !ms->isArray;
    }
    return false;
}

// §11.281 (第二百九十九刀): 对象值站的**非裸变量**槽。
// 真机 P334 的读数（目标全预置 n=7）：
//   E03 `Abs(a(0))`，`Dim a(1) As Object`、元素 Nothing ⇒ **91**，n 仍是 7；
//   E04 同一格 `Set a(0) = lObj` ⇒ **450**，n 仍是 7；
//   E05 `Abs(GetObj())`（返 `As Object`，返回槽未设）⇒ **91**，n 仍是 7；
//   E06 同一形返活 Collection ⇒ **450**，n 仍是 7。
// 旧发码把这两形直接交给 `vb6_Abs`：`vb6_Abs(VB6_SA_AT(void*, a, 0))` /
// `vb6_Abs(vb6_GetObj())` ⇒ **C2440**（无法从 void* 转为 double）。
// 判据来源：① 数组元素问 `arrayElemTypes_`（声明那张表）是不是 Object；
//        ② 零参调用问符号表里那支过程是不是 Function/PropertyGet 且返 Object。
// 两者都必须排除变体/串/布尔名表（同裸变量那一支的口径）。
bool CCodeGen::isObjectValueSlot(const Expr* e, const std::string& cExpr) const {
    if (!e) return false;
    if (e->kind == ASTNodeKind::IdentifierExpr) return isStaticObjectVarExact(e, cExpr);
    // §11.283 (第三百零一刀): UDT 的**对象字段**槽 —— 真机 P339：
    //   `Abs(u.o)`，`Type TUdt: o As Object: End Type`：Nothing ⇒ **91**（n 不动），
    //   `Set u.o = lObj` 后 ⇒ **450**（n 不动）。与数组元素槽同一档。
    // 旧形直接发 `vb6_Abs(u.o  /* udt objfield void* */)` ⇒ C2440（void* ⇒ double）。
    // 判据只认**声明为 Object 的字段**（udtFieldObjCType 答 "void*"）：类实例字段
    // （vb6_cls_*）那一档没量过，不接。
    if (e->kind == ASTNodeKind::MemberAccessExpr) {
        const auto& ma283 = static_cast<const MemberAccessExpr&>(*e);
        if (!ma283.object || ma283.object->kind != ASTNodeKind::IdentifierExpr) return false;
        const std::string base283 = Symbol::toLower(
            static_cast<const IdentifierExpr&>(*ma283.object).name);
        auto itU283 = knownUdtVars_.find(base283);
        if (itU283 != knownUdtVars_.end()) {
            return udtFieldObjCType(itU283->second, Symbol::toLower(ma283.memberName)) == "void*";
        }
        // §11.284 (第三百零二刀): 类实例的 **Property Get 返回槽** —— 真机 P340（VB6Mini
        // `/make` 带着 `.vbp` 的 `Class=Class1; Class1.cls` 行，exit=0）：
        //   `Abs(c.Prop)` / `Len(c.Prop)` / `c.Prop & "x"` / `c.Prop + 1` ⇒
        //   Nothing **91**、活对象 **450**（值站口径；不是字面 Nothing 的 13，也不是
        //   变体载体的 438）。旧形发 `vb6_Abs(vb6_Class1_prop_get_Prop(c))` ⇒ C2440。
        // 权威：类符号的 memberReturnTypes（只收 Function/PropertyGet，字段不入表）。
        if (symTab_.moduleScope()) {
            const std::string cls284 = inferClassTypeOfExpr(*ma283.object);
            if (!cls284.empty()) {
                const std::string clsLow284 = Symbol::toLower(cls284);
                const std::string memLow284 = Symbol::toLower(ma283.memberName);
                for (const auto& [k284, csym284] : symTab_.moduleScope()->symbols()) {
                    (void)k284;
                    if (csym284->kind != SymbolKind::Class) continue;
                    const bool hit284 = csym284->isExternal
                        ? (Symbol::toLower(csym284->sourceModule) == clsLow284)
                        : (Symbol::toLower(csym284->name) == clsLow284);
                    if (!hit284) continue;
                    auto it284 = csym284->P().memberReturnTypes.find(memLow284);
                    return it284 != csym284->P().memberReturnTypes.end()
                        && Symbol::toLower(it284->second) == "object";
                }
            }
        }
        return false;
    }
    if (e->kind != ASTNodeKind::IndexOrCallExpr) return false;
    const auto& ic = static_cast<const IndexOrCallExpr&>(*e);
    if (!ic.callee || ic.callee->kind != ASTNodeKind::IdentifierExpr) return false;
    const std::string nm = Symbol::toLower(static_cast<const IdentifierExpr&>(*ic.callee).name);
    if (knownVariantVars_.count(nm) || knownBoolVars_.count(nm)
        || knownBstrVars_.count(nm) || procObjectVars_.count(nm)) return false;
    if (!ic.positional.empty()) {
        // ① 数组元素：声明表说了算（`Dim a(1) As Object` 的元素档是 Object）。
        auto it = arrayElemTypes_.find(nm);
        return it != arrayElemTypes_.end() && it->second == Vb6Type::Object;
    }
    // ② 零参调用：过程返回槽。`As Object` 的函数/Property Get 才接。
    const Symbol* s = symTab_.lookup(nm);
    if (!s) s = symTab_.lookupModule(nm);
    return s && s->type == Vb6Type::Object
        && (s->kind == SymbolKind::Function || s->kind == SymbolKind::PropertyGet);
}

std::string CCodeGen::conditionTruthExpr(const std::string& cExpr, Expr* cond) const {
    if (cExprIsBareComResult(cExpr)) return "vb6_ComResultToBool(" + cExpr + ")";
    // 第394格: 对象出口问真值 —— 对象出口对**标量返回**恒答 NULL（⇒ 假）。VB6 问的是方法
    // 的返回值，不是「拿没拿到对象」，所以这一档必须换主 VARIANT 出口再折真值。
    // (换算主人: cgen_expr_binary_util.cpp 的 comCallObjectToVariant)
    if (const std::string v394 = comCallObjectToVariant(cExpr); !v394.empty()) {
        return "vb6_ComResultToBool(" + v394 + ")";
    }
    // §11.277 (第二百九十五刀): 静态 Object 进真假站 —— 真机 P326 G08/G09：Nothing ⇒ 91、
    // 活对象 ⇒ 450，两种都走**真**分支（旧形 `if (ptr)` 也是真，但一声不响）。
    // 只认**通用 Object** 那一档（真机量过的就是它）；类实例/类型化 COM 变量那一族
    // 不动 —— 它们在语料里大量出现在 `If <控件/类> Then` 的位置，没有真机读数之前
    // 不能把 450 拍上去（uctreeview 像素夹子当场红就是这条）。
    if (isStaticObjectVarExpr(cond, cExpr)) {
        return "vb6_ObjectScalarBool((void*)(" + cExpr + "))";
    }
    // §11.255 (第二百七十三刀): 条件位上的比较/逻辑表达式 —— Null 当**假**。
    //   真机 P280: F1 `If (Trim(Null) = "")` ⇒ False 支; F3 Do While ⇒ 0 轮;
    //   F4 ElseIf ⇒ 走 elseif; F5 While ⇒ 0 轮。改前右值折成裸 int, True 那一支
    //   被走进去。只接守卫命中的那些形, 其余条件 (含裸槽) 逐字节不变。
    {
        std::string box255 = nullGuardBoxV255(cond, cExpr);
        if (!box255.empty() && box255 != cExpr) {
            return "vb6_VariantToBool(" + box255 + ")";
        }
    }
    bool isVar = isVariantSlot(cExpr, nullptr);  // P1.3: ast 不可得 (cExpr 为形参)
    if (!isVar && cond && cond->kind == ASTNodeKind::IdentifierExpr) {
        std::string low = Symbol::toLower(static_cast<IdentifierExpr&>(*cond).name);
        if (knownVariantVars_.count(low)) isVar = true;
    }
    if (isVar && cExpr.find("vb6_VariantToBool(") == std::string::npos) {
        return "vb6_VariantToBool(" + cExpr + ")";
    }
    return cExpr;
}

// 第一百零一刀 (§11.79): 条件位的晚绑定读 —— 真机 H1–H5 读数：
//   单行 If（有/无 Else）/ 多行 If 块 / ElseIf / Do While 的条件里一旦报 438，
//   那一支**都执行**（n=7）—— 不是「整句中止」，也不是「当假」。
// 形：序号在**求条件之前**捕下，求完再问 —— 变了就按真，否则用算出来的值。
// 只对含晚绑定成员读的条件发；其余条件逐字节不变。
std::string CCodeGen::guardCondLateRead(const std::string& cExpr, Expr* cond) {
    if (!cond || !exprHasLateBoundComRead(cond)) return cExpr;
    const std::string sv = "_c" + std::to_string(stmtAbortSeq_++);
    c_.emitLine("const int32_t " + sv + " = vb6_ErrSerial();");
    return "vb6_CondIfErr(" + sv + ", (" + cExpr + "))";
}

// 第一百零三刀 (§11.81): 取反站 (Do Until) 与后测两站 (Loop While / Loop Until) 的条件守卫。
// 真机 J 族量到「报错 ⇒ 从该语句的下一条继续」与极性无关：前测进体、后测出循环。
// 这几站对「下一条」的落点与同向站相反，所以用报错按假的那一枚入口。
std::string CCodeGen::guardCondLateReadNoErr(const std::string& cExpr, Expr* cond) {
    if (!cond || !exprHasLateBoundComRead(cond)) return cExpr;
    const std::string sv = "_c" + std::to_string(stmtAbortSeq_++);
    c_.emitLine("const int32_t " + sv + " = vb6_ErrSerial();");
    return "vb6_CondIfNoErr(" + sv + ", (" + cExpr + "))";
}

// 账 §56.40: 「这枚工程类成员的**方法**返回档是不是 Variant」—— 权威是类符号的
// memberReturnTypes (与 inferExprType 的同名映射同源: cgen_util_type.cpp 里
// 「类实例成员函数返回类型」那一节)。窄口径: 只认表里**明写 variant** 的那一档,
// 不做别的推断 —— 判宽了会把非 Variant 实参套上 vb6_VariantToXxx, 反向 C2440。
bool CCodeGen::classMemberMethodReturnsVariant(const std::string& className,
                                                const std::string& memberName,
                                                bool* knownOut) const {
    if (knownOut) *knownOut = false;
    if (className.empty() || memberName.empty()) return false;
    if (!symTab_.moduleScope()) return false;
    const std::string memLower = Symbol::toLower(memberName);
    const std::string clsLower = Symbol::toLower(className);
    for (const auto& [k, csym] : symTab_.moduleScope()->symbols()) {
        if (csym->kind != SymbolKind::Class) continue;
        const bool hit = csym->isExternal
            ? (Symbol::toLower(csym->sourceModule) == clsLower)
            : (Symbol::toLower(csym->name) == clsLower);
        if (!hit) continue;
        auto it = csym->P().memberReturnTypes.find(memLower);
        if (it == csym->P().memberReturnTypes.end()) return false;
        if (knownOut) *knownOut = true;
        return Symbol::toLower(it->second) == "variant";
    }
    return false;
}

// P1.2 三问之二: 「C 侧这段文本是不是**整只 vb6_VARIANT 槽**」(而不是槽的地址/指针)。
// 文本那一半逐字沿用 Fix 038b/045 以来的判据 (下面整段注释与名单); AST 那一半只在
// 文本回答不了时兜底 (§B147 的口径: 发码改道 = AST ∪ 文本)。既有调用点仍走
// cExprIsVariant (文本投影), 所以本刀产物逐字节不变。
bool CCodeGen::isVariantSlot(const std::string& cExpr, const Expr* ast) const {
    // 去除前导空白和括号
    size_t start = 0;
    while (start < cExpr.size()) {
        char c = cExpr[start];
        if (c == '(' || c == ' ' || c == '\t' || c == '\n' || c == '\r') {
            start++;
        } else {
            break;
        }
    }
    if (start >= cExpr.size()) return false;

    if (cExpr == "vb6_UserControl_Font" || cExpr == "vb6_Ambient_Font") return false;

    // 账 #305 §B171 (第六十二刀): 类字段的 Variant 槽读 —— 此前这一问只认得「函数交槽」那一族
    //   (下面的前缀表) 与「数组元素是槽」那一族, 成员读一律答否, 于是实参装箱的两站把整只
    //   vb6_VARIANT 塞进标量槽 (`.bstrVal=h->PZ` ⇒ cl C2440, 两台都没 exe)。
    if (cExprIsVariantSlotFieldRead(cExpr)) return true;

    // 已知返回 vb6_VARIANT 的函数前缀。
    //
    // ⚠ 这张表**不是权威** —— 权威是 RTL 本身: 「一个内置出口交出来的 C 是不是整只槽」问的是
    //   RTL 里那句 `vb6_VARIANT vb6_X(...)` 声明。手写这张表就会与 RTL 走散, 而两个方向的走散都贵:
    //   少一名 = 下游按裸标量发码 (账 #305 §B146 的实物是 `CDec(...) + 1` 直接 C2088「+ 对于
    //   struct 非法」、`d = CDec("2.5")` C2440, 两台真编译都编不过); 多一名 = 死名躺着骗人
    //   (本表清掉了 11 条: RTL 里没有、400 份语料发码里也一次都没出现过 —— 逐名核过。
    //    第 12 条 `vb6_DispCallByVtbl(` 被这张 census 报成死名, 实测**不是**, 见下面那条的注释)。
    //   对账 = 第 54 道哨兵 scripts/check_builtin_slot_returns.ps1: 它从 RTL 派生「返回 vb6_VARIANT
    //   的函数」与「后端会 emit」两个集合, 两个方向逐名比这张表。
    //
    // _Generic 宏只有**每一档变目都交槽**时才登记 (vb6_VariantFromValue 是: 含
    //   `vb6_VARIANT: vb6_VariantIdentity` 档); vb6_CDbl / vb6_CInt / vb6_LenB / vb6_InStr 那一族
    //   宏交的是标量, 按名字登记会一律答错, 所以它们不进表。
    //   指针返回也不进表: vb6_VariantArrayElemPtr 交回 vb6_VARIANT*(槽的地址), 不是槽。
    // 名单本体已移到生成物 cgen_variant_slot_prefixes.inc (由
    // scripts/gen_variant_slot_prefixes.ps1 从 RTL 声明派生; 例外/排除的逐条理由写在脚本里)。
    // 这里只消费它, 不再手写名字 —— 手写清单与 RTL 走散的两个方向都贵 (§B146)。
    //
    // 逐名归因 (名单本体见 .inc; 这里保留每条的历史实物, 改 RTL 时对照用):
    //   VariantArrayGet / VariantArrayGetND      · §B150 秩≥2 晚绑定槽元素读
    //   vb6_VariantFromProjectInstance           · #407 视图/裸实例进对象档 (自套 C2039)
    //   FromComResult / FromStackVARIANT / FromValue / Empty / Long / Double / String /
    //   Bool / Array / Object / Null             · 槽构造族 (FromValue 是 _Generic 宏, 每档都交槽)
    //   LoadResData                              · Fix 090bz (需 VariantToSafeArray1D 提取)
    //   LoadResPicture / LoadResString           · vbeclipse: LoadRes 实参/返回全面 Variant 化
    //   DispCallByVtbl                           · Fix 068; **全表唯一的非 RTL 名** —— 语料
    //                                              mdQRCodegen 的工程过程在单模块下发成裸
    //                                              vb6_<proc>, variantReturnFuncs_ 够不着 (§B146)
    //   CallByName                               · Fix 110w (参与算术/关系运算, 否则 C2088)
    //   PA_GetVariant                            · rev37 ParamArray 按声明类型解包
    //   VarAddV / VarSubV / VarMulV / VarDivV    · §B145 Variant 四则
    //   CDec / CVErr / GetAllSettings / IIfVariant / VariantArrayGetVal
    //                                            · §B146 census 补漏 (misc.c:271 / conv.c:389 /
    //                                              registry.c:113 / com.c:698)
    //   VariantByte / Int / Single / Date / Identity + LongLong / ULong / ULongLong / SByte /
    //   UInteger                                 · ai/032 §6.6/§6.9 装箱出口五档 + rev20 补齐
    //                                              (「另立第二份名单」的教训)
    #include "backend/detail/expr/cgen_variant_slot_prefixes.inc"

    for (const auto& prefix : variantPrefixes) {
        if (cExpr.compare(start, prefix.size(), prefix) == 0) return true;
    }

    // Fix 040b: VB6_SA_AT(vb6_VARIANT, arr, idx) expands to an array element
    // of type vb6_VARIANT — also a Variant expression.
    if (cExpr.compare(start, 21, "VB6_SA_AT(vb6_VARIANT") == 0) return true;

    // §11.232 (第二百五十刀): 多维 Variant 数组元素 (`VB6_SA_ND_AT2(vb6_VARIANT, …)`) 同样是
    // Variant 槽。旧判据只认 1 维那一形，于是 `Dim b(1 To 2, 1 To 2) As Variant` 的
    // `Len(b(1,2))` 发成 `vb6_Len(vb6_VARIANT)` —— 当场 C2440（真机 P363 那一版的 C7/C8）。
    {
        static const std::string kNdVariantPrefixes[] = {
            "VB6_SA_ND_AT2(vb6_VARIANT", "VB6_SA_ND_AT3(vb6_VARIANT",
            "VB6_SA_ND_AT4(vb6_VARIANT", "VB6_SA_ND_ATN(vb6_VARIANT",
        };
        for (const auto& pfxNd : kNdVariantPrefixes) {
            if (cExpr.compare(start, pfxNd.size(), pfxNd) == 0) return true;
        }
    }

    // Fix 045: 检查项目函数是否返回 Variant — 通过 driver.cpp 预扫描构建的
    // C 函数名集合. 提取 C 表达式中的函数名 (从 start 到第一个 '(') 并查集合.
    if (variantReturnFuncs_) {
        size_t parenPos = cExpr.find('(', start);
        if (parenPos != std::string::npos) {
            std::string funcName = cExpr.substr(start, parenPos - start);
            if (variantReturnFuncs_->count(funcName)) return true;
        }
    }

    // 检查 (&(vb6_VARIANT){...}) 复合字面量 — 也是 VARIANT 类型
    // 但这种形式通常作为 ByRef 参数传递, 不需要再转换, 故不检测.

    // 文本那一半没认出来, 才问 AST 那一半 (数组本体不算槽, 由 variantOperandAST 排除)。
    return variantOperandAST(ast);
}

// 旧名 = isVariantSlot 的文本投影 (ast=nullptr)。既有调用点全部走这一形, 结果与改动前
// 逐字一致; P1.3 才逐站替换成带 AST 的命名接口。
bool CCodeGen::cExprIsVariant(const std::string& cExpr) const {
    return isVariantSlot(cExpr, nullptr);
}

// 账 #305 §B219 (第七十一刀): Len/Trim/LTrim/RTrim/UCase/LCase 的「Null 进、Null 出」变体位。
// 真 VB6 IDE 读数 (tests/vb6probe/NullFamilyProbe.bas): A1/B1/B4/B5/B6/B7 六格都是
// Null、Err 0。C3 改前六格都报 94 —— 实参站把 Variant 折成 BSTR 形参 (vb6_CStrStrict),
// 94 在造那枚临时量时就抛了, vb6_Len/vb6_Trim 根本见不到 Null。
//
// 判据只一条, 两站共用 (发码站与类型 oracle): 被调名 ∈ 六枚 ∧ 恰好一个实参 ∧
// 那个实参的 **VB 类型是 Variant** (数组本体不算: 那一档没读数, 保持原路)。
// 为什么必须共用: 发码站把调用名改成 *V 之后交回的是整只 VARIANT 槽, 而 oracle 要是
// 仍答 Long/String, 消费点 (比较/算术/Print#/MsgBox) 就会把结构体当标量发 ——
// 第五十二刀 Abs 那一版在**调用站**改名的实测教训正是这个 (vb6_AbsV(...) < 0.001
// 当场 C2440 + C2088)。反过来 oracle 答 Variant 而发码没改道, 就会给裸 int32 套
// vb6_VariantToLong ⇒ 同一类 C2440。
// §11.262 (第二百八十刀): 「这枚 Like 操作数可能是 Null」的唯一判据。
// 真机 P296 的读数：`"a" Like Null` / `Null Like "a"` / `Null Like Null` 三形全是
// **Null / Err 0**；非 Null 路径（A4/A10）一字未动。三形来源：
//   · `Null` 字面量（`vb6_VariantNull()`）；
//   · 整只 Variant 槽 / 成员（含 UDT 字段、With 成员）—— 数组本体不算；
//   · 同族 V 出口的调用（`Trim(Null) Like "x"` 那一形，交出来的已经是 VARIANT）。
bool CCodeGen::likeOperandMayNull(const Expr* e) const {
    if (!e) return false;
    if (e->kind == ASTNodeKind::LiteralExpr) {
        return static_cast<const LiteralExpr&>(*e).literalKind == LiteralKind::Null;
    }
    if (e->kind == ASTNodeKind::IndexOrCallExpr) {
        const auto& c = static_cast<const IndexOrCallExpr&>(*e);
        if (!nullFamilyVExitCName(c).empty()) return true;
    }
    bool isArr = false;
    return isDefinitelyVariantExpr(*const_cast<Expr*>(e), &isArr) && !isArr;
}

std::string CCodeGen::nullFamilyVExitCName(const IndexOrCallExpr& call) const {
    if (!call.callee || call.callee->kind != ASTNodeKind::IdentifierExpr) return std::string();
    std::string n = Symbol::toLower(static_cast<const IdentifierExpr&>(*call.callee).name);
    if (!n.empty() && n.back() == '$') n.pop_back();
    static const std::unordered_map<std::string, std::string> kExit = {
        {"len",   "vb6_LenV"},
        // C30-11 第九十一刀: LenB 与 Len 同一问（VB6 手册把两枚的 Variant 实参都按 String 看）
        // —— 它以前不在表里，`n = LenB(v)`（v=Null）于是走 `vb6_LenB(VariantToString(v))`
        // = 静默 0 / Err 0，而真机与 Len 同一条：94 且目标不动。
        {"lenb",  "vb6_LenBV"},
        {"trim",  "vb6_TrimV"},
        {"ltrim", "vb6_LTrimV"},
        {"rtrim", "vb6_RTrimV"},
        {"ucase", "vb6_UCaseV"},
        {"lcase", "vb6_LCaseV"},
        // §11.259 (第二百七十七刀): 取子串一族（见下面 multi259 那处注释）。
        // 真机 (.temp/k259p P291/P292): `Mid(Null,2)` / `Left(Null,2)` / `Right(Null,2)` /
        // `Mid(Null,2,1)` / `Left(Null,0)` 全是 **Null / Err 0**；改前 C3 是 94（串实参
        // 被折成 `vb6_CStrStrict`，临时量那一步就抛了）。
        {"left",  "vb6_LeftV"},
        {"right", "vb6_RightV"},
        {"mid",   "vb6_MidV"},
        {"str",   "vb6_StrV"},
        {"strcomp", "vb6_StrCompV"},
        {"instr", "vb6_InStrV"},
    };
    auto it = kExit.find(n);
    if (it == kExit.end()) return std::string();
    if (n == "instr") {
        if (call.positional.size() < 2 || call.positional.size() > 4
            || !call.positional[0]) return std::string();
        const Vb6Type first = inferExprType(*call.positional[0]);
        const size_t needle = builtinNoParamTableDispatchSlot(
            "vb6_InStr", call.positional.size(), first);
        if (needle == SIZE_MAX || needle == 0) return std::string();
        auto carriesNull = [&](Expr* e) -> bool {
            if (!e) return false;
            if (e->kind == ASTNodeKind::LiteralExpr) {
                return static_cast<const LiteralExpr&>(*e).literalKind == LiteralKind::Null;
            }
            if (e->kind == ASTNodeKind::IndexOrCallExpr) {
                const auto& inner = static_cast<const IndexOrCallExpr&>(*e);
                return !nullFamilyVExitCName(inner).empty();
            }
            if (e->kind == ASTNodeKind::WithMemberExpr) {
                bool isArr = false;
                const Vb6Type t = inferUdtFieldVb6Type(e, &isArr);
                if (t == Vb6Type::Variant && !isArr) return true;
                if (!withObjectInfoStack_.empty()) {
                    const auto& info = withObjectInfoStack_.back();
                    if (info.kind == WithObjKind::ClassInstance && !info.className.empty()
                        && classFieldIsVariantSlot(
                               info.className,
                               static_cast<const WithMemberExpr&>(*e).memberName)) {
                        return true;
                    }
                }
                return false;
            }
            if (e->kind != ASTNodeKind::IdentifierExpr
                && e->kind != ASTNodeKind::MemberAccessExpr) return false;
            bool isArr = false;
            return isDefinitelyVariantExpr(*e, &isArr) && !isArr;
        };
        if (!carriesNull(call.positional[needle - 1].get())
            && !carriesNull(call.positional[needle].get())) return std::string();
        return it->second;
    }
    const bool str260 = (n == "str" || n == "strcomp");
    if (str260) {
        const size_t want260 = (n == "strcomp") ? 2 : 1;
        if (call.positional.size() != want260 || !call.positional[0]) return std::string();
        // §11.262 (第二百八十刀): `Str` 这一枚不只认 Null 字面量了 —— 真机 P296 D5..D9 的
        //   实参是**变体槽**（`Str(v2)`），真机：v2=Null ⇒ Null/0、1.5 ⇒ " 1.5"、True ⇒ "True"。
        //   只放宽 `str`；`StrComp` 的第二参仍是 BSTR 形参（真机对它没有可用的读数），
        //   维持 §11.260 那条「首参 Null 字面量」原判，不随之放宽。
        if (n == "str") {
            if (!likeOperandMayNull(call.positional[0].get())) return std::string();
        } else if (call.positional[0]->kind != ASTNodeKind::LiteralExpr
                   || static_cast<const LiteralExpr&>(*call.positional[0]).literalKind != LiteralKind::Null) {
            return std::string();
        }
    }
    // §11.259 (第二百七十七刀): 取子串一族 Left/Right/Mid 与上面六枚同一条口径
    // （串实参是 Null ⇒ 结果 Null、Err 0），但它们是 2~3 参：**串在第一位**，
    // 其余位是数值档（照旧在实参站折，`Mid(Null, Null)` 的 94 从那里抛 —— 真机 P292 F17）。
    // 判据只放宽「几位」，串那一位仍走下面同一条类型审（不许在这里另问一遍）。
    // 位置在 `it` 取到之后：exit 名仍从同一张表出，后半段的 `it->second` 一字未动。
    if (!call.positional[0]) return std::string();
    const bool multi259 = (n == "left" || n == "right" || n == "mid");
    if (multi259) {
        if (call.positional.size() < 2 || call.positional.size() > 3) return std::string();
    } else if (!str260 && call.positional.size() != 1) {
        return std::string();
    }
    // 只认**整只槽变量**(简单变量/成员) —— 下标实参 (`RTrim$(lns(14))`, lns 是 String 数组)
    // 必须留原路: 那一形在实参站的 top 前缀判据 (`VB6_SA_AT(BSTR,`) 已经命中, 不会改道;
    // 若 oracle 这里仍答 Variant, 两边就不同步 —— 实测 b598_print_numeric 当场变成
    // `vb6_VariantToString(vb6_RTrim(VB6_SA_AT(BSTR, lns, 14)))` (BSTR 再套一层变形,
    // 而这个文件的语义一行没变)。所以判据收缩到发码站真会改道的那一形。
    const ASTNodeKind ak = call.positional[0]->kind;
    // §11.253 (第二百七十一刀): `Null` **字面量**也是这一族的实参形 ——
    //   真机 P274: `Trim(Null)` / `LTrim(Null)` / `RTrim(Null)` / `UCase(Null)` / `LCase(Null)`
    //   都是 **Null / Err 0**（这一族 Null 进 Null 出），而 `Left(Null,1)` 是 94。
    //   以前判据只认整只槽（简单变量/成员），字面量落到通用口 ⇒ `vb6_CStrStrict(Null)`
    //   在造临时量那一步就报 94（真机不报）。字面量形一定「不是数组」，所以直接答。
    if (ak == ASTNodeKind::LiteralExpr) {
        if (static_cast<const LiteralExpr&>(*call.positional[0]).literalKind == LiteralKind::Null) {
            return it->second;
        }
        return std::string();
    }
    // §11.253: 实参是**同族的 V 出口调用**也一样（`Len(Trim(x))` / `Len(Trim(Null))`）——
    //   那一形交出去的已经是 `vb6_VARIANT`（本函数对它的内部实参已经答过快），
    //   落到通用口会被 `vb6_CStrStrict` 折成 BSTR ⇒ Null 那档报 94（真机 P276 M7 = NULL/0）。
    if (ak == ASTNodeKind::IndexOrCallExpr) {
        const auto& inner = static_cast<const IndexOrCallExpr&>(*call.positional[0]);
        if (!nullFamilyVExitCName(inner).empty()) return it->second;
        return std::string();
    }
    if (ak != ASTNodeKind::IdentifierExpr && ak != ASTNodeKind::MemberAccessExpr
        && ak != ASTNodeKind::WithMemberExpr) {
        return std::string();
    }
    // 判据的**类型那一半**必须与发码站同一问: 发码站在
    // cgen_expr_call_arg_variant.inc 用的是 isVariantSlot(文本) || isDefinitelyVariantExpr(节点),
    // 这里拿不到文本, 就用后半句。**不能用 inferExprType** —— 它对 UDT 变量 / 对象 / 属性读
    // 一律回退成 Variant (该站第 77 行那条注释记的就是这个坑): 实测 Len(<UDT>) 会被判成变体位,
    // 而发码那边仍是 `((int32_t)sizeof(x))`, 两边当场不同步 —— modTileBlt / test_memdim /
    // ucSlider_2022 / Charts 2020 四份因此多出 `vb6_VariantToLong(((int32_t)sizeof(bmp)))` 这类
    // 无意义外包。
    bool argIsArray = false;
    if (ak == ASTNodeKind::WithMemberExpr) {
        // 账 #305 §B220 (第七十二刀): `With` 体内的 `.成员` —— 这一形**只在本格**认。
        // 为什么不把它教给 isDefinitelyVariantExpr: 那个判据是全局的 (UBound 的数组槽、
        // 装箱站、比较站都吃它), 而 `With c : UBound(.Values)` 里的 `.Values` 是
        // SafeArray 字段 —— 判成变体槽就会被包成 `vb6_VariantToSafeArray1DStrict(
        // vb6_SafeArray1D*)` = C2440 (Charts 2020 / ucTreeMaps 两台实测, 改前是好的)。
        // 档位仍问 UDT 字段那个唯一出口 inferUdtFieldVb6Type (它自己就认 WithMemberExpr),
        // 与 MemberAccessExpr 那一形同一个函数、同一口径。
        const Vb6Type tw = inferUdtFieldVb6Type(call.positional[0].get(), &argIsArray);
        if (tw != Vb6Type::Variant || argIsArray) {
            // UDT 表答不出 = 不是 `With <UDT>`; 类实例的 With 看字段表 —— 问**投影**不问底层表
            // (classFieldIsVariantSlot 就是「这枚成员声明档是 Variant」那一问; 直接调 classFieldKind
            //  会在 R8 那张「读侧三站 + 写侧一问 = 4」的名单里多长出第 5 处, 而这一问本来就有出口)。
            if (!withObjectInfoStack_.empty()) {
                const auto& infoW = withObjectInfoStack_.back();
                if (infoW.kind == WithObjKind::ClassInstance && !infoW.className.empty()
                    && classFieldIsVariantSlot(
                           infoW.className,
                           static_cast<WithMemberExpr&>(*call.positional[0]).memberName)) {
                    return it->second;
                }
            }
            return std::string();
        }
        return it->second;
    }
    if (!isDefinitelyVariantExpr(*call.positional[0], &argIsArray) || argIsArray) {
        return std::string();
    }
    // 数组本体不算 (读数没量过那一档, 不动)。
    const Vb6Type at = inferExprType(*call.positional[0]);
    if (static_cast<uint16_t>(at) & static_cast<uint16_t>(Vb6Type::Array)) return std::string();
    const Vb6Type base = static_cast<Vb6Type>(
        static_cast<uint16_t>(at) & ~static_cast<uint16_t>(Vb6Type::Array));
    if (base != Vb6Type::Variant) return std::string();
    return it->second;
}

// 账 #305 §B147: 「这枚表达式交出来的 C 是不是整只槽」的 AST 那一半 (另一半天然是
// 上面那张文本前缀表)。口径就一条: **发码改道吃 AST ∪ 文本, 类型 oracle 只吃 AST**,
// 于是「oracle 答 Variant」必然蕴含「改道真的发火、真的交出 vb6_VARIANT」。
// 反过来 (oracle 说槽、发码给裸标量) 就是第三十六刀造出的那一族静默回归: 消费点按
// Variant 那一档既不提取也不取整, 直接把裸 double 递进 vb6_ChkByte/ChkInt/ChkLong =
// C 在调用边界截断, 错误 6 也不报了 (§B147 的读数)。
// isArrOut 为真 = C 类型是 vb6_SafeArray1D* (Variant **数组本体**), 那不是槽, 不算。
bool CCodeGen::variantOperandAST(const Expr* e) const {
    if (!e) return false;
    bool isArr = false;
    return isDefinitelyVariantExpr(const_cast<Expr&>(*e), &isArr) && !isArr;
}

// P1.2 三问之一: 「这枚表达式的 VB 类型是不是 Variant」—— 只吃 AST。
// 为什么不看 isArrOut: 问的是**VB 类型**, `Variant()` 数组的类型仍然是 Variant;
// 「是不是整只槽」是另一个问句 (isVariantSlot), 由它排除数组本体。
bool CCodeGen::isVariantType(const Expr* e) const {
    if (!e) return false;
    return isDefinitelyVariantExpr(const_cast<Expr&>(*e));
}

// ============================================================
// <vbeclipse>: C 表达式是否**已经是 SafeArray1D\* 载体**
// ============================================================
// Split/Filter/Array 这些内置函数在 VB6 侧的类型是 Variant, 但 codegen 发的是
// 直接返回 vb6_SafeArray1D\* 的 RTL 调用。数组槽实参 (Join 首参 / UBound/LBound
// 首参) 的按 Variant 提取 (vb6_VariantToSafeArray1D) 若套在它们外面就是
// C2440 (vb6_SafeArray1D\* → vb6_VARIANT) —— 实测这三条形全中:
//   Join(Split(s, ","), "|") / UBound(Split(s, ",")) / Join(Filter(a, "x"), "|")
// 与 Fix 092g 的 _arr_N 特例同源、同解法, 区别只是这里包的是内置函数调用。
// P1.2 三问之三: 「这段 C 是不是 vb6_SafeArray1D* 载体」。判据本体原样搬到这里,
// cExprIsSafeArrayCarrier 只作既有调用点的投影 (不保留第二份清单)。
bool CCodeGen::isSafeArrayCarrier(const std::string& cExpr) const {
    size_t start = 0;
    while (start < cExpr.size()) {
        char c = cExpr[start];
        if (c == '(' || c == ' ' || c == '\t' || c == '\n' || c == '\r' || c == '*') {
            start++;
        } else {
            break;
        }
    }
    // 匿名数组临时量 (`Array(...)` → _arr_N, Fix 092g) 本身就是载体。
    if (cExpr.compare(start, 5, "_arr_") == 0) return true;

    static const std::vector<std::string> carrierPrefixes = {
        "vb6_Split(",                  // vb6_SafeArray1D* vb6_Split(...)
        "vb6_Filter(",
        "vb6_ArrayCreate(",
        "vb6_ArrayAssign1D(",          // 整体数组赋值的深拷贝 (Fix 170)
        "vb6_SafeArrayCreate1D(",
        "vb6_SafeArrayReDim1D(",
        "vb6_SafeArrayReDimPreserve1D(",
        // Fix <vbeclipse> rev3: 带 elemType 的新入口。注意**不能**指望上一行前缀
        // 命中 —— `vb6_SafeArrayReDimPreserve1D(` 与 `...1D_T(` 在第 25 个字符处分叉。
        "vb6_SafeArrayReDimPreserve1D_T(",
        // 账 #305 §B218 (甲) 第一百四十八刀: 那位主人的带回调兄弟同样在第 25 字符后分叉
        // (`_T(` 与 `_Tr(`), 漏了这一条就是「载体被再包一层」= 双重解引用。
        "vb6_SafeArrayReDimPreserve1D_Tr(",
        "vb6_VariantToSafeArray1D(",   // 已提取过, 再包一层就是双重解引用
        "vb6_VariantToByteArray(",
        "vb6_StringToByteArray(",
        "vb6_StrConvToByteArray(",
        "vb6_ComCallByteArray(",
    };
    for (const auto& prefix : carrierPrefixes) {
        if (cExpr.compare(start, prefix.size(), prefix) == 0) return true;
    }
    return false;
}

// 旧名 = isSafeArrayCarrier 的投影; 既有调用点不动 (P1.3 再逐站换名)。
bool CCodeGen::cExprIsSafeArrayCarrier(const std::string& cExpr) const {
    return isSafeArrayCarrier(cExpr);
}


// ============================================================
// Fix 038b-5: 运行时函数参数 C 类型查找表
// ============================================================
// 当 calleeParams 为空 (运行时/内置函数) 时, 通过函数名和参数索引查找
// 期望的 C 类型. 返回空字符串表示未知.

// §11.265 (第二百八十三刀): 「串实参交进**数值**形参」的唯一折算站。
// 同一句 VB6 语言事实在发码里原本只有一位主人 (Fix 431，只管**工程内过程**)，内置函数那半
// 从来没人问 —— `Chr("65")` / `Space(s)` 把 BSTR 直接交进 `int32_t` 形参，指针低四位当成号。
// 真机 P301/P302/P303 (`.temp/k265p/real`) 把这一族的答案钉住:
//   Space("3")=3 空格、Space(" 3 ")=3 空格、Space("abc")=13、Space("-1")=5；
//   Chr("65")="A"、Chr("abc")=13；Hex("255")="FF"、Oct("8")="10"、Hex("abc")=13；
//   Mid$("abcdef","2")="bcdef"、Left$("abc","2")="ab"。
// 口径 = 既有那套桥 (串过 vb6_NumVal 严格解析, 失败 13; 再按形参档收窄), 不新开一条解析路。
bool CCodeGen::stringArgToNumericBridge(Vb6Type formal, std::string& argVal, bool allowDate) const {
    switch (formal) {
        case Vb6Type::Long:     argVal = "vb6_CLng(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Integer:  argVal = "vb6_CInt(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Byte:     argVal = "vb6_CByte(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Boolean:  argVal = "vb6_BoolVal(" + argVal + ")"; return true;
        case Vb6Type::Single:   argVal = "vb6_CSng(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Double:   argVal = "vb6_CDbl(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Currency: argVal = "vb6_CCur(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::LongLong: argVal = "vb6_CLngLng(vb6_NumVal(" + argVal + "))"; return true;
        case Vb6Type::Date:
            if (!allowDate) return false;   // 日期位归 §B207 (vb6_CDate), 两站不许叠
            argVal = "vb6_DateVal(" + argVal + ")"; return true;
        default: return false;
    }
}

std::string CCodeGen::getRuntimeParamCType(const std::string& funcName, size_t paramIdx) {
    static const std::unordered_map<std::string, std::vector<std::string>> table = {
        // Array 创建/设置
        {"vb6_ArraySetLong",    {"vb6_SafeArray1D*", "int32_t", "int32_t"}},
        {"vb6_ArraySetBSTR",    {"vb6_SafeArray1D*", "int32_t", "BSTR"}},
        {"vb6_ArraySetDouble",  {"vb6_SafeArray1D*", "int32_t", "double"}},
        {"vb6_ArraySetVariant", {"vb6_SafeArray1D*", "int32_t", "vb6_VARIANT"}},
        {"vb6_ArrayGetLong",    {"vb6_SafeArray1D*", "int32_t"}},
        {"vb6_ArrayGetBSTR",    {"vb6_SafeArray1D*", "int32_t"}},
        {"vb6_ArrayGetDouble",  {"vb6_SafeArray1D*", "int32_t"}},
        // Fix <vbeclipse>: Unload / LoadPicture — 形参是对象指针 (HWND / IDispatch);
        // 实参是 COM 后期绑定读数 (VARIANT) 时按此表解包 (vb6_UnloadForm(l_View.View))。
        {"vb6_UnloadForm",      {"void*"}},
        {"vb6_LoadPictureEx",   {"BSTR"}},
        {"vb6_ArrayGetVariant", {"vb6_SafeArray1D*", "int32_t"}},
        // BSTR 操作
        {"vb6_BSTR_Assign",     {"BSTR*", "BSTR"}},
        {"vb6_BSTR_Concat",     {"BSTR", "BSTR"}},
        {"vb6_BSTR_ConcatFree", {"BSTR", "BSTR"}},
        {"vb6_BSTR_FromStr",    {"const wchar_t*"}},
        {"vb6_BSTR_Empty",      {}},
        {"vb6_BSTR_ToANSI",     {"BSTR"}},
        {"vb6_BSTR_Free",       {"BSTR*"}},
        {"vb6_BSTR_Clone",      {"BSTR"}},
        // 字符串比较/操作
        {"vb6_StrCmp",          {"BSTR", "BSTR"}},
        {"vb6_StrComp",         {"BSTR", "BSTR", "int32_t"}},
        {"vb6_Val",             {"BSTR"}},
        {"vb6_Trim",            {"BSTR"}},
        {"vb6_LTrim",           {"BSTR"}},
        {"vb6_RTrim",           {"BSTR"}},
        {"vb6_Left",            {"BSTR", "int32_t"}},
        {"vb6_Right",           {"BSTR", "int32_t"}},
        {"vb6_Mid",             {"BSTR", "int32_t", "int32_t"}},
        {"vb6_Len",             {"BSTR"}},
        {"vb6_LenB",            {"BSTR"}},
        {"vb6_InStr",           {"BSTR", "BSTR"}},
        {"vb6_Replace",         {"BSTR", "BSTR", "BSTR"}},
        {"vb6_Split",           {"BSTR", "BSTR"}},
        // §11.246: 分隔符是 Variant（真机把源形状判在分隔符转换之前），形参表跟着换。
        {"vb6_Join",            {"vb6_SafeArray1D*", "vb6_VARIANT"}},
        {"vb6_UCase",           {"BSTR"}},
        {"vb6_LCase",           {"BSTR"}},
        {"vb6_Space",           {"int32_t"}},
        // Fix 091e: StrConv(BSTR, int32_t, int32_t) — 实参为 Variant 时需
        // vb6_VariantToString (cAesCBC.c 25 StrConv(LoadResData(...), 64, 0) C2440)
        {"vb6_StrConv",         {"BSTR", "int32_t", "int32_t"}},
        {"vb6_String",          {"int32_t", "int32_t"}},
        {"vb6_Chr",             {"int32_t"}},
        {"vb6_Asc",             {"BSTR"}},
        {"vb6_Hex",             {"int32_t"}},
        // §11.220 (第二百三十七刀): 64 位载体那一阶（发码侧按静态档选名字）。
        {"vb6_HexLng64",        {"int64_t"}},
        {"vb6_OctLng64",        {"int64_t"}},
        // §11.221 (第二百三十八刀): 指针宽那一阶（LongPtr）。
        {"vb6_HexLngPtr",       {"intptr_t"}},
        {"vb6_OctLngPtr",       {"intptr_t"}},
        {"vb6_Oct",             {"int32_t"}},
        // 类型转换
        {"vb6_CStr",            {"vb6_VARIANT"}},
        {"vb6_CLng",            {"double"}},
        {"vb6_CInt",            {"double"}},
        {"vb6_CDbl",            {"double"}},
        {"vb6_CSng",            {"double"}},
        {"vb6_CBool",           {"vb6_VARIANT"}},
        {"vb6_CByte",           {"vb6_VARIANT"}},
        {"vb6_CDate",           {"vb6_VARIANT"}},
        {"vb6_CCur",            {"vb6_VARIANT"}},
        // ai/032: 四档无符号/窄整型转换函数 —— 与 vb6_CLng 同口径 (形参是 double,
        // Variant 实参由 cgen_expr_call_conv_numeric.inc 改写为 *V 版本)。
        {"vb6_CSByte",          {"double"}},
        {"vb6_CUInt",           {"double"}},
        {"vb6_CULng",           {"double"}},
        {"vb6_CULngLng",        {"double"}},
        // CLngLng: 同族的有符号 64 位档 (ComCtlsDemo ProgressBar.ctl 的 #If Win64 分支)
        {"vb6_CLngLng",         {"double"}},
        // twinBASIC 形 CLngPtr: 转 LongPtr, 同族 double 入口 (Variant 实参由
        // cgen_expr_call_conv_numeric.inc 改写为 *V 版本)。
        {"vb6_CLngPtr",         {"double"}},
        // 数组操作
        {"vb6_UBound",          {"vb6_SafeArray1D*", "int32_t"}},
        {"vb6_LBound",          {"vb6_SafeArray1D*", "int32_t"}},
        {"vb6_ArrayCreate",     {"int32_t"}},
        // 消息框
        {"vb6_MsgBox",          {"BSTR"}},
        {"vb6_MsgBox1",         {"BSTR"}},
        // 错误处理
        {"vb6_ErrRaise",        {"int32_t", "BSTR", "BSTR"}},
        // §11.219 (第二百三十六刀): 五参 Raise（helpfile / helpcontext）+ 那两格的读写出口。
        {"vb6_ErrRaiseEx",      {"int32_t", "BSTR", "BSTR", "BSTR", "int32_t"}},
        {"vb6_ErrHelpFile",     {}},
        {"vb6_ErrHelpContext",  {}},
        {"vb6_ErrSetSource",    {"BSTR"}},
        {"vb6_ErrSetDescription", {"BSTR"}},
        {"vb6_ErrSetHelpFile",  {"BSTR"}},
        {"vb6_ErrSetHelpContext", {"int32_t"}},
        {"vb6_ErrNumber",       {}},
        {"vb6_ErrDescription",  {}},
        {"vb6_ErrorFunc",      {"int32_t"}},   // §11.223: Error(n) 函数面
        {"vb6_ErrSource",       {}},
        {"vb6_ErrClear",        {}},
        // IsMissing
        // Fix 091k: RTL 实际签名 int32_t vb6_IsMissing(SAFEARRAY* psa) (ParamArray 专用,
        // 判断是否未传实参). 原表项 vb6_VARIANT* 与 RTL 不符, 导致 IsMissing(<Variant>)
        // 时表项无效, 裸传 Variant 值 → C2440.
        {"vb6_IsMissing",       {"SAFEARRAY*"}},
        // Variant 提取
        {"vb6_VariantToLong",      {"vb6_VARIANT"}},
        {"vb6_VariantToDouble",    {"vb6_VARIANT"}},
        {"vb6_VariantToString",    {"vb6_VARIANT"}},
        {"vb6_VariantToBool",      {"vb6_VARIANT"}},
        {"vb6_VariantToSafeArray1D", {"vb6_VARIANT"}},
        {"vb6_VariantToObjectVal", {"vb6_VARIANT"}},
        // Fix 046: IIf family + Variant-aware conversion functions
        {"vb6_IIfBSTR",         {"int32_t", "BSTR", "BSTR"}},
        {"vb6_IIfLong",         {"int32_t", "int32_t", "int32_t"}},
        {"vb6_IIfDouble",       {"int32_t", "double", "double"}},
        {"vb6_IIfVariant",      {"int32_t", "vb6_VARIANT", "vb6_VARIANT"}},
        {"vb6_CLngV",           {"vb6_VARIANT"}},
        {"vb6_CIntV",           {"vb6_VARIANT"}},
        {"vb6_IntDiv",          {"int32_t", "int32_t"}},
        // Debug
        {"vb6_DebugPrint",      {"BSTR"}},
        {"vb6_DebugWriteLong",  {"int32_t"}},
        // 对象操作
        {"vb6_StrPtr",          {"BSTR"}},   // Fix 084o-7: StrPtr(Variant) → vb6_VariantToString 先行
        // Fix 155: ObjPtr 实参签名是 `vb6_ObjPtr(void* obj)` (vb6rtl_builtin.h:288),
        // 此前登记 "uintptr_t" (那是**返回**类型, 非形参). 运行时提取分支按形参类型
        // 匹配 ("void*" → vb6_VariantToObjectVal), "uintptr_t" 无对应分支 → ObjPtr
        // 收到 vb6_VARIANT (如 ObjPtr(ParentControls.Item(0)) 的 COM 结果) 时不做
        // 提取, 把结构体裸传给 void* 形参 → C2172 "实参不是指针". 改为真实形参类型.
        {"vb6_ObjPtr",          {"void*"}},
        // 账 #305 第四百卅八刀 (S2/路线 B): 接口类型 ObjPtr 改发的 shadow 通道入口, 形参同 void*。
        // 未登记的 ivref 运行期回落成原指针 ⇒ 与 vb6_ObjPtr 等价 (subclassing/旧用途零行为变化)。
        {"vb6_ObjPtrDispatchable", {"void*"}},
        {"vb6_ReleaseObject",   {"void**"}},
        {"vb6_NewObject",       {"const wchar_t*"}},
        {"vb6_CallByName",      {"void*", "BSTR", "int32_t"}},
        // Fix 113: UserControl 宿主内建方法 (vb6rtl_userctl.h) — 裸名书写,
        // cgen 映射为 vb6_UserControl_<Member> (cgen_expr_ident_builtin.inc).
        // 此前不在运行时参数表, 实参为 vb6_ComCall(...) 等 COM Variant 时缺 BSTR
        // 提取 → 传入 GetTextExtentPoint32W/字符串 API 崩溃. 注册 BSTR 形参.
        {"vb6_UserControl_TextWidth",      {"BSTR"}},
        {"vb6_UserControl_TextHeight",     {"BSTR"}},
        {"vb6_Printer_TextWidth",          {"BSTR"}},
        {"vb6_Printer_TextHeight",         {"BSTR"}},
        {"vb6_Printer_Fonts",              {"int32_t"}},
        // 账 #196: 控件那一对（Form / PictureBox 的 .TextWidth/.TextHeight）同一条规矩 ——
        // 第一个实参是句柄(void*)，第二个必须是 BSTR；实参是 Variant 时缺这条就
        // 把 vb6_VARIANT 结构体裸传给 GetTextExtentPoint32W ⇒ 崩（Fix 113 记的那一味）。
        {"vb6_ControlTextWidth",           {"void*", "BSTR"}},
        {"vb6_ControlTextHeight",          {"void*", "BSTR"}},
        {"vb6_UserControl_AsyncRead",      {"BSTR", "int32_t", "BSTR", "int32_t"}},
        {"vb6_UserControl_PropertyChanged", {"BSTR"}},
        {"vb6_UserControl_CancelAsyncRead", {"BSTR"}},
    };
    auto it = table.find(funcName);
    if (it != table.end() && paramIdx < it->second.size()) {
        return it->second[paramIdx];
    }
    return "";
}

// ============================================================
// Fix 092w: Byte 数组赋值右侧改写
// ============================================================
// VB6/twinbasic 允许 Dim ba() As Byte = "..." 或 = StrConv(s, 64/128), 语义为
// 生成含字节内容的动态数组. RTL 的 vb6_StrConv 返回 BSTR, 不能直接赋给
// vb6_SafeArray1D*. 此处在编译期改用返回字节数组的 RTL helper.
std::string CCodeGen::rewriteByteArrayValue(const std::string& value) const {
    if (value.empty() || value == "NULL") return value;

    // StrConv(...) 用于构造字节数组 → 改用 vb6_StrConvToByteArray(...)
    if (value.compare(0, 12, "vb6_StrConv(") == 0) {
        return "vb6_StrConvToByteArray" + value.substr(11);
    }
    // 已经是字节数组/数组表达式 → 原样返回
    if (value.find("vb6_StrConvToByteArray(") != std::string::npos ||
        value.find("vb6_StringToByteArray(") != std::string::npos ||
        value.compare(0, 14, "vb6_SafeArray") == 0 ||
        value.compare(0, 22, "vb6_VariantToByteArray") == 0 ||
        value.compare(0, 25, "vb6_VariantToSafeArray1D") == 0) {
        return value;
    }
    // 字符串/BSTR 表达式 → 复制为字节数组 (原始 UTF-16LE 字节)
    // Fix 140: 补充 Ambient.DisplayName (BSTR) — LabelPlus.ctl UserControl_InitProperties
    // 里 `m_Caption = Ambient.DisplayName` 生成 `me->m_Caption = vb6_Ambient_DisplayName`,
    // 是 BSTR 赋给 Byte() 字段, 需同样改写成字节数组.
    bool isBstrExpr = value.compare(0, 9, "vb6_BSTR_") == 0 ||
                      value.compare(0, 20, "vb6_VariantToString(") == 0 ||
                      value == "vb6_Ambient_DisplayName";
    if (isBstrExpr) {
        return "vb6_StringToByteArray(" + value + ")";
    }
    // Fix 140: ByRef 解引用形态 `(*Param)` — 形参 C 类型为 BSTR* (ByRef String),
    // `(*Param)` 即真实 BSTR. 若内层名字是已知 BSTR 变量则按"字符串→字节数组"
    // 改写. 场景: LabelPlus.ctl `Property Let Caption(ByRef New_Caption As String)`
    // 内 `m_Caption = New_Caption` 生成 `me->m_Caption = (*New_Caption)`, 若不改写
    // 会把 BSTR 当 SafeArray1D* 赋给 Byte() 字段 → caption 读不到, 卡片空白.
    if (value.size() > 4 && value[0] == '(' && value[1] == '*'
        && value[value.size() - 1] == ')') {
        std::string inner = value.substr(2, value.size() - 3);
        if (inner.compare(0, 4, "me->") == 0) inner = inner.substr(4);
        if (inner.find_first_of("( .->") == std::string::npos) {
            std::string lower = inner;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (knownBstrVars_.count(lower)) {
                return "vb6_StringToByteArray(" + value + ")";
            }
        }
        return value;
    }
    // 裸变量名: 若为已知 BSTR 变量则包装
    std::string name = value;
    if (name.compare(0, 4, "me->") == 0) name = name.substr(4);
    if (name.find_first_of("( .") == std::string::npos) {
        std::string lower = name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownBstrVars_.count(lower)) {
            return "vb6_StringToByteArray(" + value + ")";
        }
    }
    return value;
}

// Fix 170: VB6 **整体数组引用** `A()` —— IndexOrCallExpr 无实参, callee 是已知数组变量或
// 模块级数组。判定口径与 cgen_expr_call_prelude.inc 的 isArrayAccess 一致 (先 knownArrays_,
// 再查模块符号表 sym->isArray), 因此 `GetTickCount()` / `Command()` 这类零参调用不会误判。
bool CCodeGen::isWholeArrayRef(const Expr* e) const {
    if (!e) return false;
    // 账 #305 §B218 第一百五十八刀 (新账 #460): **裸名那一形也是整枚数组**。
    // `Dim d() As Long ... d = b` 在 VB6 里是合法的整体赋值 (语料 125 处), 而这一问原先只认
    // `A()` 那对空括号 ⇒ 裸名退化成载体指针直赋: 两个名字共用一枚载体 (别名), 而定长那一形
    // 还要再过一遍窄整型闸 (`pv = vb6_ChkLong(b)`) = 把载体指针截成 int32, x64 上当场 AV。
    // 两条排除各有主人: Variant 槽的 C 类型是 vb6_VARIANT 结构体 (装箱那一站负责),
    // Object 槽是指针但不是载体 ⇒ 都不许按载体处置。
    if (e->kind == ASTNodeKind::IdentifierExpr) {
        auto& bare = static_cast<const IdentifierExpr&>(*e);
        std::string bareLower = Symbol::toLower(bare.name);
        if (knownVariantVars_.count(bareLower) || knownObjectVars_.count(bareLower))
            return false;
        // 账 #305 第二百四十九刀: 名册是按**名字**收集的、且跨过程不清空 ⇒ 同一模块里
        //   另一过程的同名数组会把**本过程这一枚标量**也答成数组。整枚数组那一形问的是
        //   「这一枚槽的 C 是不是一枚载体指针」, 所以「本过程这一枚声明成什么」排在名册之前。
        //   实测 ComCtlsDemo Builds/ToolBar/ToolBar.ctl —— 同一文件里两处同名:
        //     1058 UserControl_WriteProperties 内 `Dim Count(0 To 1) As Long`   (定长数组)
        //     1185 UserControl_Resize         内 `Dim dwStyle As Long, Count As Long`  (标量)
        //   ⇒ 1195 `Count = CLng(SendMessage(ToolBarHandle, TB_BUTTONCOUNT, 0, ByVal 0&))`
        //   发成 `Count = vb6_ArrayAssign1D(NULL, vb6_CLng(...))` —— 一枚 int32_t 收一枚
        //   载体指针, 而第二实参是**按钮数那个整数** ⇒ RTL 里按 SafeArray1D* 解它
        //   = `av read target=0x9` 当场崩 (栈: TbrButtons_Add → FButtonsAdd →
        //   UserControl_Resize → vb6_ArrayAssign1D, 主窗体创建途中, 窗口根本没出来)。
        //   只否决「本过程明确声明它是非数组」这一种, 不新增第三种答案: 名册那条路一字不变
        //   (模块级数组 / 形参数组 / 没走 Dim 的循环变量都还从 knownArrays_ 那一问走)。
        if (procNonArrayLocalVars_.count(bareLower)) return false;
        // b907: 类字段同名遮蔽 —— 同一模块另一过程里的 `Dim lGroup(255) As Long`
        // 会把 knownArrays_["lgroup"] 留成脏条目；当前属性过程 `lGroup = Group`
        // 的 lGroup 实为 Private lGroup As Byte 类字段 ⇒ 误发 vb6_ArrayAssign1D(NULL,
        // (*Group))，把 Byte* 当 SafeArray* 解引用崩在 target=0x3。字段档问 classFieldKind
        // / resolveMemberArrayDecl 唯一主人，排在按名册 knownArrays_ 之前。
        if (!moduleName_.empty()) {
            MemberArrayDecl madB907;
            if (resolveMemberArrayDecl(std::string(), moduleName_, bare.name, madB907))
                return true;
            if (classFieldKind(moduleName_, bare.name) != Vb6Type::Unknown)
                return false;
        }
        if (knownArrays_.count(bareLower)) return true;
        Symbol* bsym = symTab_.lookupModule(bare.name);
        return bsym && bsym->kind == SymbolKind::Variable && bsym->isArray;
    }
    // UDT 动态数组成员 (`m_Items(Index).ImgArr`): 语义层把数组标志记在
    // `mi.isArrayDynamic`/`mi.arraySize` 上, `mi.type` 只是元素档 —— 这里必须走
    // inferUdtFieldVb6Type 的 outIsArray, 否则整枚赋值退化成标量路径:
    //   `m_Items(Index).ImgArr = SrcImg` (SrcImg As Variant 里是 Byte())
    //   ⇒ 发 `vb6_VariantToLong(...)` = 0 ⇒ ImgArr 空 ⇒ LoadImageFromArray 早退
    //   ⇒ 用户控件所有图标都画不出来 (ucSegmentedControl 实测)。
    if (e->kind == ASTNodeKind::MemberAccessExpr || e->kind == ASTNodeKind::WithMemberExpr) {
        bool isArr = false;
        inferUdtFieldVb6Type(e, &isArr);
        return isArr;
    }
    if (e->kind != ASTNodeKind::IndexOrCallExpr) return false;
    auto& n = static_cast<const IndexOrCallExpr&>(*e);
    if (!n.positional.empty() || !n.named.empty()) return false;
    if (!n.callee) return false;
    if (n.callee->kind == ASTNodeKind::IdentifierExpr) {
        auto& id = static_cast<const IdentifierExpr&>(*n.callee);
        if (knownArrays_.count(Symbol::toLower(id.name))) return true;
        Symbol* sym = symTab_.lookupModule(id.name);
        return sym && sym->kind == SymbolKind::Variable && sym->isArray;
    }
    // Fix 178: `.Cols() = VBFlexGridDefaultCols.Cols()` —— UDT/With 的动态数组成员
    // 用空括号整体赋值。原先只认裸数组变量, 这类目标退化成载体指针直赋 → 别名。
    return isDynamicArrayMemberCallee(n.callee.get(), nullptr);
}

// 账 #305 §B161/§B159 (第五十刀): 数组载体实参这一问的唯一主人 (声明处记着四个排除项)。
// 刻意**不看** inferExprType: 它对模块级数组答的是**元素**档 (Long/Byte/String), 那两个消费者要的
// 恰恰是「别按元素档处置」—— 第四十九刀的实读数 (3/"Long"、17/"Byte"、8/"String") 就是照着它抄的结果。
bool CCodeGen::isArrayCarrierArgName(const std::string& lowerName,
                                     const std::string& cExpr) const {
    if (knownArrays_.count(lowerName) == 0) return false;
    if (knownObjectVars_.count(lowerName)) return false;
    if (knownVariantVars_.count(lowerName)) return false;
    if (arrayClassElemTypes_.count(lowerName)) return false;
    if (isVariantSlot(cExpr, nullptr)) return false;  // P1.3: ast 不可得 (cExpr 为形参)
    return true;
}

// 账 #305 §B161 (PD 冒烟刀): 「这枚实参是不是**本类字段数组**」—— `me-><字段>` 且声明档是
// 动态数组。为什么不能交给 isArrayCarrierArgName: 类成员的结构体字段由
// cgen_base_generate_c_open.inc 直接从 structFieldDecls 发，**不经过** visit(VariableDecl)
// 那段注册，所以 knownArrays_ 里根本没有它。实测 pdDIB.m_SuspensionBuffer (Private …() As Byte)
// 作 `VBHacks.IsArrayInitialized(m_SuspensionBuffer)` 的实参时判据落空，于是装箱被按标量发成
// `(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(me->m_SuspensionBuffer)})` —— x86 上 parray 槽
// = 被截断的字段指针，字段为 NULL 时就是 0 ⇒ 被调方 GetMem4(0) 直接 AV (PhotoDemon 启动崩)。
// 元素档问 resolveMemberArrayDecl (与分配侧 / 访问侧 / ReDim 同一枚出口)，不另答一份。
bool CCodeGen::classFieldArrayArgElem(const std::string& cExpr, Vb6Type* elemOut) const {
    static const char kMePrefix[] = "me->";
    const size_t kMeLen = sizeof(kMePrefix) - 1;
    if (cExpr.size() <= kMeLen || cExpr.compare(0, kMeLen, kMePrefix) != 0) return false;
    const std::string mem = cExpr.substr(kMeLen);
    if (mem.empty()) return false;
    for (size_t i = 0; i < mem.size(); ++i) {
        const unsigned char ch = (unsigned char)mem[i];
        if (!(std::isalnum(ch) || ch == '_')) return false;   // 只要裸字段名，成员链不接
    }
    MemberArrayDecl mad;
    if (!resolveMemberArrayDecl(std::string(), moduleName_, mem, mad)) return false;
    if (elemOut) *elemOut = mad.elemType;
    return true;
}

// 账 #305 §B164 (第二百五十三刀): 「这一枚实参文本是不是『形参那一档的确切元素左值』」收成一处。
// `VB6_SA_AT(<T>, arr, i)` / `VB6_SA_ND_AT2(<T>, arr, i, j)` 展开就是 `(*(T*)元素指针)` ——
// 元素**自己**是可寻址左值, 该把那一格的地址交出去。在这一问存在之前, 本仓只认「元素后面还挂
// 字段」那一形 (Fix 113f), 裸元素于是落进复合字面量: 递出去的是元素**当前值的副本指针**, 而被调方
// 按 ByRef 退旧 (`vb6_BSTR_Assign(&(*p), …)` = 先 free 旧值再存新) 退掉的就是数组元素自己那一枚
// ⇒ 写回落进没人看的临时量 (VB6 该填进 `StrArr(r,c)`) + 元素指针原地被 free ⇒ 下次读它
// use-after-free、下次写它双放 = 堆损坏同形。实测靶工程 VBFlexGrid.ctl 那一族 BSTR 档 48 处、
// int32_t 档 2 处 (五份整工程产物数出来的)。
// 只许在「元素档逐字等于形参那一档」时答是 —— 否则 & 出来是一枚错型指针。挂字段那一形归 Fix 113f。
std::string CCodeGen::byRefElementAddressExpr(const std::string& argText,
                                              const std::string& formalCType) const {
    if (argText.empty() || formalCType.empty()) return std::string();
    // 唯一一处「答是」形状: 取址 + 原样文本 (不许改写内层)。
    auto takeElementAddress = [&]() -> std::string { return "&(" + argText + ")"; };
    static const char* const kElemMacros[] = {
        "VB6_SA_AT(", "VB6_SA_ND_AT2(", "VB6_SA_ND_AT3(", "VB6_SA_ND_AT4("
    };
    const size_t nMacros = sizeof(kElemMacros) / sizeof(kElemMacros[0]);
    for (size_t m = 0; m < nMacros; ++m) {
        const std::string head(kElemMacros[m]);
        if (argText.compare(0, head.size(), head) != 0) continue;
        // 元素档 = 宏头之后到第一个**顶层**逗号; 右括号必须正好收在整枚文本末尾。
        int depth = 1;                       // head 末尾那枚 '(' 已经吃进去
        size_t comma = std::string::npos;
        size_t close = std::string::npos;
        for (size_t i = head.size(); i < argText.size(); ++i) {
            const char ch = argText[i];
            if (ch == '(') {
                ++depth;
            } else if (ch == ')') {
                --depth;
                if (depth == 0) { close = i; break; }
            } else if (ch == ',' && depth == 1 && comma == std::string::npos) {
                comma = i;
            }
        }
        if (comma == std::string::npos || close == std::string::npos) return std::string();
        if (close + 1 != argText.size()) return std::string();
        std::string elem = argText.substr(head.size(), comma - head.size());
        const size_t b = elem.find_first_not_of(" \t");
        const size_t e = elem.find_last_not_of(" \t");
        if (b == std::string::npos) return std::string();
        elem = elem.substr(b, e - b + 1);
        if (elem != formalCType) return std::string();
        return takeElementAddress();
    }
    // UDT 定长数组成员元素 (例如 BITMAPINFO.bmiPalette(0) 生成成
    // `stripBMP.bmiPalette[0]`): 它是真实可寻址左值, 必须把地址交给 ByRef
    // 形参, 不能像普通右值那样复制到临时量。此前落进调用点的 16 字节 pad,
    // SetDIBColorTable(..., stripBMP.bmiPalette(0)) 只把元素**值**拷进栈临时,
    // Windows 随后读到栈外垃圾调色板, 后续帧的 stdPicture 渲染索引被破坏。
    // 这里只认「标识符/成员链 + 单个下标」的纯 C 左值形, 避开带宏/调用的文本。
    {
        size_t s = argText.find_first_not_of(" \t\r\n");
        size_t e = argText.find_last_not_of(" \t\r\n");
        if (s != std::string::npos && e != std::string::npos && argText[e] == ']') {
            std::string t = argText.substr(s, e - s + 1);
            int depth = 0;
            size_t lb = std::string::npos;
            for (size_t i = t.size(); i-- > 0;) {
                const char ch = t[i];
                if (ch == ']') ++depth;
                else if (ch == '[') {
                    --depth;
                    if (depth == 0) { lb = i; break; }
                }
            }
            if (lb != std::string::npos && lb > 0 && lb + 1 < t.size() - 1) {
                bool ok = true;
                bool needIdent = true;
                for (size_t i = 0; i < lb && ok; ++i) {
                    const unsigned char c = (unsigned char)t[i];
                    if (needIdent) {
                        if (!(std::isalpha(c) || c == '_')) { ok = false; break; }
                        needIdent = false;
                    } else if (std::isalnum(c) || c == '_') {
                        // continue identifier
                    } else if (c == '.') {
                        needIdent = true;
                    } else if (c == '-' && i + 1 < lb && t[i + 1] == '>') {
                        needIdent = true;
                        ++i;
                    } else {
                        ok = false;
                    }
                }
                if (ok && !needIdent) return takeElementAddress();
            }
        }
    }
    return std::string();
}

// Fix 178: callee 是「UDT 的动态数组成员」(`.Cols` / `Default.Cols`) 时返回 true,
// 并按需带出元素 UDT 的 C 类型 (元素是标量类型时保持原值)。
bool CCodeGen::isDynamicArrayMemberCallee(const Expr* callee, std::string* elemUdt) const {
    if (!callee) return false;
    std::string parentUdt, memName;
    if (callee->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma = static_cast<const MemberAccessExpr&>(*callee);
        if (!ma.object) return false;
        parentUdt = inferUdtTypeOfExpr(*ma.object);
        memName = ma.memberName;
    } else if (callee->kind == ASTNodeKind::WithMemberExpr) {
        if (withObjectInfoStack_.empty() || withObjectVars_.empty()) return false;
        if (withObjectInfoStack_.back().kind != WithObjKind::Unknown) return false;
        auto it = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
        if (it == knownUdtVars_.end()) return false;
        parentUdt = it->second;
        memName = static_cast<const WithMemberExpr&>(*callee).memberName;
    } else {
        return false;
    }
    const std::string prefix = "vb6_type_";
    if (parentUdt.size() <= prefix.size()
        || parentUdt.compare(0, prefix.size(), prefix) != 0) return false;
    Symbol* sym = symTab_.lookupModule(parentUdt.substr(prefix.size()));
    if (!sym || sym->kind != SymbolKind::UserDefinedType) return false;
    std::string memLower = Symbol::toLower(memName);
    for (const auto& mi : sym->udtMembers) {
        if (Symbol::toLower(mi.name) != memLower) continue;
        if (!mi.isArrayDynamic) return false;
        if (elemUdt && mi.type == Vb6Type::UserDefinedType && !mi.typeRefName.empty())
            *elemUdt = "vb6_type_" + cIdent(mi.typeRefName);
        return true;
    }
    return false;
}

// Fix 170: 整体数组赋值 `A() = expr` 的右侧收口。
// 只放行**必然新建载体**的 helper (vb6_StringToByteArray / StrConvToByteArray /
// Array(...) 物化 / Split / Filter / COM ByteArray 解封)；其余形态一律走
// vb6_ArrayAssign1D 深拷贝：
//   · 裸数组变量 `A() = B()` —— 直接赋是两个名字别名同一载体;
//   · vb6_VariantToByteArray / vb6_VariantToSafeArray1D —— Variant 持数组时**返回
//     v.parray 本身** (见 vb6rtl_compat.c:187)，不拷贝就是与那个 Variant 共用载体。
std::string CCodeGen::wrapWholeArrayAssign(const std::string& target,
                                           const std::string& rhs,
                                           const Expr* targetNode) const {
    static const std::vector<std::string> freshCarrier = {
        "vb6_StringToByteArray(", "vb6_StrConvToByteArray(",
        "vb6_ArrayCreate(", "vb6_ArrayAssign1D(", "vb6_SafeArrayCreate1D(",
        "vb6_ComCallByteArray(",
        "vb6_VariantArray(", "vb6_Split(", "vb6_Filter(",
    };
    // 跳过空白与左括号/解引用 (`(*Arr)` 形态的 ByRef 参数取的是载体本身)
    size_t s = rhs.find_first_not_of(" \t\r\n(*");
    if (s != std::string::npos) {
        for (const auto& p : freshCarrier)
            if (rhs.compare(s, p.size(), p) == 0) return rhs;
    }
    // Fix 178: 元素是含所有权成员的 UDT 时, 载体克隆还要逐元素深拷贝, 否则两侧元素
    // 共享同一 BSTR / 子数组 (VBFlexGridCells.Rows(i).Cols 的别名就是这么来的)。
    std::string elemUdt;
    // 第404格: `dst() = <晚绑定调用>` —— 右侧是堆上 VARIANT* (`vb6_ComCall` 一族原型都是
    // void*), 直接交给 vb6_ArrayAssign1D 会把 VARIANT 头当描述符读 (实测 UBound 答
    // 1162694472)。改走唯一出口: 先吃成槽、数组档再深拷贝、最后清槽。
    // 名单**不在这里抄第二份** —— 问 cExprIsBareComResult 那位主人 (condition_truth_
    // authority 的 R3 钉死这一点)。
    {
        size_t cs = rhs.find_first_not_of(" \t\r\n");
        if (cs != std::string::npos && cExprIsBareComResult(rhs.substr(cs))) {
            return "vb6_ArrayAssignFromComResult(" + target + ", " + rhs + ")";
        }
    }
    if (targetNode && targetNode->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& n = static_cast<const IndexOrCallExpr&>(*targetNode);
        if (n.callee) {
            if (n.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<const IdentifierExpr&>(*n.callee);
                auto it = arrayUdtElemTypes_.find(Symbol::toLower(id.name));
                if (it != arrayUdtElemTypes_.end()) elemUdt = it->second;
            } else {
                isDynamicArrayMemberCallee(n.callee.get(), &elemUdt);
            }
        }
    }
    // 第一百五十八刀 (新账 #460): 裸名那一形 (`d = b`) 从前 dst 恒传 NULL = 只克隆新载体、
    // 不碰旧的那一枚。第一百五十九刀把**甲档**接上退旧, 门就用第一百五十六刀出口那两道闸:
    //   甲 声明在出口那一刻还在场的那一档局部数组 (第一百六十四刀: 从前只有体顶层那条 Dim,
    //      现在嵌在块里那几档的声明住在序言, 也算在场。动态 / 定长两档, 两档的描述符都是堆上的 —— 定长那档
    //      发 `vb6_SafeArrayCreate1D`) 且预扫说它没被整体用掉 ⇒ 这一格的旧载体唯一主人就是本站
    //      ⇒ dst 交实参, RTL 里那句 `if (dst && !sameCarrier) vb6_SafeArrayDestroy1D(dst)` 才真活着。
    //      不放行的实测代价 (页尺 .build/k2086_dst.bas, 两台): 「先 ReDim 再整体赋值」每调用净漏
    //      一枚 (x64 346 / x86 323 字节), 「同一枚连赋两次」同样漏 (102 / 88)。
    //   乙 模块级数组与工程类字段: 别的过程 / 别的实例也经这枚全局指针或同一枚字段看它 ⇒ 恒 NULL。
    //      这一档在真语料里是主量 (9400 份 = 字段动态 700 + 模块级动态 253), 不是纸面缺口。
    //   丙 `Static d()` 那一形: 出口收尾本来就不认它 (`cgen_localdecl.cpp` 那几道 `!var.isStatic`),
    //      所以这一格的旧载体只有本站这发能放 —— 交实参 = 比今天少漏一枚, 不会双放。
    //      (顺带记下: `Static` 那一形今天压根没发成 C 的 `static` 存储 ⇒ 静态局部数组**不跨调用存活**,
    //       另一条账, 本刀不动。)
    // `d = d` 那一形由 RTL 的 sameCarrier 那一支兜住 (克隆但不销毁手里这枚) ⇒ 最坏是漏一次, 不是拆活物。
    //
    // 只许管新认下来的裸名那一形。`A() = B()` (Fix 170 那一形) 照旧发 dst=A = 退旧, 一个字没动:
    //   那一形的左值本来就是它自己那枚描述符的唯一主人, 把 NULL 套上去 = 静默撤掉 Fix 170 的
    //   回收 (形状门的行照过, 因为哈希仍然变)。
    std::string dstArg = target;
    if (targetNode && targetNode->kind == ASTNodeKind::IdentifierExpr) {
        auto& tgt = static_cast<const IdentifierExpr&>(*targetNode);
        std::string lower = Symbol::toLower(tgt.name);
        dstArg = (exitVisibleArrayCarriers_.count(lower) && escapedLocalArrays_.count(lower) == 0)
                     ? target : "NULL";
    }
    if (!elemUdt.empty() && elemUdt.compare(0, 9, "vb6_type_") == 0
        && udtHasOwnedMembers(elemUdt)) {
        requestUdtCopy(elemUdt, true);
        return "vb6_ArrayAssign1D_Cb(" + dstArg + ", " + rhs + ", vb6_udtcpy_"
             + elemUdt.substr(9) + "_v)";
    }
    return "vb6_ArrayAssign1D(" + dstArg + ", " + rhs + ")";
}

// ============================================================
// ai/009 §5.10 (P3) 溢出检查
// ============================================================
// 判"右值类型是否可能越出目标范围"。用**比特宽**比, 而不是逐类型列白名单:
// 目标宽度以外的整型、以及一切浮点 (Single/Double/Currency/Date), 都能越界;
// 目标宽度以内的 (含 Boolean —— 值域只有 -1/0), 永远不可能, 套检查纯属噪声。
// Unknown/Variant 一律按"可能越界"算 —— 宁可多查, 不可漏查, 因为漏查就是静默错编。
// 账 #230 §B138b: ptrBits = 目标架构的指针位宽 (x86 → 32, x64 → 64)。
//   **LongPtr 与 VBA 里一样是跟平台走的**: x86 下就是 32 位, x64 下才是 64 位。
//   改前这里把它和 Long/Single 一起写死在 32 位档 —— 与紧邻那句注释
//   ("LongLong/LongPtr 是 64 位整数") 自相矛盾; 后果是 x64 上把 LongPtr 存进
//   Byte/Integer/Long 时, srcBits(32) <= tgtBits(32) ⇒ "装得下" ⇒ **不套检查**,
//   静默截掉高 32 位 (正是 VarPtr/StrPtr/ObjPtr 那三枚交地址的典型下场)。
//   **LongLong 则始终 64 位**, 与平台无关 (C 侧固定 int64_t), 故不进这一档。
static int cgenIntBits(Vb6Type t, int ptrBits) {
    switch (t) {
    case Vb6Type::Byte: case Vb6Type::Boolean: return 8;
    case Vb6Type::Integer: return 16;
    case Vb6Type::Long: case Vb6Type::ULong:
    case Vb6Type::Single: return 32;
    case Vb6Type::LongPtr: return ptrBits;
    // Currency/Date 在 C 侧是 double, LongLong 恒 64 位整数, 都可能越界
    case Vb6Type::Double: case Vb6Type::Currency: case Vb6Type::Date:
    case Vb6Type::LongLong: return 64;
    // C3 扩展 (ai/032): 新整型按实际位宽入档。注意 SByte 与 Byte 同为 8 位 ——
    // 这里问的是"值可能越出目标范围吗", 只看宽度, 不看符号。
    case Vb6Type::SByte: return 8;
    case Vb6Type::UInteger: return 16;
    case Vb6Type::ULongLong: return 64;
    default: return 0;   // Unknown / Variant / String / Object ... 由调用点决定
    }
}

// 账 #261 (§B77②): 「这枚左值是哪档窄整型」只在这里回答一次。
// 三条口径:
//   1) 答案只许是 Byte / Integer / Long 三档之一。认不出 (Array 旗标 / UDT 整体 /
//      String / Object / Variant / 推不出) 一律答 Unknown, 调用方原样发 —— 与改前同形。
//      猜错会把合法赋值判成越界 (那比不检查更糟), 所以宁可答 Unknown。
//   2) 数组元素按**声明的元素类型**答 (arrayElemTypes_ 那张表由六条声明路填),
//      不是按索引表达式。
//   3) UDT 字段问 inferUdtFieldVb6Type —— 那是字段声明类型的既有唯一出口; 它带着
//      Array 旗标 (整型数组成员) 时在这里退回 Unknown, 绝不套标量检查 (rev36 那枚
//      run-time error 6 就是这么来的: 指针被当 Byte 值送进 vb6_ChkByte)。
Vb6Type CCodeGen::narrowTargetTypeOf(Expr* target) const {
    if (!target) return Vb6Type::Unknown;

    if (target->kind == ASTNodeKind::MemberAccessExpr ||
        target->kind == ASTNodeKind::WithMemberExpr) {
        // ⚠ 数组成员不是标量槽。`Data() As Byte` 这类字段的 mi.type 存的是**元素**档
        //   (数组性在 mi.isArrayDynamic / mi.arraySize 上), 所以光看档位认不出它 ——
        //   实测把 `With x : .Data = baData` 包成 `vb6_ChkByte(数组描述符指针)`，
        //   VbQRCodegen 的 Project1 从此启动期 Unhandled VB6 Error #6 (BASE 同一份源不报)。
        //   与 rev36 那枚雷同一形状, 只是换了一条入口。
        bool fldIsArray = false;
        Vb6Type ft = inferUdtFieldVb6Type(target, &fldIsArray);
        if (fldIsArray) return Vb6Type::Unknown;
        if (ft == Vb6Type::Byte || ft == Vb6Type::Integer || ft == Vb6Type::Long) return ft;
        // 账 #305 §B184 (第七十五刀): 上面那一问只认 `SymbolKind::UserDefinedType`
        // (cgen_util_classtype.cpp:448-497), **类实例**的字段一条都不答 ⇒ 这一族的直接
        // 存值从来没问过范围。探针 `.build/k75b_probe` 在 BASE 上实测四种接收者拼法全落
        // 在同一条裸存站: `me->ci  /* class var .ci field */ = 40000;` / `h->ci … = t;` /
        // `_vb6_with_0->ci = 40000;` / `(*h)->ci … = 40000;` ⇒ 40000 静默存成 -25536,
        // 而真 VB6 交 error 6 且保住上一个合法值 (§B183 那一条腿只管**裸名**, 这四种拼法
        // 走的是本分支, 所以那张按名表帮不上)。
        // 这里补问 §B169 收成一处的那张工程级类字段表 —— 与 §B170 修**读**路同一枚问句、
        // 同一枚否决 (`resolveClassMemberCall` 非空 = 这名字是方法/属性, 不许被字段答案
        // 抢走: 类里 `Private m_ci` + `Property Let Ci()` 那种同族拼法正是它挡的)。
        // 宿主名: 点号那一路交 `inferClassTypeOfExpr` (它已认 `Me` = 当前类模块,
        // cgen_util_classtype.cpp:211-213); With 那一路的宿主类名在元信息栈里
        // (winfo.className, Fix 011r-1, 只有类实例那一档非空 ⇒ 控件/COM/UDT 一档答案不动)。
        // ⚠ 窗体模块的 `Me.<字段>` 仍交空 (inferClassTypeOfExpr 的 MeExpr 一支只认
        //   isClassModule_) —— 与 §B170 同一口径, 记在案不并批。
        {
            std::string cls184;
            std::string mem184;
            if (target->kind == ASTNodeKind::MemberAccessExpr) {
                auto& ma184 = static_cast<const MemberAccessExpr&>(*target);
                if (ma184.object) cls184 = inferClassTypeOfExpr(*ma184.object);
                mem184 = ma184.memberName;
            } else if (!withObjectInfoStack_.empty()) {
                cls184 = withObjectInfoStack_.back().className;
                mem184 = static_cast<const WithMemberExpr&>(*target).memberName;
            }
            if (!cls184.empty() && !mem184.empty()
                && resolveClassMemberCall(cls184, mem184).empty()) {
                const Vb6Type ct184 = classFieldKind(cls184, mem184);
                if (ct184 == Vb6Type::Byte || ct184 == Vb6Type::Integer
                    || ct184 == Vb6Type::Long) return ct184;
            }
        }
        return Vb6Type::Unknown;
    }

    if (target->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& ioc = static_cast<IndexOrCallExpr&>(*target);
        if (!ioc.callee) return Vb6Type::Unknown;
        // ⚠ **空下标 = 整体数组赋值** (Fix 170 那一形: `dst() = src()` / `bb() = s`)。
        //   它发成的 C 是 `dst = vb6_ArrayAssign1D(dst, src)` —— 右边是**数组描述符指针**，
        //   不是元素值。实测把它按元素档套上检查 ⇒ `vb6_ChkByte(vb6_StringToByteArray(s))`
        //   ⇒ 指针送进标量闸 ⇒ run-time error 6 (test_array.bas 改后 EXIT=0x00000006,
        //   wa-clone/wa-ub/wa-str/wa-rt 四行整片不打印)。与 rev36 那条同一个雷, 只是
        //   换了一条入口, 所以这一档先问"有没有下标"再问元素类型。
        if (ioc.positional.empty()) return Vb6Type::Unknown;
        if (ioc.callee->kind == ASTNodeKind::MemberAccessExpr ||
            ioc.callee->kind == ASTNodeKind::WithMemberExpr) {
            // 账 #262 之后才敢接这一形: 成员数组的**元素**槽 (`p.Pixels(0)` / `m.M(0, 1)`)。
            // 以前它的左值本身就是错的 —— 多维被折成一维, 三个下标写进同一格, 再套一层
            // 取整只会把两格缺陷搅成一格读数。现在那几格是确定的了。
            // 必须问出**数组性**: 认不出是数组就答 Unknown (不是数组的带括号左值各有各的
            // 解析链, 猜一档会把合法赋值判成越界)。
            bool fldIsArray = false;
            Vb6Type et = inferUdtFieldVb6Type(ioc.callee.get(), &fldIsArray);
            if (!fldIsArray) return Vb6Type::Unknown;
            if (et == Vb6Type::Byte || et == Vb6Type::Integer || et == Vb6Type::Long) return et;
            return Vb6Type::Unknown;
        }
        // 裸标识符 = 本模块数组的元素。
        if (ioc.callee->kind != ASTNodeKind::IdentifierExpr) return Vb6Type::Unknown;
        auto& cid = static_cast<IdentifierExpr&>(*ioc.callee);
        std::string cLower = cid.name;
        std::transform(cLower.begin(), cLower.end(), cLower.begin(), ::tolower);
        auto it = arrayElemTypes_.find(cLower);
        if (it == arrayElemTypes_.end()) return Vb6Type::Unknown;
        Vb6Type et = it->second;
        if (et == Vb6Type::Byte || et == Vb6Type::Integer || et == Vb6Type::Long) return et;
        return Vb6Type::Unknown;
    }

    if (target->kind != ASTNodeKind::IdentifierExpr) return Vb6Type::Unknown;

    // 这里**故意不复用** inferExprType 来定目标类型: 它把 Integer 答成 Long、
    // 把 Byte 答成 Variant/Unknown, 那是几十个消费点共同依赖的既有口径, 动它
    // 等于给 Debug.Print / Variant 装箱等一整条链换答案。这里只为溢出检查
    // 单独查一遍精确的窄整型, 顺带靠这个局部性把影响面关在收窄赋值里。
    auto& id = static_cast<IdentifierExpr&>(*target);
    std::string lower = id.name;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);

    // 账 #305 §B218 第一百五十八刀 (新账 #460): 裸名那一形现在也算整体数组左值
    // (`isWholeArrayRef` 那一位主人), 而载体指针不是标量槽 —— 套上窄整型闸就是把指针
    // 截成 int32 (`mFix = vb6_ChkLong(b)`: x64 当场 AV, x86 静默别名)。下面那三张
    // Byte/Integer/Long 表对数组名也可能命中 (模块级数组登记在 knownLongVars_ 里),
    // 所以这一问必须排在它们之前。
    if (isWholeArrayRef(target)) return Vb6Type::Unknown;

    // Fix <vbeclipse> rev36: **Byte 数组成员**不是标量, 绝不套窄整型溢出检查。
    //
    // 症状 (Charts 2020 实测, LabelPlus.ctl `Dim m_Caption() As Byte` +
    // `Property Let Caption`): 生成
    //   me->m_Caption = vb6_ChkByte(vb6_StringToByteArray((*New_Caption)));
    // vb6_StringToByteArray 返回 `vb6_SafeArray1D*` (头文件 vb6rtl_builtin.h:362),
    // x86 下这个指针被当 Byte 值送进 vb6_ChkByte ⇒ 必然落在 0~255 之外 ⇒
    // run-time error 6 "Overflow", 启动即弹框 (实测 exit=0x00000006)。
    // ⚠ 右侧**转换本身是对的** (Fix 140 已把 BSTR → vb6_StringToByteArray 改写对),
    //   错的只是外面多套的那层标量检查 —— 对照 getter 是 `vb6_ByteArrayToString(me->m_Caption)`,
    //   没有检查。所以这里必须**只**去掉检查, 不要动右值改写。
    //
    // 为什么在这里拦: 下面所有分支都只认**标量**类型表 (knownByteVars_ 等装的
    // 是 `As Byte` 标量), 数组成员一个都不在 ⇒ 落到 `inferExprType` 兜底,
    // 而它按元素类型答 Byte ⇒ 被当标量。`knownByteArrayVars_` /
    // `classByteArrayMembers_` 正是为"这是字节数组"准备的登记表(Fix 140 起),
    // 全代码库十几处消费点都在查它, **唯独这里漏了** —— 那才是本条的真根因。
    // `classByteArrayMembers_` 要一并查: 类字段在过程入口从 knownByteArrayVars_
    // copy 回, 但那是 copy 不是同一容器, 且保守起见两张都查。
    //
    // 判据用 `lower` 全名(含 m_ 前缀)。属性形参(如 New_Caption)不在这两张表里,
    // 不受影响 —— 只有**被赋值的左值**进这条路径。
    //
    // ⚠ `id.name` 的形态要归一: 成员赋值的目标在这里既可能带 `me->` 前缀也可能不带,
    //   而 classByteArrayMembers_ 登记的是 `m_X` / `X` 两种**裸名**(见
    //   cgen_base_generate_state_scan.inc:53-54 的 mLower/oLower)。三处都试一遍,
    //   否则带前缀的那条(实测就是它)永远命不中 —— 漏这一步会让本修复看起来"没生效"。
    if (knownByteArrayVars_.count(lower) || classByteArrayMembers_.count(lower))
        return Vb6Type::Unknown;
    {
        std::string bare = lower;
        if (bare.compare(0, 4, "me->") == 0) bare = bare.substr(4);
        else if (bare.size() > 4 && bare[0] == '(' && bare[1] == '*'
                 && bare.back() == ')') bare = bare.substr(2, bare.size() - 3);
        if (bare != lower
            && (knownByteArrayVars_.count(bare) || classByteArrayMembers_.count(bare)))
            return Vb6Type::Unknown;
    }

    if (knownByteVars_.count(lower))        return Vb6Type::Byte;
    if (knownIntVars_.count(lower))         return Vb6Type::Integer;
    if (knownBoolVars_.count(lower))        return Vb6Type::Unknown;  // 值域只有 -1/0
    if (knownLongVars_.count(lower))        return Vb6Type::Long;
    return inferExprType(*target);
}

// 账 #305 §B184 (第七十五刀): 窄整型那一族的**范围闸**只有这一张表。
// 之前它抄在两处 —— 这里 (narrowCheckAssign 的 switch) 与 COM 字段写回路那一条按 VB 档
// 排的链; 而**第二处根本不知道有这张表**, 它发的是裸 C cast:
//   me->ci = (int16_t)value.lVal;   // 40000 静默存成 -25536, 真 VB6 交 error 6
// 两位主人问的不是同一件事, 所以表只管闸名与位宽, 不管"套不套":
//   ① 赋值路还比较**源**宽 (同宽的源套上去是恒真噪声), 所以取 bits;
//   ② 写回路收到的值恒是 Variant 的 lVal (int32), 只要目标比它窄就会被截 ⇒ 一律套。
// Long 那一档留着闸是给①的 (`l = 某 LongPtr` 在 x64 是 64 位源), ②不用它。
const char* CCodeGen::narrowCheckFnForVbType(Vb6Type t, int* bits) const {
    switch (t) {
    case Vb6Type::Byte:    if (bits) *bits = 8;  return "vb6_ChkByte";
    case Vb6Type::Integer: if (bits) *bits = 16; return "vb6_ChkInt";
    case Vb6Type::Long:    if (bits) *bits = 32; return "vb6_ChkLong";
    default:               if (bits) *bits = 0;  return nullptr;
    }
}

std::string CCodeGen::currencyAssignWrap(Expr* target, const std::string& cValue,
                                          const Expr* rhs) const {
    if (!target || cValue.empty()) return cValue;
    bool curTarget158 = (inferExprType(*target) == Vb6Type::Currency);
    /* 账 #305 §11.158 (第一百七十五刀): Currency 是**定点 4 位** (VT_CY = 值×10000)。
     * C3 用 double 承载, 赋值站以前直接存原值 ⇒ `c = 10.123456` 打 10.123456,
     * VB6 存 10.1235 (探针 .temp/k174/p1 的 P5)。折数只问 RTL 那一位主人 vb6_CCur
     * (它也是 CCur() 的出口: round(v*10000)/10000) —— 两处口径必须同一份, 不手写 round。
     * 两个站 (Assignment / Let) 共用这一枚: 它们在 AST 上是两条语句。
     * 在册: 表达式**中间**的 Currency 运算仍按 double 走 (VB6 每步都圈), 本刀只圈赋值站。 */
    if (inferExprType(*target) == Vb6Type::Currency)
        return "vb6_CCur(" + cValue + ")";
    /* 裸名那一形在这里也问一遍按名表（它仍是裸名的权威，与装箱站共用）。
     * 注: §11.158 时 Currency 变量的 inferExprType 还答 Double（与 Date 同族、C 层同为
     * double），§11.162 起它先于 knownDoubleVars_ 答 Currency —— 两条口径不冲突，表仍是一份。
     * ⚠ 不查 symTab_: locals 在那里查不到 (探针实测 lookup/lookupLocal 均回 null)。
     * 成员/属性/UDT 字段不走这条: 上面 inferExprType 那一问已答 (§11.153 同一枚证据)。 */
    if (target->kind == ASTNodeKind::IdentifierExpr) {
        std::string lower = static_cast<IdentifierExpr&>(*target).name;
        if (lower.compare(0, 4, "me->") == 0) lower = lower.substr(4);
        else if (lower.size() > 4 && lower[0] == '(' && lower[1] == '*'
                 && lower.back() == ')')
            lower = lower.substr(2, lower.size() - 3);
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownCurrencyVars_.count(lower)) curTarget158 = true;
    }
    /* 数组元素那一形**故意不在此列** (探针 .temp/k175/p2 的 M2)：Currency 数组的元素槽
     * 是 `int64_t` 且**未按 10000 放大** (`VB6_SA_AT(int64_t, ca, 1) = 10.12…` → 打 10),
     * 小数在存储层就被截掉了 —— 那是另一条腿，本刀圈不上它。留在册。 */
    if (!curTarget158) return cValue;
    // §11.255 (第二百七十三刀): Null 可传播的右值先装箱再折 —— 真机 P282 C3x
    //   `cc = Null` ⇒ 仍 2.5 / err=94; P280 C1 `cc = (Trim(Null) = "")` 同。
    //   改前 `vb6_CCur(vb6_VariantToDouble(...))` 里那一层是**宽松**的 (Val 族靠它)，
    //   Null 被折成 0 且不报错，目标被清成 0。94 在 vb6_CurFromVariantV 里 raise，
    //   语句中断 ⇒ 目标不写。
    if (rhs) {
        std::string box255 = nullGuardBoxV255(rhs, cValue);
        if (!box255.empty()) return "vb6_CurFromVariantV(" + box255 + ")";
    }
    return "vb6_CCur(" + cValue + ")";
}

std::string CCodeGen::currencyByValArgWrap(Expr* arg, const std::string& cValue,
                                          Vb6Type paramType, bool isByVal) const {
    /* 账 #305 §11.160 (第一百七十七刀): **ByVal Currency 形参在调用点就折数**。
     * 真 VB6 探针 .temp/k177p（P177.bas，编译后写文件）读数:
     *   A1 1.234567 -> 1.2346    B1 Double 1.234567 -> 1.2346
     *   B2 10.123456 -> 10.1235  E1 Variant 1.234567 -> 1.2346
     *   A4 0.00005 -> 0.0001     G1/G2 整数档原样
     *   H1 ByRef x = x*1.0001 -> 1.2346（折在被调方赋值站，不在调用点）
     * 改前 C3 把 double 原值直接交给 C 侧同为 double 的形参（C 类型相同 ⇒ 不发任何
     * 换算），于是 A1 打 1.234567、B2 打 10.123456。
     *
     * 判据:
     *   - 只认 ByVal Currency 形参；ByRef 交地址，不折（H1 两边本来就相同）；
     *   - 实参已经是 Currency（inferExprType 答 Currency，或裸名在 knownCurrencyVars_
     *     里）⇒ 已 4 位，不重复折；
     *   - 整数档（Byte/Integer/Long/Boolean/LongLong…）交给 Currency 是精确的，不折；
     *   - 已带 vb6_CCur( 前缀（String→Currency 那一站）不重复折；
     *   - 地址/复合字面量（& 开头）不动。
     * 折数只问 RTL 那一位主人 vb6_CCur（§11.159 起它又只问 vb6_CurrencyScale），
     * 发码侧不另写 round。
     */
    if (!isByVal || paramType != Vb6Type::Currency || !arg) return cValue;
    if (cValue.empty() || cValue[0] == '&') return cValue;
    if (cValue.rfind("vb6_CCur(", 0) == 0) return cValue;
    if (cValue.rfind("vb6_CurrencyScale(", 0) == 0) return cValue;

    /* 裸名先问按名表: `Dim c As Currency` 的 inferExprType 答 Double（§11.158 实测）。 */
    if (arg->kind == ASTNodeKind::IdentifierExpr) {
        std::string lower = static_cast<const IdentifierExpr&>(*arg).name;
        if (lower.compare(0, 4, "me->") == 0) lower = lower.substr(4);
        else if (lower.size() > 4 && lower[0] == '(' && lower[1] == '*'
                 && lower.back() == ')')
            lower = lower.substr(2, lower.size() - 3);
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownCurrencyVars_.count(lower)) return cValue;
    }

    const Vb6Type vt = inferExprType(*arg);
    if (vt == Vb6Type::Currency) return cValue;
    /* 只折「带小数」的源档。整数档交给 Currency 是精确的；String 已由 String→Currency
     * 那一站折过（F1/F2）；Unknown/Object 不碰（证不出，且可能是指针）。 */
    if (vt != Vb6Type::Double && vt != Vb6Type::Single && vt != Vb6Type::Date
        && vt != Vb6Type::Variant)
        return cValue;
    return "vb6_CCur(" + cValue + ")";
}

std::string CCodeGen::currencyVariantBox(Expr* expr, const std::string& cExpr) const {
    /* 账 #305 §11.161 (第一百七十八刀): Currency 变量装进 Variant 的**身份**。
     * 真 VB6 探针 .temp/k178p（P178.bas，编译后写文件）:
     *   P1  v = c（局部 Currency）      -> type=6 Currency str=10.1235
     *   P12 ShowV "P12", c（ByVal Variant 形参）-> type=6
     *   P13 v = m_c（模块级 Currency）   -> type=6
     *   P6/P7/P8 Double 变量/字面量     -> type=5（反向证人，必须仍 VT_R8）
     *   P9  v = 1（Integer 字面量）     -> type=2
     * 改前 C3: P1 打 type=5 Double —— Currency 在 C 侧就是 double, 当时 inferExprType 与
     * `_Generic` 都只能答 VT_R8（§11.162 起裸名的 inferExprType 已答 Currency, 本出口
     * 仍保留为装箱站的唯一判据, 不依赖那一步）。CCur()（P2）与返回 Currency 的函数（P3）
     * 本来就对，因为那条路上的类型推断答 Currency。
     *
     * 判据（只认**裸名**，只问赋值站/实参折数站共用的那张 knownCurrencyVars_）:
     *   - 成员/数组元素/运算结果各自另有一条腿，本刀不碰（探针 P4/P5/P10 在册）；
     *   - 已带 vb6_VariantCur( / vb6_VariantFromValue( 前缀不重复装。
     * 两个装箱站共用这一枚: Variant 赋值（wrapVariantValue）与实参站（boxToVariant）。
     */
    if (!expr || cExpr.empty()) return std::string();
    if (expr->kind != ASTNodeKind::IdentifierExpr) return std::string();
    if (cExpr.rfind("vb6_VariantCur(", 0) == 0) return std::string();
    if (cExpr.rfind("vb6_VariantFromValue(", 0) == 0) return std::string();
    std::string lower = static_cast<const IdentifierExpr&>(*expr).name;
    if (lower.compare(0, 4, "me->") == 0) lower = lower.substr(4);
    else if (lower.size() > 4 && lower[0] == '(' && lower[1] == '*'
             && lower.back() == ')')
        lower = lower.substr(2, lower.size() - 3);
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
    if (!knownCurrencyVars_.count(lower)) return std::string();
    return "vb6_VariantCur(" + cExpr + ")";
}

std::string CCodeGen::narrowCheckAssign(Expr* target, Expr* value,
                                        const std::string& cValue) const {
    if (!target || cValue.empty()) return cValue;
    {
        const std::string cur158 = currencyAssignWrap(target, cValue, value);
        if (cur158 != cValue) return cur158;   // Currency 目标不进窄整型那一档
    }
    // 账 #261: 目标的窄整型档只从上面那一处出口问来 (改前这里自带一道
    // `kind != IdentifierExpr` 的闸门, 成员/数组元素两形因此整片不经检查)。
    Vb6Type tt = narrowTargetTypeOf(target);

    // 账 #305 §B184: 闸名与位宽只从下面那张表答 (改前这里手抄一遍 switch)。
    int tgtBits = 0;
    const char* fn = narrowCheckFnForVbType(tt, &tgtBits);
    if (!fn) return cValue;

    Vb6Type vt = value ? inferExprType(*value) : Vb6Type::Unknown;
    // 整只 Variant 槽 (含 ParamArray 元素 vb6_PA_GetVariant / UDT 成员数组元素读)
    // 直接进 vb6_ChkLong(...) 会 C2440 (VB6_VARIANT → int64_t): 先按目标窄整数档
    // 解包。常见于 `With pb : .Params(i) = ParmLongs(i)` (cCDECL.cls)。
    if (isVariantSlot(cValue, nullptr)) {
        switch (tt) {
            case Vb6Type::Long:
                return "vb6_VariantToLong(" + cValue + ")";
            case Vb6Type::Integer:
                return "vb6_ChkInt((int32_t)(vb6_VariantToLong(" + cValue + ")))";
            case Vb6Type::Byte:
                return "vb6_ChkByte((int32_t)(vb6_VariantToLong(" + cValue + ")))";
            default:
                break;
        }
    }
    // 账 #248: 浮点源**必须在这一套检查之前先过那一份取整出口**。
    // 直接把 double 递进 vb6_ChkLong(int64_t) 会让 C 在调用边界上截断 —— 实测
    // `l = 6.73` 交 6、`l = 7 / 2` 交 3，而**同一句**写成 `l = CLng(7 / 2)` 交 4
    // (vb6_CLng 内部走 round())。同一件事两个答案就是"同一个决定抄了两遍"那一族。
    // 也**不能**靠下面那句"装得下, 不套"放过：cgenIntBits(Single) 答 32，Long 目标 32，
    // 于是 `l = 某Single` 以前连检查都不进 —— 截得更彻底。
    // 第一百零二刀 (账 #431 §B205) 把 Date 也接进来: Date 在 C 侧就是 double (OLE 序列号)，
    // 而 VB6 把 Date 交给窄整型目标走的是同一份取整 —— 实测 `n = DateSerial(…)` 在 DateSerial
    // 的返回档从 Double 改成 Date 之后掉进下面那条"装得下, 不套"，vb6_ChkLong(int64_t)
    // 在调用边界上截断。DateAdd/Now 那几枚本来就答 Date，因此这一格是**旧洞**、本刀只是把它
    // 也交给了 DateSerial。
    if (vt == Vb6Type::Single || vt == Vb6Type::Double || vt == Vb6Type::Currency ||
        vt == Vb6Type::Date)
        return std::string(fn) + "(vb6_FltToLng(" + cValue + "))";

    /* 账 #305 §11.155 (第一百七十二刀): String 源 → 窄整型目标。
     * 以前直接发 `vb6_ChkLong(<BSTR>)` —— 把指针当整数 (实测 `n = "12"` 抛 Error 6)。
     * 折数交给 RTL 的 _Generic 家族 (BSTR 臂 → vb6_NumVal 那位主人)，不在这里手写解析。 */
    // Some control Caption reads are emitted as vb6_GetControlText(...) (BSTR) but
    // inferExprType can still report Unknown (e.g. FrmBandwidth: `YY = Label5.Caption`).
    // Treating the BSTR pointer as int64_t made vb6_ChkLong(ptr) produce a huge
    // negative/random Long.  Route these BSTR helpers through the string->number
    // conversion (vb6_CLng / vb6_CInt / ... use vb6_NumVal, which accepts thousands
    // separators).
    const bool cValueIsBstrText = cValue.rfind("vb6_GetControlText(", 0) == 0
        || cValue.rfind("vb6_GetMenuCaption(", 0) == 0
        || cValue.rfind("vb6_BSTR_FromStr(", 0) == 0
        || cValue.rfind("vb6_BSTR_FromBSTR(", 0) == 0
        || cValue.rfind("vb6_CStr(", 0) == 0;
    if (cValueIsBstrText) vt = Vb6Type::String;
    if (vt == Vb6Type::String) {
        switch (tt) {
            case Vb6Type::Integer:  return "vb6_CInt(" + cValue + ")";
            case Vb6Type::Byte:     return "vb6_CByte(vb6_CDbl(" + cValue + "))";
            case Vb6Type::Long:     return "vb6_CLng(" + cValue + ")";
            case Vb6Type::LongLong: return "vb6_CLngLng(" + cValue + ")";
            default: break;
        }
    }

    // C30-10 第四十六刀: `+ - * \ Mod` 两侧都是 Integer 档那条路，**发码里已经逐步套过
    // vb6_ChkInt**（越界即错误 6）⇒ 这里再套一层只是把同一个检查做两遍（热循环里每个
    // `i = i + 1` 多一次 RTL 调用）。判据问 AST，不认文本。
    if (value && value->kind == ASTNodeKind::BinaryExpr && isNarrowIntExpr(value))
        return cValue;

    // §B138b: LongPtr 的宽度跟目标架构走 (x86=32 / x64=64), 见 cgenIntBits 处注释。
    const int ptrBits138 = (targetArch_ == "x86") ? 32 : 64;
    int srcBits = value ? cgenIntBits(vt, ptrBits138) : 0;
    if (srcBits != 0 && srcBits <= tgtBits) return cValue;   // 装得下, 不套

    return std::string(fn) + "(" + cValue + ")";
}

// ============================================================
// 账 #305 §B150 (第四十刀): 晚绑定槽 (Variant 变量 / 形参 / 字段) 的元素读与写
// ============================================================
// 秩数由**实参个数**决定: 一枚走 vb6_VariantArrayGet/Set (既有语义, 存量产物逐字节不变),
// 两枚及以上走 GetND/SetND —— 那两枚出口把下标一次交全, 上下界与错误 9 由 RTL 里唯一一枚
// vb6_SaNdElemPtr 管 (账 #209 那一族的口径)。
std::string CCodeGen::variantSlotElemRead(const std::string& slotArg,
                                          const std::vector<ExprPtr>& positional) {
    std::vector<std::string> idxs;
    std::vector<std::string> rawIdxs;
    bool anyAmbiguousIdx = false;
    for (const auto& e : positional) {
        if (!e) continue;
        emitExpr(*e);
        // filterList 刀: 先留一份**未转档**的原文 + 问一次静态档。
        // VB6 的数组下标只能是数值 ⇒ 实参里出现 String（字面量/已知串）就肯定不是下标，
        // 而是「对象当集合用」的**默认成员调用**: `rs("name")` = `rs.Fields("name")`
        //   (Field 对象) → 作为值用再取它的默认属性 `.Value`。
        // 下标档是 Variant/Unknown 时**静态也分不出** (filterList 的 x 就是 Variant,
        // 装的是 "name") ⇒ 交运行期判档出口 vb6_VariantSlotIndexGet。
        // 旧口径一律发 vb6_VariantArrayGet(槽, vb6_VariantToLong(x)): "name" 被转成 0
        // 而槽里装的是对象 ⇒ 抛错误 9; filterList 的 LoadRecordset 整圈被
        // On Error Resume Next 吞掉 ⇒ 列头有了、行数恒为 0。
        std::string rawText = lastExpr_;
        rawIdxs.push_back(rawText);
        const Vb6Type idxT = inferExprType(*e);
        if (idxT == Vb6Type::String || idxT == Vb6Type::Variant || idxT == Vb6Type::Unknown)
            anyAmbiguousIdx = true;
        // Fix 084o: 索引为 Variant 时转 Long (这些出口的形参都是 int32_t)
        idxs.push_back(toLongIfVariant(std::move(lastExpr_), e.get()));
    }
    if (anyAmbiguousIdx && !rawIdxs.empty()) {
        // 两条并行: args（ComPackValue 打包，默认成员调用用）+ idxs（转 Long，数组用）。
        // 实参原文可能是 BSTR / 变量 / 字面量 —— ComPackValue 只吃 VARIANT 那一档，
        // 所以先过 vb6_VariantFromValue。判档与两条路的收尾都在 RTL 那一处。
        std::string packed;
        std::string longs;
        for (size_t k = 0; k < rawIdxs.size(); k++) {
            if (k) { packed += ", "; longs += ", "; }
            packed += "vb6_ComPackValue(vb6_VariantFromValue(" + rawIdxs[k] + "))";
            longs  += idxs[k];
        }
        return std::string("vb6_VariantSlotIndexGet(") + slotArg + ", "
               + std::to_string(rawIdxs.size())
               + ", (void*[]){" + packed + "}, (int32_t[]){" + longs + "})";
    }
    if (idxs.size() <= 1) {
        return "vb6_VariantArrayGet(" + slotArg + ", " + (idxs.empty()
                          ? std::string("") : idxs[0]) + ")";
    }
    std::string call = "vb6_VariantArrayGetND(" + slotArg + ", " +
                       std::to_string(idxs.size());
    for (const auto& s : idxs) call += ", " + s;
    return call + ")";
}

// 账 #305 §B150 (下半): 一张表管「槽元素读」的三种名 —— 读、取址、写。参数形态三者
// 完全同形 (槽 [, 秩数] , 秩数个下标 [, 末尾一枚盒]) —— 秩数那格就是为「只换函数名」
// 这一件事设计的 (GetND/SetND 的形参表见 vb6rtl_com.c)。发码侧凡是
// 拿**已发出的 C 文本**问「这是不是一枚槽元素读」的地方一律进这张表: 以前六处各抄一遍,
// 而两种抄法 (带不带尾括号) 对本刀的新名答案相反 ⇒ 同一形在 VarPtr 路是 C2440, 在 Set
// 路是整条赋值被静默丢掉。取址那条越界交错误 9 (vb6_SaNdElemPtr 的口径, 账 #209 那一族),
// 与一维那枚返 NULL 的既有语义刻意不同 —— 一维那条不在本格。
namespace {
struct SlotElemForms {
    const char* get;
    const char* addr;
    const char* set;
};
const SlotElemForms kSlotElemForms[] = {
    { "vb6_VariantArrayGet(",   "vb6_VariantArrayElemPtr(",   "vb6_VariantArraySet("   },
    { "vb6_VariantArrayGetND(", "vb6_VariantArrayElemPtrND(", "vb6_VariantArraySetND(" },
};
} // namespace

bool CCodeGen::isVariantSlotElemRead(const std::string& text) const {
    // filterList 刀: 运行期判档读也算「槽元素读」—— 它按值交回 vb6_VARIANT, 与上表
    // 那两枚同形。不建 add/set 兄弟 (写路径没有对象默认成员这一说), 所以不往表里添。
    if (text.compare(0, std::char_traits<char>::length("vb6_VariantSlotIndexGet("),
                     "vb6_VariantSlotIndexGet(") == 0) return true;
    for (const auto& f : kSlotElemForms)
        if (text.compare(0, std::char_traits<char>::length(f.get), f.get) == 0) return true;
    return false;
}

bool CCodeGen::isVariantValueText(const std::string& text) const {
    // 「这段 C 表达式已是一整枚 vb6_VARIANT 值」—— 只给**装箱站**用（不能拿去取址）:
    //   · 槽元素读：isVariantSlotElemRead 那一族，另有 addr 兄弟可换；
    //   · CVar：vb6_CVar(x) 展开到 vb6_VariantFromValue(x)（vb6rtl_builtin.h），
    //     没有任何「ElemPtr」兄弟，只存在于值语境。
    // 修前 vbman-demo ZipArchive\vbzip 的 `pvConsoleOutput(..., CVar(A))`（A As Variant）
    // 被当作 String 装箱成 `.bstrVal=vb6_CVar(A)` ⇒ C2440。
    if (text.rfind("vb6_CVar(", 0) == 0) return true;
    return isVariantSlotElemRead(text);
}

std::string CCodeGen::variantSlotElemAddrRead(const std::string& text) const {
    for (const auto& f : kSlotElemForms) {
        const size_t n = std::char_traits<char>::length(f.get);
        if (text.compare(0, n, f.get) != 0) continue;
        if (text.size() <= n || text.back() != ')') return std::string();
        return std::string(f.addr) + text.substr(n, text.size() - n - 1) + ")";
    }
    return std::string();
}

bool CCodeGen::variantSlotAssignLine(const std::string& target, const std::string& boxedValue,
                                     std::string& outLine) const {
    // 第384格 (VBMAN ActiveX DLL): 运行期判档读（下标档是 Variant/Unknown）没有"取址"
    // 兄弟，但写侧有 vb6_VariantSlotIndexSet —— 形参表就是 Get 的四枚 + 末尾值。
    // 改前这一形落到 raw 赋值：`vb6_VariantSlotIndexGet(...) = 值` ⇒ C2106
    // （ToolsTlsThunks.c:9578/9582 实测）。只认已发出的文本，数值下标那一档逐字节不动。
    static const char* kSlotIndexGet384 = "vb6_VariantSlotIndexGet(";
    static const char* kSlotIndexSet384 = "vb6_VariantSlotIndexSet(";
    const size_t nIdx384 = std::char_traits<char>::length(kSlotIndexGet384);
    if (target.compare(0, nIdx384, kSlotIndexGet384) == 0) {
        if (target.size() <= nIdx384 || target.back() != ')') return false;
        outLine = std::string(kSlotIndexSet384)
                  + target.substr(nIdx384, target.size() - nIdx384 - 1)
                  + ", " + boxedValue + ")";
        return true;
    }
    for (const auto& f : kSlotElemForms) {
        const size_t n = std::char_traits<char>::length(f.get);
        if (target.compare(0, n, f.get) != 0) continue;
        if (target.size() <= n || target.back() != ')') return false;
        outLine = std::string(f.set) + target.substr(n, target.size() - n - 1)
                  + ", " + boxedValue + ")";
        return true;
    }
    return false;
}
} // namespace vb6c3
