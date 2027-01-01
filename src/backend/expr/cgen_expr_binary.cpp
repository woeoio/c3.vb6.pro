#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <cstdio>

namespace vb6c3 {

// --- cgen_expr_binary.cpp: 二元表达式求值 + BSTR 包装 + 二元运算符映射 ---

// ai/032 rev2: 有符号/无符号混算的显式加宽 —— 只在"C 会算错"的那一档返回非空。
//
// C 的通常算术转换对"同宽异符号"取**无符号** (uint32_t + int32_t → uint32_t,
// uint64_t + int64_t → uint64_t), 而 VB.NET 的规则是"结果取有符号型, 范围至少不窄于
// 两个操作数" —— 正好相反。这一个方向差不是"类型被问错", 是**值会算错**:
//   · `u As ULong : CStr(u + 1000000000)` (u = 3000000000) 在 C 里会经 uint32_t
//     回绕 (实测得 705032704), 而 VB.NET 提升到 Long(64) 后是 4000000000;
//   · `u > -1` 在 C 里按无符号比 (4294967295 > 4294967295 → False), VB.NET 是 True。
// 所以当 promote 给出的结果**严格宽于两个操作数**时, 把两侧显式转成它。
//
// 刻意不动的三类 (返回 nullptr):
//   · 同符号 —— C 自己取更宽的那个, 方向一致;
//   · 提升结果是"两侧之一本来就有的宽度"(包含关系) —— 例如 `LongLong + ULong`
//     (LongLong 完整容纳 ULong), C 会把 uint32_t 提到 int64_t, 已经对了;
//   · 64 位异符号 —— 没有更宽的有符号型, promote 兜底给 ULongLong, 而 C 给的也是
//     uint64_t, 两侧一致。
// 后两条同时保证了**存量语料零影响**: 既有类型里唯一的异符号组合是 Byte vs
// Integer/Long/LongLong (都是有符号侧更宽 = 包含关系), 一个都不落进这一档。
static const char* mixedSignWidenCType(Vb6Type lt, Vb6Type rt) {
    int lb = 0, rb = 0;
    bool ls = true, rs = true;
    if (!TypeSystem::intShape(lt, &lb, &ls)) return nullptr;
    if (!TypeSystem::intShape(rt, &rb, &rs)) return nullptr;
    if (ls == rs) return nullptr;                       // 同符号: C 已经对
    int pb = 0;
    bool ps = true;
    const Vb6Type p = TypeSystem::promote(lt, rt);
    if (!TypeSystem::intShape(p, &pb, &ps)) return nullptr;   // 浮点/Decimal: 不走这里
    if (pb <= (lb > rb ? lb : rb)) return nullptr;      // 不宽于两者 ⇒ 包含关系
    switch (pb) {
        case 16: return "int16_t";                      //  8 位异符号
        case 32: return "int32_t";                      // 16 位异符号
        case 64: return "int64_t";                      // 32 位异符号
        default: return nullptr;
    }
}

// M22: 将非BSTR表达式包装为BSTR (用于字符串连接 & 运算符)
void CCodeGen::visit(BinaryExpr& node) {
    // 账 #88: 非 & 的那一路以前一律按 "Long" 解封 COM 读 —— 字符串成员因此在**比较**里
    // 被发成 vb6_ComGetIntProp + vb6_CStrLong (拿 BSTR 指针当数字去和字面量比) ⇒ 恒 False。
    // 实测 `tv1.Nodes(2).Text = "子乙"` 读回 N，而把同一个值先存进局部 String 变量再比是 Y。
    // 口径只看**对侧**: 等值/大小比较且对侧是字符串 (字面量或推得出 String) ⇒ 这一侧按 BSTR
    // 解封; 算术 (+ - * / 等) 与其余情形维持 "Long" 不动 —— 那些形状今天都是好的。
    auto isCmp88 = [](BinaryOp op) {
        return op == BinaryOp::Eq || op == BinaryOp::Neq || op == BinaryOp::Lt
            || op == BinaryOp::Gt || op == BinaryOp::Le || op == BinaryOp::Ge;
    };
    auto hint88 = [&](const ExprPtr& sib) -> const char* {
        // 账 #257 续 / Fix 280: `Is` 是**对象同一性**比较 (映射 C `==`) —— 两侧都
        // 必须交**指针值**。以前这里对 `Is` 也答 "Long" ⇒ 宿主对象上的对象成员
        // (典型 `X.Container` / `X.Parent` / `X.Extender`) 被解成
        // `vb6_ComGetIntProp(X, L"Container")` —— 而那一枚内部是
        // `VariantChangeType(&tmp, &v, 0, VT_I4)`, OLEAUT32 对该 VARIANT 里的
        // VT_DISPATCH 会去调 `IDispatch::Invoke`; 宿主模型交回的容器是
        // Extender (裸结构体, **没有 vtable**) ⇒ 0xC0000005
        // (实测崩溃栈: DispatchMessage → … → VariantChangeType → OLEAUT32;
        //  调用点 UpDown.ctl:224 `If ControlEnum.Container Is Extender.Container Then`
        //  发成 `vb6_ComGetIntProp(ControlEnum, L"Container") == vb6_Extender_Container`,
        //  而右侧那枚 RTL 全局是 `void*`)。改成 "Object" ⇒ 交回
        // `vb6_ComGetObjectProp(...)` 的 `void*`, 两侧同类, 比较即指针相等。
        // 对非 COM-marker 操作数无影响 (resolveComValue 首句 `if (!isComMarker_)`)。
        if (node.op == BinaryOp::Is) return "Object";
        if (!sib || !isCmp88(node.op)) return "Long";
        if (sib->kind == ASTNodeKind::LiteralExpr
            && static_cast<const LiteralExpr&>(*sib).literalKind == LiteralKind::String) {
            return "BSTR";
        }
        if (inferExprType(*sib) == Vb6Type::String) return "BSTR";
        // 账 §56.59（C2440 桶 A 续）: 对侧是 LongPtr（hWnd / hDC 一类句柄属性读）时，
        // 这侧的 Object 晚绑定成员也按 LongPtr 解 —— 否则 `eControl.hWnd` 解成 Double、
        // 与右侧 `vb6_GetControlHwnd(...)`（void*）比较即 C2440
        // （PhotoDemon pdCommandBar.c 626/945/1394、pdRadioButton.c 389/391）。
        if (inferExprType(*sib) == Vb6Type::LongPtr) return "LongPtr";
        // C30-11 后记（遗留问题②）: 关系比较的对侧是**数值**时，这一侧按 Double 解封。
        // 读数（真 VB 引擎 VBScript 作参照，宿主同一套 oleaut32 晚绑定）:
        //   drv.TotalSize -> VarType=5 (R8), CStr=254467371008
        //   drv.TotalSize > 0  => True      drv.TotalSize = 0  => False
        // C3 之前这两行是 False / True —— 因为默认按 "Long" 解封，发的是
        //   vb6_ComGetIntProp(drv, L"TotalSize") > 0
        // 而 ComGetIntProp 内部是 VariantChangeType(VT_R8 -> VT_I4)，254 GB 截成 int32 后
        // 落回 0（本机读数 A5/A7 就是这个形状）。VB6 的拓宽规则是 R8 胜过 I2/Long，
        // 所以未知成员类型的关系比较按 Double 问，不再猜整数。
        // 不受影响的两族: ① 算术运算（上面 `!isCmp88` 那句仍答 "Long"，P24-02 口径不变）;
        // ② 早绑定成员（comGetterExpr 按 typelib 签名选 getter，根本走不到这里）。
        return "Double";
    };
    // 账 #464 §B164: 拼接站那条判据读的是**左操作数的发码文本**（"左文本里含
    // vb6_BSTR_Concat 子串" ⇒ 发 vb6_BSTR_ConcatFree，而 ConcatFree 会放掉左操作数）
    // ⇒ 左操作数里的一切**不许**被回收刀提名（提了名那条子串判据会翻面 ⇒ 行为变了）。
    // 左操作数发码期间把计数抬起来, 右操作数发码期间落回去（递归地护住每一层的左操作数）。
    const bool guardConcatLeft464 = (node.op == BinaryOp::Concat);
    if (guardConcatLeft464) ++concatLeftDepth_;
    emitExpr(*node.left);
    if (guardConcatLeft464) --concatLeftDepth_;
    // COM标记解析: 如果左操作数是COM属性, 解析为值
    // P24-02: 算术运算默认Long解包
    if (isComMarker_) {
        if (node.op == BinaryOp::Concat) resolveComValue();
        else resolveComValue(hint88(node.right));
    }
    std::string left = std::move(lastExpr_);
    emitExpr(*node.right);
    // COM标记解析: 如果右操作数是COM属性, 解析为值
    if (isComMarker_) {
        if (node.op == BinaryOp::Concat) resolveComValue();
        else resolveComValue(hint88(node.left));
    }
    std::string right = std::move(lastExpr_);
    /* Fix 296 / 3b 的最后一族: 二元操作数里的宿主伪成员(UpDown.ctl 那 4 处
       `vb6_ComGetObjectProp(x, L"Container") == vb6_Extender_Container`)。
       **这一族只能走消费点, 不能回到成员表达式出生地** —— 操作数**永远不是左值**, 而出生地
       同时服务赋值目标: 上一刀在出生地换道, 把合成出来的 `Property Set Container` 存取器
       目标变成 `vb6_UC_GetExtenderMemberObj(L"Container")` 这个**函数调用**, Fix 098 随即
       当它不可赋值, 整个赋值**静默丢**成 `(void)(Value);`。两个操作数都换, `Extender.X` 在
       左边或右边都接住; 换道在类型合并/装箱**之前**, 下面那一整套按类型收口的逻辑照旧。 */
    left = extenderMemberReadExpr(left);
    right = extenderMemberReadExpr(right);
    // §11.280 (第二百九十八刀): 二元算术/比较/拼接站里的**静态 Object 操作数** ——
    // 真机 P333 十四格：`nObj`(Nothing) ⇒ **91**、`lObj`(活) ⇒ **450**，且**目标一个字都不写**
    // （n=7 / d=7 / s="Z" / v=vt=2[7] / b=True 全部原样）。
    // 旧形把 `void*` 直接塞进算术：`vb6_ChkLong((nObj + 1))` ⇒ C2036、`(lObj * 2)` ⇒ C2296、
    // `vb6_Num_Div((double)(lObj), …)` ⇒ C2440（本机 K333 十四格就是这么红的）。
    // 这里只换**值站**（报错后答 0 / 空串）；「目标不动」由赋值站的守卫兜（cgen_assign.cpp）。
    // `Is` / `IsNot` 是对象同一性比较，两个操作数都必须是裸指针 ⇒ 一律不换。
    if (node.op != BinaryOp::Is) {
        const bool concat280 = node.op == BinaryOp::Concat;
        // §11.280: 再加一道**正向证据** —— 名表里确实登记成 Object 的那一枚。
        // 只靠 isStaticObjectVarExpr 时，类模块里的同名参数会被误判：
        // `ucScrollbar.ctl` 的 `Property Let Value(ByVal New_Value As Long)` 被发成
        // `vb6_ObjectScalarDouble((void*)(New_Value))`（把 Long 强转成指针）。
        auto wrap280 = [&](const ExprPtr& e, std::string& txt) {
            // §11.281: 裸变量、Object 数组元素 `a(i)`、返 Object 的过程调用 `F()` 都接。
            if (!e || !isObjectValueSlot(e.get(), txt)) return;
            txt = concat280
                      ? ("vb6_ObjectScalarStr((void*)(" + txt + "))")
                      : ("vb6_ObjectScalarDouble((void*)(" + txt + "))");
        };
        wrap280(node.left, left);
        wrap280(node.right, right);
    }
    // 字符串连接运算: VB6 & → vb6_BSTR_Concat / vb6_BSTR_ConcatFree
    // 嵌套Concat时用ConcatFree释放中间临时BSTR，避免内存泄漏
    // M22: 非BSTR操作数自动包装为BSTR (int→vb6_CStr(vb6_CLng(x)), double→vb6_CStr(vb6_CDbl(x)))
    if (node.op == BinaryOp::Concat) {
        // §11.225 (第二百四十三刀): VB6 的 `&` 是唯一让 Null 走过去的串运算。
        // 真机 .temp/k233p/P350/P352/P353 的四条口径:
        //   ① 一侧 Null ⇒ 当空串 ("x" & Null ⇒ "x", err=0; Len(v & "") ⇒ 0);
        //      改前这一侧走 wrapToBSTR ⇒ vb6_CStrLong(vb6_VariantNull()) ⇒ 94;
        //   ② Empty ⇒ 空串 ("x" & Empty ⇒ "x"; 改前打成 "x0");
        //   ③ **两侧都 Null ⇒ Null** (v = v & w ⇒ IsNull=True; String 目标 ⇒ 94);
        //   ④ 其余数字/布尔/日期照 CStr ("x" & 1.5 ⇒ "x1.5", "x" & True ⇒ "xTrue")。
        // 选哪一条只看**静态能不能是 Null** (字面量 Null / 静态档 Variant)，不看文本前缀。
        const bool lNull225 = concatOperandCanBeNull(*node.left);
        const bool rNull225 = concatOperandCanBeNull(*node.right);
        if (lNull225 && rNull225) {
            // ③ 结果可以是 Null ⇒ 交回 Variant（94 由 String 目标自己报，运算符不 raise）。
            std::string a225 = (left.compare(0, 11, "vb6_Variant") == 0)
                                   ? left : "vb6_VariantFromValue(" + left + ")";
            std::string b225 = (right.compare(0, 11, "vb6_Variant") == 0)
                                   ? right : "vb6_VariantFromValue(" + right + ")";
            lastExpr_ = "vb6_AmpVar(" + a225 + ", " + b225 + ")";
            return;
        }
        left = concatOperandToBSTR(left, *node.left);
        right = concatOperandToBSTR(right, *node.right);
        // 账 #464 §B164 回收刀: **右操作数**若是「整枚就是一个 mint 调用」, 提成具名临时量,
        // 语句末按档收回（拼接站这一族是漏面里最大的一支: 右操作数没人放）。
        // 为什么只动右操作数: ① 左操作数的**发码文本**被下面那条「含 vb6_BSTR_Concat 子串」的
        //    判据读过 ⇒ 动它那条判据会翻面（ConcatFree ⇢ Concat）⇒ 行为变了 ⇒ 不许动;
        // ② 右操作数是安全的: 左操作数**在右操作数之前就已经求完值**了（发码时先发左后发右），
        //    ⇒ 把右操作数提成临时量**不动求值次序**。
        // ③ 判据本身（现造? 消费者留不留? 消费者自己放不放? closed?）全在头里那位主人身上。
        hoistOwnedTempSlot(right, "vb6_BSTR_Concat", 1, left);
        bool leftIsConcat = (left.find("vb6_BSTR_Concat") != std::string::npos);
        // 账 #469 §B164 拼接站那一族: **左操作数自己**若是「整枚就是一个 owned 且档是 BSTR 的
        // mint 调用」⇒ 那一枚**没人放**（拼接站发 Concat 时只放右操作数… 准确说：发 Concat
        // 时左操作数**根本不放**）⇒ 漏。
        // 修法**不是**把它提成临时量（那会把求值次序往前挪 ⇒ 有次序风险），
        // 而是**让拼接站自己放掉它**：发 ConcatFree ⇒ vb6_BSTR_ConcatFree 内部
        //   result = vb6_BSTR_Concat(a, b); vb6_BSTR_Free(a);
        // 而 vb6_BSTR_Concat 是**拷贝**内容（memcpy 到新串）⇒ 放掉左操作数**安全**，
        // 且**只放一次**（本站放 ⇒ 不进回收名单 ⇒ 不双放）。
        // 判据：左操作数**整枚**是一个 owned BSTR 档的 mint（权威 = owned_temp_keeps.hpp）。
        // 那条「左文本含 vb6_BSTR_Concat 子串」的旧判据**留着**（它是上面那条的一个子集：
        // 拼接站自己产出的左操作数必是 owned BSTR mint ⇒ 新判据已覆盖它）。
        bool leftIsOwnedMint = exprIsOwnedBstrMint(left);
        if (leftIsConcat || leftIsOwnedMint) {
            lastExpr_ = "vb6_BSTR_ConcatFree(" + left + ", " + right + ")";
        } else {
            lastExpr_ = "vb6_BSTR_Concat(" + left + ", " + right + ")";
        }
        return;
    }

    // §11.226 (第二百四十四刀): `+` 是 **Null 传播**（与 `&` 相反）。只要任一侧能是
    // Null（Null 字面量 / 声明成 Variant）或任一侧是 Empty 字面量，整式交 vb6_VarAddV。
    // 必须放在下面 113g 之前：那一站只认 String 侧，对 Null 侧会发成
    // `(double)(vb6_VariantNull())` ⇒ C2440，或把 BSTR 交给数值目标。
    // 判据只有一枚（addNeedsVarArith226），inferExprType 问的是同一枚。
    if (addNeedsVarArith226(node)) {
        auto box226 = [&](const std::string& cExpr, Expr* ast) -> std::string {
            if (cExpr.compare(0, 11, "vb6_Variant") == 0) return cExpr;
            if (isVariantSlot(cExpr, ast)) return cExpr;
            return "vb6_VariantFromValue(" + cExpr + ")";
        };
        lastExpr_ = "vb6_VarAddV(" + box226(left, node.left.get()) + ", "
                  + box226(right, node.right.get()) + ")";
        return;
    }

    // Fix 113g: VB6 `+` 语义 — 一侧是 String 而另一侧是**数值**时, VB6 把字符串
    // 按数值解释后做**数值加法** (经典陷阱: "2000" + i 得 2005 而非 "2000i"),
    // 结果再在目标上下文按需转字符串.
    // 原实现只覆盖 String+String 与 String+<BSTR返回调用>(Fix 092i), 数值侧直接
    // 落到下面的算术 '+', 生成 `vb6_BSTR_FromStr(L"2000") + i` = **指针算术** →
    // 垃圾 BSTR → SysStringLen/GetTextExtentPoint32W 读越界崩溃.
    //   Charts 2020 Form2.frm:506
    //     ucPieChart1.AddItem "2000" + i, Random(10, 30), CLng(cPalette(i + 1))
    //   i=0 侥幸正确, i>=1 → 0xC0000005 @ _vb6_UserControl_TextHeight (标签测量).
    // 生成 vb6_CStrDbl(vb6_Val(<str>) + (double)(<num>)) — VB6 数值语义且直接得 BSTR.
    // (vb6_Val 对非数字串返回 0; VB6 本会报错 13, 此处宽松处理, 不视为致命.)
    // 注: 本形态若被用于**数值**上下文 (如 "1"+x > 5) 会得到 BSTR → 编译期 C2440,
    // 属"响亮的失败"而非静默错误; 该写法在真实 VB6 代码中几乎只出现在 String 上下文.
    if (node.op == BinaryOp::Add) {
        auto isBstrCExpr113g = [](const std::string& e) -> bool {
            return e.rfind("vb6_BSTR_", 0) == 0 || e.rfind("vb6_CStr", 0) == 0
                || e.rfind("vb6_Chr(", 0) == 0 || e.rfind("vb6_Trim", 0) == 0
                || e.rfind("vb6_GetControlText(", 0) == 0
                || (e.size() >= 2 && e[0] == 'L' && e[1] == '"');
        };
        auto isNumericType113g = [](Vb6Type t) -> bool {
            return t == Vb6Type::Long || t == Vb6Type::Integer
                || t == Vb6Type::Byte || t == Vb6Type::Boolean
                || t == Vb6Type::Double || t == Vb6Type::Single
                || t == Vb6Type::Currency || t == Vb6Type::LongPtr
                || t == Vb6Type::ULong
                // C3 扩展 (ai/032): 4 个新整型同样是"数值侧", 漏掉它们会让
                // `"2000" + u` (u 是 ULong) 掉进指针算术那条坑。
                || t == Vb6Type::SByte || t == Vb6Type::UInteger
                || t == Vb6Type::ULongLong || t == Vb6Type::LongLong;
        };
        bool leftStr113g = (inferExprType(*node.left) == Vb6Type::String
                            || isBstrCExpr113g(left));
        bool rightStr113g = (inferExprType(*node.right) == Vb6Type::String
                             || isBstrCExpr113g(right));
        // 账 #305 §11.140 (第一百五十八刀): 这一侧**已经交回裸标量**时不是串。
        // 撞见的形态 (`.temp/k159/p1`, `Property Get S() As String` = "101"):
        //     n = o.S + 1  →  vb6_CStrDbl(vb6_Val(vb6_ComGetIntProp(o, L"S")) + 1)
        // → `vb6_Val` 收 BSTR，拿到的是 int32 被当指针解 ⇒ **运行期 0xC0000005**。
        // 读口按目标档已经把 S 折成数了，这里再把它当串读一遍就是把同一件事做两遍。
        if (leftStr113g && isScalarComReadText(left)) leftStr113g = false;
        if (rightStr113g && isScalarComReadText(right)) rightStr113g = false;
        bool leftNum113g = isNumericType113g(inferExprType(*node.left));
        bool rightNum113g = isNumericType113g(inferExprType(*node.right));
        bool mixStrNum113g =
            (!leftStr113g && rightStr113g && leftNum113g)
            || (leftStr113g && !rightStr113g && rightNum113g);
        if (mixStrNum113g) {
            std::string strSide = leftStr113g ? left : right;
            std::string numSide = leftStr113g ? right : left;
            // §11.227 (第二百四十五刀): String 与数值的 `+` 是**数值加法**（真机
            // .temp/k233p/P355full E13–E17: "1" + 2 ⇒ 3、n = "1" + 2 ⇒ 3、
            // s = "1" + 2 ⇒ "3"、"x" + 1.5 ⇒ **13**），不是「把串当 0 的 CStrDbl」。
            // 改前这一站发 vb6_CStrDbl(vb6_Val(串) + 数) ⇒ 数值目标把 BSTR 指针交给
            // vb6_ChkLong（运行期 6）、Variant 目标直接 C2440。
            // 整式交 vb6_VarAddV：串侧装 BSTR 后由 oleaut32 解析（非数字交 13），
            // 数值侧的档由 VarAdd 自己定 —— 与 VB6 同一个引擎。
            auto box227 = [&](const std::string& cExpr) -> std::string {
                if (cExpr.compare(0, 11, "vb6_Variant") == 0) return cExpr;
                return "vb6_VariantFromValue(" + cExpr + ")";
            };
            lastExpr_ = "vb6_VarAddV(" + box227(strSide) + ", " + box227(numSide) + ")";
            return;
        }
    }

    // EBuilder FrmMain: numeric `-` / `*` with a statically-String operand
    // (`DS("MPrice").Value * CStr(...)`). VB6 parses the string as a number (non-numeric ⇒
    // error 13); C would emit `int * BSTR` (C2297). Fold String sides through the strict
    // numeric entry vb6_NumVal (same owner as Div / IntDiv / Mod).
    if (node.op == BinaryOp::Sub || node.op == BinaryOp::Mul) {
        // Only fold sides whose emitted C really is a BSTR. inferExprType alone is not
        // enough: `With pag` `.Left` falls back to the builtin Left() -> String, yet the
        // emitter produces vb6_GetControlLeft() (int32_t) — wrapping that in vb6_NumVal
        // gave C2440 (gifcontrol frmUCtest).
        auto strSideForNumVal = [&](const std::string& c, const Expr* e) -> bool {
            if (isBstrReturningCall(c)) return true;
            if (c.compare(0, 2, "L\"") == 0) return true;
            if (e && e->kind == ASTNodeKind::IdentifierExpr) {
                return inferExprType(*const_cast<Expr*>(e)) == Vb6Type::String;
            }
            return false;
        };
        if (strSideForNumVal(left, node.left.get())) {
            left = "vb6_NumVal(" + left + ")";
        }
        if (strSideForNumVal(right, node.right.get())) {
            right = "vb6_NumVal(" + right + ")";
        }
    }

    // P14.1.1: VB6 + 运算符 — 两端String时等同&拼接
    // VB6允许 "a" + "b" 作为字符串连接，语义与 & 相同
    // Fix 092i: 右操作数是返回 BSTR 的内建调用 (Chr$/Mid/Trim/...) 时,
    // inferExprType 无法把整个 Add 推断为 String → 退化为算术 + :
    //   cToolsHttp 286 (源码 GB_UrlDecode + Chr$(d), GB_UrlDecode As String)
    //   → 生成 (GB_UrlDecode + vb6_Chr(d)) 触发 C2110 指针相加 +
    //     vb6_BSTR_Assign 参数太少; 而同处 288 的 GB_UrlDecode + c (c As String)
    //     正常走 Concat. 左操作数为 String 且右侧是 BSTR 返回调用时按拼接处理.
    bool addIsConcat092i = (inferExprType(node) == Vb6Type::String);
    // EBuilder FrmMain: `Button.Caption + "说明：" + Button.Description` — late-bound COM
    // string property reads emit vb6_ComGetStringProp(...) (BSTR) but inferExprType can't
    // answer String for them, so both sides fell through to C pointer `+` (C2110).
    // The authoritative BSTR-returning-call table already lists vb6_ComGetStringProp and
    // vb6_BSTR_* (inner concat); consult it before the legacy prefix lists.
    if (!addIsConcat092i) {
        auto sideBstr092i = [&](const std::string& c, Expr& e) {
            return inferExprType(e) == Vb6Type::String || isBstrReturningCall(c);
        };
        if (sideBstr092i(left, *node.left) && sideBstr092i(right, *node.right)) {
            addIsConcat092i = true;
        }
    }
    if (!addIsConcat092i && inferExprType(*node.left) == Vb6Type::String) {
        static const char* bstrReturnCalls092i[] = {
            "vb6_Chr(", "vb6_ChrW(", "vb6_Mid(", "vb6_Left(", "vb6_Right(",
            "vb6_Trim(", "vb6_LTrim(", "vb6_RTrim(", "vb6_UCase(", "vb6_LCase(",
            "vb6_Replace(", "vb6_String(", "vb6_Space(", "vb6_StrConv(",
            "vb6_Format(", "vb6_VariantToString(", "vb6_BSTR_",
            "vb6_GetControlText("};
        for (auto* bcp092i : bstrReturnCalls092i) {
            if (right.compare(0, strlen(bcp092i), bcp092i) == 0) {
                addIsConcat092i = true;
                break;
            }
        }
    }
    // Fix (Outlook2013 frmMain:265 / pageBackstageInfo:353): 对称的那一半 —— 左操作数是
    // **BSTR 回值内建调用** (`App.Path &/+ "\res\x.ico"` 的 App.Path →
    // vb6_App_Path()) 而右操作数是 String 型 (字面量/变量) 时, inferExprType 对
    // App.Path 答不出 String ⇒ 整式掉进算术 + ⇒ `vb6_App_Path() + vb6_BSTR_FromStr(...)`
    // 指针相加 (C2110)。左 BSTR 回值 + 右 String 同样按拼接处理。
    if (!addIsConcat092i && inferExprType(*node.right) == Vb6Type::String) {
        static const char* bstrReturnLefts092i[] = {
            "vb6_App_Path(", "vb6_App_EXEName(", "vb6_App_Title(", "vb6_App_HelpFile(",
            "vb6_Chr(", "vb6_ChrW(", "vb6_Mid(", "vb6_Left(", "vb6_Right(",
            "vb6_Trim(", "vb6_LTrim(", "vb6_RTrim(", "vb6_UCase(", "vb6_LCase(",
            "vb6_Replace(", "vb6_String(", "vb6_Space(", "vb6_StrConv(",
            "vb6_Format(", "vb6_VariantToString(", "vb6_BSTR_",
            "vb6_GetControlText("};
        for (auto* bcp092i : bstrReturnLefts092i) {
            if (left.compare(0, strlen(bcp092i), bcp092i) == 0) {
                addIsConcat092i = true;
                break;
            }
        }
    }
    if (node.op == BinaryOp::Add && addIsConcat092i) {
        left = wrapToBSTR(left, *node.left);
        right = wrapToBSTR(right, *node.right);
        // 账 #473 §B164: 这一站（`+` 当拼接, Fix 092i）也有**右操作数**那一格 —— #465
        // 落地时只改了 `&` 那一站, 于是 `s + CStr(n)` 里现造的那枚串临时量一直没人放。
        // 两站同一个消费者 (vb6_BSTR_Concat, slot 1) ⇒ 同一条提名判据; 门 ⑩ 仍拿 `left`
        // 当旁证 (左操作数里有调用 ⇒ 不提名) ⇒ 求值次序不动。
        hoistOwnedTempSlot(right, "vb6_BSTR_Concat", 1, left);
        bool leftIsConcat = (left.find("vb6_BSTR_Concat") != std::string::npos);
        // 账 #469 §B164: 与 `&` 那一站**同一条规则** —— 左操作数整枚若是 owned BSTR 档的 mint,
        // 这一站**自己**放掉它（vb6_BSTR_Concat 是**拷贝**内容 ⇒ 放掉左操作数安全）。
        bool leftIsOwnedMint = exprIsOwnedBstrMint(left);
        if (leftIsConcat || leftIsOwnedMint) {
            lastExpr_ = "vb6_BSTR_ConcatFree(" + left + ", " + right + ")";
        } else {
            lastExpr_ = "vb6_BSTR_Concat(" + left + ", " + right + ")";
        }
        return;
    }

    // 幂运算: VB6 ^ → pow()
    if (node.op == BinaryOp::Pow) {
        // 账 §56.40: 两个形参都是 double —— Variant 操作数整只结构体递进去
        // = C2440 (PhotoDemon Evaluator.c 514:
        // vb6_Pow(vb6_Evaluator_Eval(l), vb6_Evaluator_Eval(r)))。按上下文拆箱。
        lastExpr_ = "vb6_Pow(" + toDoubleIfVariant(left, node.left.get())
                    + ", " + toDoubleIfVariant(right, node.right.get()) + ")";
        return;
    }

    // 整除: VB6 \ → vb6_IntDiv (确保整数截断)
    // Fix 084o: 操作数为 Variant 时需显式转 Long (vb6_IntDiv 形参是 int32_t),
    // 否则 cToolsHttp 等文件中 "nAsc \ 2^6" (nAsc As Variant) 产生 C2440.
    // ai/032 rev2: 发哪一条 helper 与"结果类型"由同一份判据 intDivResultType 给出
    // (inferExprType 也调它), 四档: int32 / int64 / uint32 / uint64。为什么不能只留
    // int32: vb6_IntDiv 的形参是 int32_t, `&H80000000 As ULong \ 2` 会先被按有符号
    // 解释 —— (-2147483648)/2 回存 uint32_t 得 3221225472 (实测)。
    if (node.op == BinaryOp::IntDiv) {
        Vb6Type ltD = inferExprType(*node.left);
        Vb6Type rtD = inferExprType(*node.right);
        switch (intDivResultType(ltD, rtD)) {
            case Vb6Type::ULongLong:
                lastExpr_ = "vb6_IntDivULongLong("
                          + asUnsignedOperand(left,  *node.left,  "uint64_t") + ", "
                          + asUnsignedOperand(right, *node.right, "uint64_t") + ")";
                return;
            case Vb6Type::LongLong:
                lastExpr_ = "vb6_IntDivLongLong("
                          + asUnsignedOperand(left,  *node.left,  "int64_t") + ", "
                          + asUnsignedOperand(right, *node.right, "int64_t") + ")";
                return;
            case Vb6Type::ULong:
                lastExpr_ = "vb6_IntDivULong("
                          + asUnsignedOperand(left,  *node.left,  "uint32_t") + ", "
                          + asUnsignedOperand(right, *node.right, "uint32_t") + ")";
                return;
            default: {
                // C30-10 第四十七刀: `\` 的操作数先按 VB 的**取整**口径折成整型。
                // 真 VB6 SG09 `7.9! \ 2` = 4/Long —— 7.9 先舍到 8（不是截成 7）。
                // C 的 `(int32_t)` 是向零截断，两者差一格；vb6_FltToLng 内部走 round()。
                // ⚠ `Mod` 同属这一族但**没量过**（本刀不加，台账里开着），
                //   不拿未量的口径搭车。
                auto roundFloatOperand = [&](std::string& c, const Expr* a) {
                    Vb6Type t = inferExprType(const_cast<Expr&>(*a));
                    if (t == Vb6Type::Single || t == Vb6Type::Double ||
                        t == Vb6Type::Currency || t == Vb6Type::Decimal)
                        c = "vb6_FltToLng(" + c + ")";
                };
                std::string lStr = toLongIfVariant(left, node.left.get());
                std::string rStr = toLongIfVariant(right, node.right.get());
                roundFloatOperand(lStr, node.left.get());
                roundFloatOperand(rStr, node.right.get());
                std::string core = "vb6_IntDiv(" + lStr + ", " + rStr + ")";
                // C30-10 第四十六刀: 两操作数都是 Integer 档 ⇒ 结果也是 Integer
                // （真 VB6 F11 `7 \ 2` = 2/Integer）。除法本身仍走既有出口（零除/
                // 舍入口径不变），外面只套一次 16 位越界检查。
                if (isNarrowIntExpr(node.left.get()) && isNarrowIntExpr(node.right.get()))
                    core = "vb6_ChkInt(" + core + ")";
                lastExpr_ = core;
                return;
            }
        }
    }

    // 账 #305 §B145: 「这一侧的 C 表达式是不是一枚 Variant」—— Fix 086 的数值提取与下面
    // 四则运算的改道**共用这一条判据**（三条形状: 前缀表 / As Variant 名单 / (*name) 形参），
    // 以前这个形状内联在 extractVar86 里，现在不再抄第二遍。
    auto isVariantOperand86 = [&](const std::string& cExpr, const Expr* astExpr) -> bool {
        if (isVariantSlot(cExpr, nullptr)) return true;  // P1.3: ast 不可得 (lambda 形参)
        if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
            auto& id86 = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
            if (knownVariantVars_.count(Symbol::toLower(id86.name))) return true;
        }
        if (cExpr.size() > 4 && cExpr[0] == '(' && cExpr[1] == '*'
            && cExpr.back() == ')' && cExpr.find('(') == std::string::npos) {
            // (*name) 解引用形式 — ByRef Variant 参数
            std::string inner86 = Symbol::toLower(cExpr.substr(2, cExpr.size() - 3));
            if (knownVariantVars_.count(inner86)) return true;
            if (currentProc_) {
                for (const auto& p : currentProc_->P().params) {
                    if (Symbol::toLower(p.name) == inner86
                        && (p.type == Vb6Type::Variant || p.type == Vb6Type::Empty)) {
                        return true;
                    }
                }
            }
        }
        return false;
    };
    // 裸晚期绑定 COM 读取 (vb6_ComCall / vb6_ComCallByDispid / vb6_ComGetProp 等) 在 C 侧
    // 交回的是 VARIANT*/IDispatch*, 不是 vb6_VARIANT 槽。未先折成默认成员 Variant 就进
    // 算术/字符串包装，会生成 `vb6_ComCall(...) + 1`（void* 指针算术）并被外层
    // `vb6_VariantFromComResult(...)` 误当 COM 返回值 (Homefinancing `Count1.Fields(7) + 1`)。
    // 1 = 主 VARIANT 出口; 2 = IDispatch* 对象出口 (需要先取 DISPID_VALUE 默认成员)。
    auto bareComValueKind86 = [](const std::string& s) -> int {
        const size_t p = s.find_first_not_of(" \t\r\n");
        if (p == std::string::npos) return 0;
        const std::string e = s.substr(p);
        if (e.compare(0, 18, "vb6_ComCallObject(") == 0
            || e.compare(0, 21, "vb6_ComGetObjectProp(") == 0) return 2;
        if (e.compare(0, 12, "vb6_ComCall(") == 0
            || e.compare(0, 20, "vb6_ComCallByDispid(") == 0
            || e.compare(0, 15, "vb6_ComGetProp(") == 0
            || e.compare(0, 18, "vb6_ComGetPropArg(") == 0) return 1;
        // 裸标识符前可能带一元解引用/取址等外层括号，仅识别顶层前缀形式。
        return 0;
    };
    auto wrapBareComVariant86 = [&](const std::string& cExpr) -> std::string {
        if (bareComValueKind86(cExpr) == 2) {
            return "vb6_VariantFromComResult(vb6_ComGetDefaultValue(" + cExpr + "))";
        }
        return "vb6_ComDefaultVariant(vb6_VariantFromComResult(" + cExpr + "))";
    };
    // 装箱: 已经是 Variant 的直接交出去，其余按 vb6_VariantFromValue 的 _Generic 造一枚槽
    // （它自带 vb6_VARIANT 那档的恒等臂，所以两头都不用知道对方是什么）。
    auto boxVariant86 = [&](const std::string& cExpr, const Expr* astExpr) -> std::string {
        if (bareComValueKind86(cExpr) != 0) return wrapBareComVariant86(cExpr);
        if (isVariantOperand86(cExpr, astExpr)) return cExpr;
        // C30-10 第四十六刀: Integer 档的实参进 Variant 算术要装 **VT_I2**，否则
        // `vb6_VariantFromValue` 的 _Generic 把 int 装成 VT_I4 ⇒ VarAdd 升格成 Long
        // （真 VB6 F20 `v + 0`（v 装 Integer）= 2/Integer）。与 wrapVariantValue /
        // boxToVariant 同一柄尺（isNarrowIntExpr）。
        if (isNarrowIntExpr(astExpr))
            return "vb6_VariantInt((int16_t)(" + cExpr + "))";
        return "vb6_VariantFromValue(" + cExpr + ")";
    };
    // 账 #305 §B147: **改道那一问**吃「AST ∪ 文本」，而上面的 isVariantOperand86 刻意维持
    // 「文本 ∪ 已知变量」不变 —— 它还供着 Fix 086 那条提取 (vb6_VariantToLong(...))，那一档
    // 只能对**真的是槽**的 C 文本出手，把 AST 的宽答案灌进去就是 vb6_VariantToLong(裸 double)
    // = C2440。方向性是这一格的要点：Div 的类型 oracle 吃 isVariantType，这里吃它的
    // 超集 ⇒「oracle 答 Variant」必然蕴含「改道接走了、交出的是整只槽」，§B147 那一族
    // (oracle 说是槽、发码给裸标量 ⇒ 消费点既不提取也不取整) 就此按构造消失。
    auto routeOperand86 = [&](const std::string& cExpr, const Expr* astExpr) -> bool {
        // 账 #305 §11.139: 读口已经交回裸标量 (ComGetInt/Double/LongPtrProp) ⇒ 不进
        // Variant 算术改道。改前这里按 AST 的声明档 (Variant) 改道，却用
        // `vb6_VariantFromValue(<int32_t>)` 装箱 ⇒ C2440（整份工程编不过）。
        if (isScalarComReadText(cExpr)) return false;
        if (bareComValueKind86(cExpr) != 0) return true;
        return isVariantOperand86(cExpr, astExpr) || isVariantType(astExpr);
    };

    // 账 #305 §B145: Variant 参与 + - * / 时**不再替运行期猜档**。
    // 改前这四条运算符把 Variant 操作数发成 vb6_VariantToLong(...)（加减乘）或
    // vb6_VariantToDouble(...)（除），实测两架构一致: 盒里是 Double 时 1.5+1 答 3、1.5*2 答 4；
    // 是 Decimal 时 1.25+1 答 2、0.1+0.2 答 0 —— 小数与 Decimal 的精确值整个丢掉
    // （探针 .build/b1095_arith/probe5.bas，读数在台账 §B145）。
    // 现在两侧装箱后交 RTL 那一族运行期出口，数值档由运行期的 vt 决定（= oleaut32 的
    // VarAdd 一族，VB6 本人的 Variant 算术引擎），于是 Decimal 的 96 位精确、Double 的小数、
    // Null 传播、Date 加天数一起继承过来。
    // 刻意**不接管**任一侧静态类型是 String 的那一族: VB6 的 + 只要有一侧是串就走拼接，
    // 而 VarAdd 是按数值强制（实测 "5"+1 交 6）—— 那一条路留在上面 113g 那张表上。
    if (node.op == BinaryOp::Add || node.op == BinaryOp::Sub
        || node.op == BinaryOp::Mul || node.op == BinaryOp::Div) {
        const bool strL86 = (inferExprType(*node.left) == Vb6Type::String);
        const bool strR86 = (inferExprType(*node.right) == Vb6Type::String);
        // 裸 COM 读取的静态推断可能是 String/未知, 但运行期子类型只有 VARIANT 知道:
        // 一律按 Variant 算术收口, 否则 `Fields(7) + 1` 会掉进裸 C 指针加法。
        const bool comL86 = bareComValueKind86(left) != 0;
        const bool comR86 = bareComValueKind86(right) != 0;
        const bool anyVar86 = comL86 || comR86
                           || routeOperand86(left, node.left.get())
                           || routeOperand86(right, node.right.get());
        if (anyVar86 && ((!strL86 && !strR86) || comL86 || comR86)) {
            const char* fn86 = node.op == BinaryOp::Add  ? "vb6_VarAddV"
                             : node.op == BinaryOp::Sub  ? "vb6_VarSubV"
                             : node.op == BinaryOp::Mul  ? "vb6_VarMulV"
                             :                             "vb6_VarDivV";
            lastExpr_ = std::string("(") + fn86 + "("
                      + boxVariant86(left, node.left.get()) + ", "
                      + boxVariant86(right, node.right.get()) + "))";
            return;
        }
    }

    // 浮点除法: VB6 / → (double)left / (double)right
    // Fix 156: 操作数为 Variant 时 C 强转非法 (C2440 vb6_VARIANT→double),
    // 改走 vb6_VariantToDouble 提取 (与上方 IntDiv 的 Fix 084o 同构).
    if (node.op == BinaryOp::Div) {
        // Task #44 → 变量除数也补上: VB6 语义是运行期错误 11 而非 IEEE inf。
        // 此前只有字面量 0 除数走 vb6_Num_Div, 变量除数仍落裸 C 除法得 inf
        // (vb6_Num_Div 的注释里记为"运行期语义缺口")。既然统一走 helper,
        // 常量折叠 C2124 也顺带消失, 无条件走即可。
        // 账 §56.59（C2440 桶 B）: 操作数静态类型是 **String** 时先按 VB6 严格数值
        // 解析 (vb6_NumVal)，否则 `(double)(BSTR)` 直接 C2440
        // (PhotoDemon pdPalette.c 600/730: `CLng(CStr(g) / 39.0625)`)。
        auto divOperand = [&](const std::string& cExpr, Expr* astExpr) -> std::string {
            std::string folded = toDoubleIfVariant(cExpr, astExpr);
            if (folded != cExpr) return folded;            // Variant→double 已收口
            bool strOp = astExpr && inferExprType(*astExpr) == Vb6Type::String;
            // 账 #b822: 裸控件名 (Label 的默认成员 .Caption = String) 作除/被除数时
            //   inferExprType 不答 String (全仓已知: 裸控件默认成员型, 见 cgen_select 第369刀)。
            //   补问 ctrlDefaultPropOf —— 折出的默认成员确为 String 即视作字符串操作数,
            //   包 vb6_NumVal。非字符串 / int 操作数原样交 → 既有工程逐字节不变 (零漂移)。
            if (!strOp && astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                auto& idOp = static_cast<IdentifierExpr&>(*astExpr);
                const CtrlDefaultProp& cdpOp = ctrlDefaultPropOf(Symbol::toLower(idOp.name));
                if (cdpOp.folds && TypeSystem::isString(cdpOp.valueType)) strOp = true;
            }
            if (strOp) return "vb6_NumVal(" + cExpr + ")";
            return folded;
        };
        lastExpr_ = "vb6_Num_Div((double)(" + divOperand(left, node.left.get())
                  + "), (double)(" + divOperand(right, node.right.get()) + "))";
        return;
    }

    // Fix 039: VB6 Eqv → ~(a^b), cast to int32_t for non-integer operands
    // (double from vb6_Pow, pointer from BSTR/void*/SafeArray*)
    // Fix 039b: For Variant operands, use vb6_VariantToLong() instead of (int32_t)() cast.
    if (node.op == BinaryOp::Eqv) {
        // ai/032: 无符号档按位宽收口 (同下面 And/Or/Xor 那条; Eqv/Imp 是 VB6 遗留
        // 位运算, 但 ULongLong 被 (int32_t) 拦腰截断同样是错的)。
        const Vb6Type ltE = inferExprType(*node.left);
        const Vb6Type rtE = inferExprType(*node.right);
        const bool wideUE = (ltE == Vb6Type::ULongLong || rtE == Vb6Type::ULongLong);
        const bool wideUE32 = !wideUE && (ltE == Vb6Type::ULong || rtE == Vb6Type::ULong);
        auto castBitwise = [&](const std::string& cExpr, const Expr* astExpr) -> std::string {
            if (wideUE || wideUE32) {
                const char* ctE = wideUE ? "uint64_t" : "uint32_t";
                return "((" + std::string(ctE) + ")(" + cExpr + "))";
            }
            if (isVariantSlot(cExpr, nullptr)) return "vb6_VariantToLong(" + cExpr + ")";  // P1.3: ast 不可得 (lambda 形参)
            if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                std::string lower = ident.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownVariantVars_.count(lower)) return "vb6_VariantToLong(" + cExpr + ")";
            }
            return "(int32_t)(" + cExpr + ")";
        };
        lastExpr_ = "(~(" + castBitwise(left, node.left.get()) + " ^ " + castBitwise(right, node.right.get()) + "))";
        return;
    }

    // Fix 039: VB6 Imp → (~a | b), cast to int32_t for non-integer operands
    if (node.op == BinaryOp::Imp) {
        // ai/032: 无符号档按位宽收口 (同上面 Eqv / 下面 And/Or/Xor)
        const Vb6Type ltI = inferExprType(*node.left);
        const Vb6Type rtI = inferExprType(*node.right);
        const bool wideUI = (ltI == Vb6Type::ULongLong || rtI == Vb6Type::ULongLong);
        const bool wideUI32 = !wideUI && (ltI == Vb6Type::ULong || rtI == Vb6Type::ULong);
        auto castBitwise = [&](const std::string& cExpr, const Expr* astExpr) -> std::string {
            if (wideUI || wideUI32) {
                const char* ctI = wideUI ? "uint64_t" : "uint32_t";
                return "((" + std::string(ctI) + ")(" + cExpr + "))";
            }
            if (isVariantSlot(cExpr, nullptr)) return "vb6_VariantToLong(" + cExpr + ")";  // P1.3: ast 不可得 (lambda 形参)
            if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                std::string lower = ident.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownVariantVars_.count(lower)) return "vb6_VariantToLong(" + cExpr + ")";
            }
            return "(int32_t)(" + cExpr + ")";
        };
        lastExpr_ = "((~" + castBitwise(left, node.left.get()) + ") | " + castBitwise(right, node.right.get()) + ")";
        return;
    }

    // Like运算: VB6 Like → vb6_Like
    if (node.op == BinaryOp::Like) {
        // §11.262 (第二百八十刀): 任一侧可能是 Null（Null 字面量 / Variant 槽 / 同族 V 出口）
        // ⇒ 走 vb6_LikeNullV（Null 进 Null 出）。真机 P296 A1/A2/A3 = `Null/0`；
        // 非 Null 路径（A4/A10）仍走下面既有的 vb6_Like / vb6_LikeX，一字未动。
        // 判据与类型 oracle 共用 likeOperandMayNull 一处；另一侧若不是槽就按 CStr 口径装箱
        // （`1 Like Null` 的 1 也要按真值档进 VARIANT）。
        if (likeOperandMayNull(node.left.get()) || likeOperandMayNull(node.right.get())) {
            auto likeBoxSide = [&](Expr* e, const std::string& txt) -> std::string {
                if (likeOperandMayNull(e)) return txt;
                return "vb6_VariantFromValue(" + wrapToBSTR(txt, *e) + ")";
            };
            const std::string lb = likeBoxSide(node.left.get(), left);
            const std::string rb = likeBoxSide(node.right.get(), right);
            lastExpr_ = "vb6_LikeNullV(" + lb + ", " + rb + ", "
                        + (optionCompareText_ ? "1" : "0") + ")";
            return;
        }
        // 账 §56.40: 两个形参都是 BSTR —— Variant 操作数整只 vb6_VARIANT 结构体
        // 递进去 = C2440 (PhotoDemon Evaluator.c 474:
        // vb6_Like(vb6_Evaluator_Eval(l), vb6_Evaluator_Eval(r)))。按上下文拆箱。
        // <vbeclipse>: Option Compare Text 模块里 Like 的大小写与字符区间都按文本形
        // §11.236 (第二百五十四刀): 非字符串操作数要按 CStr 折成串再比 —— 真机 P375:
        // `1 Like "1"` True、`True Like "True"` True、`"1" Like 1` True。
        // 旧发码把 int/Boolean 直接交给 BSTR 形参 (运行期 0xC0000005)。
        std::string ls = toStringIfVariant(left, node.left.get());
        std::string rs = toStringIfVariant(right, node.right.get());
        // toStringIfVariant 改写过 = 它现造了一枚 BSTR (Variant → VariantToString)；
        // 那枚本来就归本站, 不能再交给 wrapToBSTR 折二遍。
        const bool lFresh = (ls != left);
        const bool rFresh = (rs != right);
        std::string lw = lFresh ? ls : wrapToBSTR(ls, *node.left);
        std::string rw = rFresh ? rs : wrapToBSTR(rs, *node.right);
        const bool ownL = lFresh || (lw != ls);
        const bool ownR = rFresh || (rw != rs);
        if (ownL || ownR) {
            // 现造的临时串交给 vb6_LikeX 收 (每次调用漏一枚就不是可接受的形状)。
            lastExpr_ = std::string("vb6_LikeX(") + lw + ", " + rw + ", "
                        + (optionCompareText_ ? "1" : "0") + ", "
                        + (ownL ? "1" : "0") + ", " + (ownR ? "1" : "0") + ")";
            return;
        }
        lastExpr_ = std::string("vb6_Like") + (optionCompareText_ ? "C" : "")
                    + "(" + ls + ", " + rs
                    + (optionCompareText_ ? ", 1" : "") + ")";
        return;
    }

    // P24-07: 字符串比较运算 — BSTR不能用==做指针比较, 需用vb6_StrCmp
    if (node.op == BinaryOp::Eq || node.op == BinaryOp::Neq ||
        node.op == BinaryOp::Lt || node.op == BinaryOp::Gt ||
        node.op == BinaryOp::Le || node.op == BinaryOp::Ge) {
        Vb6Type lt = inferExprType(*node.left);
        Vb6Type rt = inferExprType(*node.right);
        // §11.190 (第二百零七刀): Date 与 String 相比 —— VB6 把**文本折成日期序列**再比数值。
        // 改前两侧都被 wrapToBSTR 折成字符串, 发成 vb6_StrCmp(vb6_CStrDate(d), "…"): 比的
        // 是**格式化后的文本**, 于是真机 `.temp/k207p/p248.txt` 的 Y2 (相等) 答 0、Y3 (小于)
        // 答 0、Y7 (与当天正午比) 答 1 —— 三条静默错值 (Y1/Y4 只是 lexicographic 恰好对)。
        // 文本侧用 vb6_DateVal (账 #417 的唯一日期解析入口, 解析不了就抛 13), 数值侧原样。
        bool lDate190 = (lt == Vb6Type::Date);
        bool rDate190 = (rt == Vb6Type::Date);
        // 「这格是 Date 吗」不能只问 inferExprType: 数组元素 (`q(0)`) 那一形答 Variant,
        // 于是一条腿漏掉 (真机 Y3 改前/改后都答 0)。元素档仍然只问既有那两张表:
        // 裸名数组问 arrayElemTypes_, UDT 成员问 inferUdtFieldVb6Type (它同时给 isArray)。
        auto isDateOperand190 = [&](Expr* e) -> bool {
            if (!e) return false;
            if (inferExprType(*e) == Vb6Type::Date) return true;
            if (e->kind == ASTNodeKind::IndexOrCallExpr) {
                const auto& ic = static_cast<const IndexOrCallExpr&>(*e);
                if (ic.callee && ic.callee->kind == ASTNodeKind::IdentifierExpr) {
                    auto it = arrayElemTypes_.find(Symbol::toLower(
                        static_cast<const IdentifierExpr&>(*ic.callee).name));
                    return it != arrayElemTypes_.end() && it->second == Vb6Type::Date;
                }
                if (ic.callee && (ic.callee->kind == ASTNodeKind::MemberAccessExpr
                                  || ic.callee->kind == ASTNodeKind::WithMemberExpr)) {
                    bool isArr190 = false;
                    return inferUdtFieldVb6Type(ic.callee.get(), &isArr190) == Vb6Type::Date
                           && isArr190;
                }
                return false;
            }
            if (e->kind == ASTNodeKind::MemberAccessExpr
                || e->kind == ASTNodeKind::WithMemberExpr) {
                bool isArr190 = false;
                return inferUdtFieldVb6Type(e, &isArr190) == Vb6Type::Date && !isArr190;
            }
            return false;
        };
        if (!lDate190) lDate190 = isDateOperand190(node.left.get());
        if (!rDate190) rDate190 = isDateOperand190(node.right.get());
        bool lStr190 = (lt == Vb6Type::String);
        bool rStr190 = (rt == Vb6Type::String);
        if ((lDate190 && rStr190) || (lStr190 && rDate190)) {
            std::string dl190 = lStr190 ? ("vb6_DateVal(" + left + ")") : left;
            std::string dr190 = rStr190 ? ("vb6_DateVal(" + right + ")") : right;
            lastExpr_ = "(-((" + dl190 + ") " + mapBinaryOp(node.op) + " (" + dr190 + ")))";
            return;
        }
        if (lt == Vb6Type::String || rt == Vb6Type::String) {
            // 两侧都需要是BSTR: 非BSTR端用wrapToBSTR转换。
            // 账 #305 第356刀: 光问 inferExprType 不够 —— `Select Case VarType(v): Case vbString`
            // 会把局部 Variant `v` 的推断**收窄成 String**, 但 `Left(v, 2)` 仍发**返回 VARIANT 的
            // V-重载** `vb6_LeftV(...)` (按声明档选的)。旧判据 `lt != String` 为假 ⇒ 不 wrap ⇒
            // `vb6_StrCmpL(vb6_LeftV(...), ...)` 把 vb6_VARIANT 递进 `const wchar_t*` ⇒ cl C2440
            // (真 ComCtlsDemo UpDown.c:2506; 内置函数版, 与 §11.207/第二百零七刀同族)。
            // 不能只改判据再调 wrapToBSTR: 它对 `vb6_LeftV` 会被 isBstrReturningCall 误当 BSTR
            // 原样返回 (真产物实测)。正解 = 发码文本是 VARIANT 载体 (`cExprIsVariantCarrier`, 认
            // vb6_LeftV/vb6_MidV 等) 时**显式** vb6_CStr (形参即 vb6_VARIANT; 对 VARIANT 载体即
            // _Generic identity 后的 vb6_CStr(<VARIANT>)), 与 inferExprType 答 Variant 那条同形。
            // 只在「推断 String 且发码确是 VARIANT 载体」这一窄形追加; 正常 BSTR 端 carrier=0 ⇒ 不动。
            if (lt != Vb6Type::String) {
                left = wrapToBSTR(left, *node.left);
            } else if (cExprIsVariantCarrier(left)) {
                left = "vb6_CStr(" + left + ")";
            }
            if (rt != Vb6Type::String) {
                right = wrapToBSTR(right, *node.right);
            } else if (cExprIsVariantCarrier(right)) {
                right = "vb6_CStr(" + right + ")";
            }
            if (rt != Vb6Type::String) right = wrapToBSTR(right, *node.right);
            std::string cmpOp;
            switch (node.op) {
                case BinaryOp::Eq:       cmpOp = "== 0"; break;
                case BinaryOp::Neq:    cmpOp = "!= 0"; break;
                case BinaryOp::Lt:        cmpOp = "< 0";  break;
                case BinaryOp::Gt:     cmpOp = "> 0";  break;
                case BinaryOp::Le:   cmpOp = "<= 0"; break;
                case BinaryOp::Ge:cmpOp = ">= 0"; break;
                default: cmpOp = "== 0"; break;
            }
            // <vbeclipse>: 本模块 Option Compare Text ⇒ 走恒文本入口 vb6_StrCmpT
            // (VB6 的比较模式是按模块的编译期属性, 不能靠进程唯一的全局)
            // §11.233 (第二百五十一刀): 二元那一档改走 vb6_StrCmpL —— 按真实长度比,
            // 内嵌 NUL 不当串尾 (真机 P364b: `"a" = "a" & Chr$(0)` False)。
            // Text 那一档维持 vb6_StrCmpT (NUL 下的文本口径未量, 不顺手改)。
            lastExpr_ = "(-(vb6_StrCmp" + std::string(optionCompareText_ ? "T" : "L")
                        + "(" + left + ", " + right + ") " + cmpOp + "))";
            return;
        }
    }

    // Fix 158n: BinaryOp::Is 的 Variant 操作数 — `Is` 映射为 C `==`, 直接比较
    // vb6_VARIANT 结构体 → C2088. 三种形态均需改写:
    //   1. VBFlexGrid.ctl FindTag `If Buffer Is Value` (两操作数均 As Variant,
    //      VT=vbObject 分支) → vb6_VarCmpEq(&Buffer, &Value)
    //   2. VBFlexGrid.ctl `If Value Is Nothing` / `If Not Value Is Nothing`
    //      (Value As Variant, Nothing→NULL) → vb6_IsNothing(vb6_VariantToObject(&Value))
    //   3. 变体 vs 其它标量 → vb6_VarCmpLongEq(取值契形参)
    // 普通对象/指针 Is (void* <=> NULL) 不满足 varLike, 保持原样, 不受影响.
    if (node.op == BinaryOp::Is) {
        // 账 #305 §B187 装箱腿的读者③: `Is` 落的是 C `==`, 两侧得在**同一档**才答得出
        // 对象同一性。泛对象槽里现在装的可能是包装器 (vb6_ComObject*, 见 Set 那一站的
        // 装箱腿 / Fix 179a) 而 typed 变量那侧是裸实例 —— 不剥就是 `If o Is f` 恒假
        // (VB6 交真)。判据问 varHoldsComWrapper (唯一那张登记表), 只认裸变量名那一形,
        // 两侧各自独立剥 (都装箱时剥回同一裸实例, 照样相等)。
        // 账 §52: `Not <控件> Is Nothing` —— `Is` 比的是**对象同一性**, 不触发默认
        // 成员, 所以裸控件名在这一格是"控件对象"而不是"控件默认属性值"。发码以前
        // 把裸名原样交出去 ⇒ `HotkeyManager == NULL` (整编 C2065: FormMain.c:2455
        // 的 `If (Not HotkeyManager Is Nothing) Then HotkeyManager.ReleaseResources`)。
        // 唯一出口仍是 ctrlObjectRefExpr (With 块 / 对象形参 / Set 右值那一答):
        // 设计期控件 → 句柄槽 (ListView/ImageList/Menu 各有各的拼法), 不手拼。
        // 局部变量同名时让局部赢 (与同一文件里 activeform 那条同一条闸)。
        auto ctrlOperand52 = [&](const Expr* ast, std::string& slotOut) {
            if (!ast || ast->kind != ASTNodeKind::IdentifierExpr) return;
            const auto& idC52 = static_cast<const IdentifierExpr&>(*ast);
            const std::string lowC52 = Symbol::toLower(idC52.name);
            if (knownLocalVars_.count(lowC52)) return;
            if (!knownFormControls_.count(lowC52)) return;
            slotOut = ctrlObjectRefExpr(lowC52, idC52.name);
        };
        ctrlOperand52(node.left.get(), left);
        ctrlOperand52(node.right.get(), right);
        if (varHoldsComWrapper(left))  left  = unwrapComVarExpr(left);
        if (varHoldsComWrapper(right)) right = unwrapComVarExpr(right);
        // 账 #305 第一百七十二刀 站C: 操作数是一枚 legacy 接口的**视图** (值结构体
        // `vb6_iface_<I> { vtbl; obj; }`) 时 `Is` 不许落进 C 内置 `==` —— 结构体不能比
        // (实测 Ray.vbp RayTrace.c(114/210/223) 三发 C2088「"==": 对 struct 非法」)。
        // 同一性比的是 `.obj` 那一格: 它既是视图持有的裸实例指针，也是第一百七十一刀
        // `vb6_VariantFromProjectInstance` 按指针查身份用的同一格 ⇒ "是不是同一只" 只有一个答案。
        // `Is Nothing` 也就是 `.obj == NULL` (视图出厂就是 `{0}`，接管值时两格一起写)。
        // 认槽只问第一百六十五刀那位唯一主人（第二百四十八刀起走带名字那一问，再按形状定档）。
        {
            auto viewOperand172 = [&](const Expr* ast) -> bool {
                if (!ast || ast->kind != ASTNodeKind::IdentifierExpr) return false;
                const std::string nm172 = Symbol::toLower(
                    static_cast<const IdentifierExpr&>(*ast).name);
                // 账 #305 第二百四十八刀: 名册那一问只认「声明是 `As <接口>`」，答不出这一枚
                //   槽的 C 到底是**legacy 值结构体** vb6_iface_<I> { vtbl; obj; } 还是
                //   **新式薄指针** vb6_ivref_<I>* —— 两套同名的接口都在同一张 knownIfaceVars_ 里
                //   (形参只往那一张写, knownIvrefVars_ 没有形参那一档)。于是 `Is` 对一枚新式
                //   接口槽发了 `.obj`, 而 vb6_ivref_<I> 只有 `vt` 一格 ⇒ cl C2039。
                //   实测 ComCtlsDemo Builds/ListView/ListView.ctl:5198
                //   `If This Is Nothing Then` (形参 ByVal This As ISubclass, C 侧
                //   vb6_ivref_ISubclass* This, 而该结构只有 vt 一格) ⇒ ListView.c:7751
                //   `"obj": 不是 "vb6_ivref_ISubclass" 的成员`。
                //   判据改问**形状**而不是名册: 名字落 legacy 那一问之后, 再用新式那位主人
                //   ivrefCType 按接口名问一次 —— 非空 = 这一档是指针, 没有 .obj 可谈,
                //   交回 false 让 `Is` 落 C 内置 `==` (指针判空, 正是这一问的答案)。
                const std::string ifaceNm248 = slotLegacyIfaceViewName(nm172);
                if (ifaceNm248.empty()) return false;
                return ivrefCType(ifaceNm248).empty();
            };
            auto isNothing172 = [](const std::string& s) -> bool {
                std::string t2 = s;
                while (t2.size() >= 2 && t2.front() == '(' && t2.back() == ')')
                    t2 = t2.substr(1, t2.size() - 2);
                return t2 == "NULL" || t2 == "0";
            };
            const bool lv172 = viewOperand172(node.left.get());
            const bool rv172 = viewOperand172(node.right.get());
            if (lv172 && rv172) {
                lastExpr_ = "((" + left + ").obj == (" + right + ").obj)";
                return;
            }
            if (lv172 && isNothing172(right)) {
                lastExpr_ = "((" + left + ").obj == NULL)";
                return;
            }
            if (rv172 && isNothing172(left)) {
                lastExpr_ = "((" + right + ").obj == NULL)";
                return;
            }
        }
        auto varLike158n = [&](const std::string& c, Expr* ast) -> bool {
            // Fix <vbeclipse> rev6: `Property Get Foo() As <工程类>` 的返回变量
            // (**vb6_cls_X\* 类型**) 不是 Variant, 尽管 cExprIsVariant /
            // isDefinitelyVariantExpr 都会说它是 —— 因为 resolveTypeOrDefault 把
            // `As <类名>` 折成了 Variant (类名只留在 typeRefName, 见 MEMORY)。
            // 后果: `If ActivePerspective Is Nothing` 生成
            //   vb6_IsNothing(vb6_VariantToObject(&vb6_ret_ActivePerspective))
            // 把裸类指针当 vb6_VARIANT* 读 → vt 字段是指针低 2 字节 (非 0) →
            // 返回 NULL → IsNothing 判**真** → 抛 "No active perspective!"
            // (实测 play78.exe: ucPerspective.ctl 的 Property Get ActivePerspective)。
            // currentReturnCType_ 是权威 (发定义那侧用它)。
            std::string ct158n = c;
            while (ct158n.size() >= 2 && ct158n.front() == '(' && ct158n.back() == ')')
                ct158n = ct158n.substr(1, ct158n.size() - 2);
            if (!currentReturnVar_.empty() && ct158n == currentReturnVar_
                && currentReturnCType_.compare(0, 8, "vb6_cls_") == 0) {
                return false;
            }
            if (isVariantSlot(c, nullptr)) return true;  // P1.3: ast 不可得 (lambda 形参)
            if (!ast) return false;
            if (ast->kind == ASTNodeKind::IdentifierExpr) {
                // 局部/形参标识符: knownVariantVars_ 只在 `As Variant` 声明时登记
                // (cgen_localdecl 172 / cgen_decl_func 112), 类/接口成员不会误入 →
                // 直接信 isDefinitelyVariantExpr, 不套类门 (否则 As Variant 形参
                // 若另有类符号登记, 会误回对象路径 → C2088).
                return isDefinitelyVariantExpr(*ast);
            }
            if (isDefinitelyVariantExpr(*ast)) {
                // Fix 158p: 类/COM 接口成员 (VBFlexGrid.ctl `Private VBFlexGridFlexDataSource
                // As IVBFlexDataSource`) 被符号表误注册为 Variant 时, inferClassTypeOfExpr
                // 非空 → 实为对象指针, `Is Nothing` 应走 (X == NULL). 否则 158n 会把
                // 对象取址塞进 vb6_VARIANT 临时变量 → C2440.
                if (!inferClassTypeOfExpr(*ast).empty()) return false;
                return true;
            }
            return false;
        };
        auto isNothingSentinel158n = [](const std::string& s) -> bool {
            std::string t = s;
            while (t.size() >= 2 && t.front() == '(' && t.back() == ')')
                t = t.substr(1, t.size() - 2);
            return t == "NULL" || t == "0";
        };
        auto simpIdent158n = [](const std::string& s) -> bool {
            if (s.empty()) return false;
            if (!(std::isalpha(static_cast<unsigned char>(s[0])) || s[0] == '_')) return false;
            for (char c : s) {
                if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_' && c != '.') return false;
            }
            return true;
        };
        // Fix 196: 裸 `vb6_VARIANT tmp = X;` 对标量 (vb6_ComGetIntProp→int32_t,
        // cHeartbeat `If Not oClient.Heartbeat Is Nothing`) 与类指针 (cSSE
        // `(*Client)`) 触发 C2440. 统一 vb6_VariantFromValue 包装: _Generic 下
        // 已是 VARIANT 的表达式恒等直传 (Fix 158u 场景不受影响), 标量/指针自动
        // 包装; 裸 vb6_ComCall( 结果是 VARIANT*, 须走 VariantFromComResult
        // 解引用 (与 Fix 132 同规则).
        auto wrapVariantRvalue196 = [&](const std::string& e) -> std::string {
            // b954: 顶层是 COM 调用（返回堆上 VARIANT*）时必须包
            // vb6_VariantFromComResult——即使实参里已经嵌套了别的
            // vb6_VariantFromComResult（如 RowBookmark(RowContaining(x))），
            // 旧逻辑用子串匹配会误判成“已包过”，把 void* 直接塞进 vb6_VARIANT。
            if (e.rfind("vb6_ComCall(", 0) == 0 || e.rfind("vb6_ComCallByDispid(", 0) == 0)
                return "vb6_VariantFromComResult(" + e + ")";
            if (e.rfind("vb6_VariantFromComResult(", 0) == 0
                || e.rfind("vb6_VariantFromValue(", 0) == 0)
                return e;
            if (e.find("vb6_VariantFromComResult(") != std::string::npos
                || e.find("vb6_VariantFromValue(") != std::string::npos)
                return e;
            return "vb6_VariantFromValue(" + e + ")";
        };
        // Variant 表达式的取址: 左值标识符/成员/VB6_SA_AT(...) 直接 &,
        // 其余 rvalue (vb6_VariantFromComResult 等) 用临时变量存上再取址.
        // 账 #238: 裸名字那一形还要问"它是不是 vb6_VARIANT 那份存储" (判据在一处)。
        auto variantAddr158n = [&](const std::string& s, Expr* ast) -> std::string {
            std::string t = s;
            while (t.size() >= 2 && t.front() == '(' && t.back() == ')')
                t = t.substr(1, t.size() - 2);
            // Fix <vbeclipse>: 枚举常量 (vb6_enum_eMsgWhen_MSG_BEFORE) 被当作
            // Variant 比较左值取址 → C2101 "常量上的&" (MagneticWnd.ctl
            // `eMsgWhen.MSG_BEFORE = When`, 枚举成员无 constIntValue 时以
            // vb6_enum_<Mod>_<Member> 裸名发出)。isConstIdent 只认 #define 宏,
            // 认不出 vb6_enum_*. 枚举成员不可取址, 也不能当 vb6_VARIANT* 传
            // (vb6_VarCmpLongEq(vb6_VARIANT*, int32_t)), 构造可寻址的
            // vb6_VARIANT 临时变量 (同下方 rvalue 通道的 _vcmp_N 模式).
            if (t.rfind("vb6_enum_", 0) == 0) {
                std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++);
                c_.emitLine("vb6_VARIANT " + tmp + " = vb6_VariantLong(" + s + ");");
                return "&" + tmp;
            }
            if (simpIdent158n(t) && !isConstIdent(t) && cmpOperandMayTakeAddr(t, ast)) return "&" + s;
            if (t.rfind("VB6_SA_AT(", 0) == 0) return "&" + s;
            // Fix 158u: Variant 比较左值语义落在 COM 对象指针成员 (me->VBFlexGrid
            // FlexDataSource 等 union 成员, 声类型 ComIface*/void*) 时, 裸 `vb6_VARIANT
            // tmp = me->X;` 触发 C2440 (无法从 ComIface* 转换到 vb6_VARIANT).
            // 包 vb6_VariantFromValue → 对指针走 vb6_VariantObject(VT_DISPATCH),
            // 对已是 Variant 的 rvalue (vb6_VariantFromComResult 等, 无 "->") 保持直拷.
            if (t.find("->") != std::string::npos) {
                std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++);
                c_.emitLine("vb6_VARIANT " + tmp + " = vb6_VariantFromValue(" + s + ");");
                return "&" + tmp;
            }
            std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++);
            c_.emitLine("vb6_VARIANT " + tmp + " = " + wrapVariantRvalue196(s) + ";");
            return "&" + tmp;
        };
        bool lv158n = varLike158n(left, node.left.get());
        bool rv158n = varLike158n(right, node.right.get());
        if (lv158n || rv158n) {
            if (lv158n && rv158n) {
                // Fix: 两侧都是 Variant 时也必须按**对象同一性**比 —— VB6 的 `Is`
                // 问的是"两个对象引用是否同一只"。旧发码走 vb6_VarCmpEq(值比较),
                // 而它对非同串档会退化成
                //   vb6_VarToDouble_internal(a) == vb6_VarToDouble_internal(b)
                // 空串 → 0.0、对象 → 0.0 ⇒ **恒等**。
                // 实测代价: ComCtlsDemo/Builds/CoolBar/CbrBand.cls
                //   Public Property Set Tag(ByVal Value As Variant)
                //     If Value Is ShadowCoolBar Then Err.Raise 35700 ...
                // 右侧工程类调用被折成 Variant ⇒ 走的就是这一支 ⇒ 空串与 CoolBar
                // "相等" ⇒ Err.Raise 35700 ⇒ 设计期 band 重放整只进程退出。
                // 取 `两边都是对象 且 对象指针相等` (VB6 里 `Is` 的非对象操作数本是
                // 编译期错误; 这里退化为 false, 安全侧)。
                std::string la = variantAddr158n(left, node.left.get());
                std::string ra = variantAddr158n(right, node.right.get());
                lastExpr_ = "(vb6_IsObject(*(" + la + ")) && vb6_IsObject(*(" + ra
                          + ")) && (void*)vb6_VariantToObject(" + la
                          + ") == (void*)vb6_VariantToObject(" + ra + "))";
            } else if (lv158n && isNothingSentinel158n(right)) {
                // P3 缺口③ (§D 已修复条): `Array(...) Is Nothing` —— VB6 实测 **424
                // Object required** (`.build/vb6base/READINGS.md` P3 表 A/E/I/J/K/L),
                // 而不是 True。判据只看运行期 vt 的阵列位, 非阵列档与改前逐字同义。
                lastExpr_ = "vb6_VariantIsNothingChecked(" + variantAddr158n(left, node.left.get()) + ")";
            } else if (rv158n && isNothingSentinel158n(left)) {
                lastExpr_ = "vb6_VariantIsNothingChecked(" + variantAddr158n(right, node.right.get()) + ")";
            } else if (lv158n) {
                // Fix: `<Variant> Is <对象/指针>` —— VB6 的 `Is` 问的是**对象同一性**
                // (指针相等), 不是值相等。旧发码
                //   vb6_VarCmpLongEq(&v, (int32_t)(other))
                // 有两处硬伤: (a) 把对象指针截成 int32 再按值比较 (x64/gc 下必错);
                // (b) vb6_VarCmp 会把对象转成它的默认值 — 于是**空串 Variant 与
                // 对象指针"相等"**。实测代价: ComCtlsDemo/Builds/CoolBar/CbrBand.cls:96
                //   Public Property Set Tag(ByVal Value As Variant)
                //     If Value Is ShadowCoolBar Then Err.Raise 35700 ...
                // 设计期 band 重放走 `.Tag = InitBands(i).Tag`(空串) 时误判"是
                // ShadowCoolBar" ⇒ Err.Raise 35700 ⇒ 未处理错误, 整只进程退出。
                // 现按 `IsObject(v) && 两边对象指针相等` 发 (VB6 里 `Is` 非对象操作数
                // 是编译期错误, 这里退化为 false —— 安全侧)。
                std::string la = variantAddr158n(left, node.left.get());
                lastExpr_ = "(vb6_IsObject(*(" + la + ")) && (void*)vb6_VariantToObject(" + la
                          + ") == (void*)(" + right + "))";
            } else {
                std::string ra = variantAddr158n(right, node.right.get());
                lastExpr_ = "(vb6_IsObject(*(" + ra + ")) && (void*)vb6_VariantToObject(" + ra
                          + ") == (void*)(" + left + "))";
            }
            return;
        }
    }

    // P24-Bug2: Variant比较运算 — vb6_VARIANT不能用C内置比较运算符
    if (node.op == BinaryOp::Eq || node.op == BinaryOp::Neq ||
        node.op == BinaryOp::Lt || node.op == BinaryOp::Gt ||
        node.op == BinaryOp::Le || node.op == BinaryOp::Ge) {
        Vb6Type lt = inferExprType(*node.left);
        Vb6Type rt = inferExprType(*node.right);
        // P25: inferExprType对后期绑定COM属性返回Variant, 但实际代码生成的是类型化getter
        // 修正类型以避免对rvalue取地址或选择错误的比较函数
        if (lt == Vb6Type::Variant) {
            if (left.find("vb6_ComGetIntProp") == 0 || left.find("vb6_ComVtableGetInt") == 0) lt = Vb6Type::Long;
            else if (left.find("vb6_ComGetDoubleProp") == 0 || left.find("vb6_ComVtableGetDouble") == 0) lt = Vb6Type::Double;
            else if (left.find("vb6_ComGetStringProp") == 0) lt = Vb6Type::String;
            else if (left.find("vb6_ComGetObjectProp") == 0) lt = Vb6Type::Object;
        }
        if (rt == Vb6Type::Variant) {
            if (right.find("vb6_ComGetIntProp") == 0 || right.find("vb6_ComVtableGetInt") == 0) rt = Vb6Type::Long;
            else if (right.find("vb6_ComGetDoubleProp") == 0 || right.find("vb6_ComVtableGetDouble") == 0) rt = Vb6Type::Double;
            else if (right.find("vb6_ComGetStringProp") == 0) rt = Vb6Type::String;
            else if (right.find("vb6_ComGetObjectProp") == 0) rt = Vb6Type::Object;
        }
        // Fix 110aa: 与上面相反方向的修正 — inferExprType 给出具体类型, 但**实际发射
        // 的 C 表达式**是 Variant 值 (vb6_VariantEmpty() / vb6_VariantFromComResult(...)
        // / vb6_CallByName(...) 等). 此时原生 C 比较作用于结构体 → C2088
        // ("==" 对于 struct 非法). 按 C 表达式判定, 把该侧提升为 Variant 走
        // vb6_VarCmp* 通道. Charts 2020 ucProgressCircular.ctl:949
        //   If hBrush = 0 Or Count = 0            (Count = 隐式 Variant 局部)
        //   → (vb6_VariantEmpty() == 0) C2088.
        // 类型化 getter (vb6_ComGetIntProp 等) 不在 cExprIsVariant 前缀表内, 不受影响.
        // Fix 158m: inferExprType 对某些 Variant 表达式误报具体类型 (Variant 形参
        // VBFlexGrid.ctl `If Value Is Nothing`、Variant() 数组元素 VTableHandle.bas
        // `If VTableIPAO(0) = 0`), 直接 C 比较 vb6_VARIANT 结构体 → C2088. 用
        // isDefinitelyVariantExpr (AST 语义表: knownVariantVars_/符号表 Variant 返回)
        // 补充升级; 对上面的类型化 getter 返回 false, 不会回滚 P25 的降级修正.
        auto isVariantOperand158m = [&](const std::string& c, Expr* ast) -> bool {
            if (isVariantSlot(c, nullptr)) return true;
            // P2 (A4): 升级成 vb6_VarCmp* 的前提是「C 值确实是整只槽」——
            // 数组本体不是槽, 由 variantOperandAST 的 !isArr 排除。
            return ast && variantOperandAST(ast);
        };
        if (lt != Vb6Type::Variant && isVariantOperand158m(left, node.left.get())) lt = Vb6Type::Variant;
        if (rt != Vb6Type::Variant && isVariantOperand158m(right, node.right.get())) rt = Vb6Type::Variant;
        // Bug #2 fix: also check knownLongVars_/knownLongPtrVars_ for simple variable names
        // because inferExprType may return Variant for optional params or out-of-scope variables
        auto isSimpleIdent = [](const std::string& s) -> bool {
            if (s.empty()) return false;
            if (!(std::isalpha(static_cast<unsigned char>(s[0])) || s[0] == '_')) return false;
            for (char c : s) { if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') return false; }
            return true;
        };
        if (lt == Vb6Type::Variant && isSimpleIdent(left)) {
            std::string lower = left;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (knownLongPtrVars_.count(lower)) lt = Vb6Type::LongPtr;
            else if (knownLongVars_.count(lower)) lt = Vb6Type::Long;
        }
        if (rt == Vb6Type::Variant && isSimpleIdent(right)) {
            std::string lower = right;
            std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
            if (knownLongPtrVars_.count(lower)) rt = Vb6Type::LongPtr;
            else if (knownLongVars_.count(lower)) rt = Vb6Type::Long;
        }
        // Bug #2 fix: LongPtr (intptr_t) comparisons should use direct C operators
        // instead of VarCmpLong which treats the operand as vb6_VARIANT*
        // Fix 158o: 若某侧经 158m 提升为 Variant (C 表达式确实是 vb6_VARIANT 结构体,
        // 如 LongPtr 数组误发成 VB6_SA_AT(vb6_VARIANT,...)), 另一侧 LongPtr 仍不能裸
        // `==` (C2088 结构体比较). 双侧 LongPtr 才可直接比较; 混合态交给下方 Variant 块,
        // 其中 LongPtr 侧按标量经 scalarArg 传给 VarCmpLong (VTableHandle.bas
        // `If VTableIPAO(0) = NULL_PTR`, NULL_PTR=0).
        if ((lt == Vb6Type::LongPtr || rt == Vb6Type::LongPtr) && lt != Vb6Type::Variant && rt != Vb6Type::Variant) {
            std::string op;
            switch (node.op) {
                case BinaryOp::Eq:  op = "=="; break;
                case BinaryOp::Neq: op = "!="; break;
                case BinaryOp::Lt:  op = "<";  break;
                case BinaryOp::Gt:  op = ">";  break;
                case BinaryOp::Le:  op = "<="; break;
                case BinaryOp::Ge:  op = ">="; break;
                default: op = "=="; break;
            }
            // Fix 092v: LongPtr 关系比较同样产生 C 的 0/1 → 取负为 -1/0 (VB6 Boolean)
            lastExpr_ = "(-(" + left + " " + op + " " + right + "))";
            return;
        }
        if (lt == Vb6Type::Variant || rt == Vb6Type::Variant) {
            // 确定比较函数后缀
            std::string cmpFn;
            switch (node.op) {
                case BinaryOp::Eq:  cmpFn = "Eq";  break;
                case BinaryOp::Neq: cmpFn = "Ne";  break;
                case BinaryOp::Lt:  cmpFn = "Lt";  break;
                case BinaryOp::Gt:  cmpFn = "Gt";  break;
                case BinaryOp::Le:  cmpFn = "Le";  break;
                case BinaryOp::Ge:  cmpFn = "Ge";  break;
                default: cmpFn = "Eq"; break;
            }
            // Variant vs NonVariant: 使用VarCmpLong快捷函数
            // Fix 158m-2: 标量侧可能是 VB Nothing → NULL (void*) (VBFlexGrid.ctl
            // `If Value Is Nothing`), 直接传 VarCmpLongEq(vb6_VARIANT*, int32_t)
            // → C2440 (不能 void* → int). 裸 NULL 包 (int32_t)(...) 再传.
            auto scalarArg158m = [](const std::string& s, bool ptrWide = false) -> std::string {
                std::string t = s;
                while (t.size() >= 2 && t.front() == '(' && t.back() == ')')
                    t = t.substr(1, t.size() - 2);
                if (t.find("NULL") != std::string::npos)
                    return std::string(ptrWide ? "(intptr_t)(" : "(int32_t)(") + s + ")";
                return s;
            };
            if (lt == Vb6Type::Variant && rt != Vb6Type::Variant) {
                Vb6Type rActual = rt;
                // Fix 158o: LongPtr 侧也按标量处理 (Variant vs LongPtr 常量).
                if (rActual == Vb6Type::Long || rActual == Vb6Type::Integer || rActual == Vb6Type::Boolean || rActual == Vb6Type::LongPtr) {
                    /* b990: LongPtr 标量走指针宽比较 (vb6_VarCmpLongPtr*), 以前落
                       vb6_VarCmpLong*(int32_t) 在 x64 把完整 64 位句柄截成低 32 位. */
                    const bool rPtrWide990 = (rActual == Vb6Type::LongPtr);
                    const std::string cmpStem990 = rPtrWide990 ? "vb6_VarCmpLongPtr" : "vb6_VarCmpLong";
                    // P25: left可能是VARIANT rvalue(vb6_VariantFromComResult), 需要临时变量
                    // Fix 084aa: 常量宏 (#define) 不可取址 → 视为非左值走临时变量
                    // Fix <vbeclipse>: 枚举常量 (vb6_enum_*) 也是裸标识符但不可取址 —
                    // isConstIdent 只认 #define 宏, 认不出 vb6_enum_MsgWhen_MSG_BEFORE →
                    // `&vb6_enum_...` C2101 (MagneticWnd.ctl `eMsgWhen.MSG_BEFORE = When`)
                    bool leftIsLvalue = !left.empty() && (std::isalpha(static_cast<unsigned char>(left[0])) || left[0] == '_') && !isConstIdent(left) && left.rfind("vb6_enum_", 0) != 0;
                    if (leftIsLvalue) { for (char c : left) { if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') { leftIsLvalue = false; break; } } }
                    if (leftIsLvalue && cmpOperandMayTakeAddr(left, node.left.get())) {
                        lastExpr_ = "(" + cmpStem990 + cmpFn + "(&" + left + ", " + scalarArg158m(right, rPtrWide990) + "))";
                    } else {
                        std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++);
                        // Fix 024: left 被 inferExprType 误判为 Variant, 但实际标量 (LenB/Asc/int 等).
                        // 用 vb6_VariantFromValue 在编译期按实类型选择 variant 构造函数, 消除 C2440.
                        // Fix 132: 裸 COM 结果必须走 VariantFromComResult (见下方说明)。
                        std::string wrapL = ((left.find("vb6_ComCall(") != std::string::npos
                                              || left.find("vb6_ComCallByDispid(") != std::string::npos)
                                             && left.find("vb6_VariantFromComResult(") == std::string::npos)
                                            ? ("vb6_VariantFromComResult(" + left + ")") : ("vb6_VariantFromValue(" + left + ")");
                        c_.emitLine("vb6_VARIANT " + tmp + " = " + wrapL + ";");
                        lastExpr_ = "(" + cmpStem990 + cmpFn + "(&" + tmp + ", " + scalarArg158m(right, rPtrWide990) + "))";
                    }
                    return;
                }
            }
            if (rt == Vb6Type::Variant && lt != Vb6Type::Variant) {
                Vb6Type lActual = lt;
                if (lActual == Vb6Type::Long || lActual == Vb6Type::Integer || lActual == Vb6Type::Boolean || lActual == Vb6Type::LongPtr) {
                    const bool lPtrWide990 = (lActual == Vb6Type::LongPtr);
                    const std::string cmpStem990L = lPtrWide990 ? "vb6_VarCmpLongPtr" : "vb6_VarCmpLong";
                    // 反转比较方向: Long op Variant → Variant reverseOp Long
                    std::string revCmpFn;
                    switch (node.op) {
                        case BinaryOp::Lt: revCmpFn = "Gt"; break;
                        case BinaryOp::Gt: revCmpFn = "Lt"; break;
                        case BinaryOp::Le: revCmpFn = "Ge"; break;
                        case BinaryOp::Ge: revCmpFn = "Le"; break;
                        default: revCmpFn = cmpFn; break;  // Eq/Ne是对称的
                    }
                    // Fix 084aa: 常量宏不可取址 → 视为非左值
                    // Fix <vbeclipse>: 枚举常量 (vb6_enum_*) 同样不可取址 (对称于 493 行)
                    bool rightIsLvalue = !right.empty() && (std::isalpha(static_cast<unsigned char>(right[0])) || right[0] == '_') && !isConstIdent(right) && right.rfind("vb6_enum_", 0) != 0;
                    if (rightIsLvalue) { for (char c : right) { if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') { rightIsLvalue = false; break; } } }
                    if (rightIsLvalue && cmpOperandMayTakeAddr(right, node.right.get())) {
                        lastExpr_ = "(" + cmpStem990L + revCmpFn + "(&" + right + ", " + scalarArg158m(left, lPtrWide990) + "))";
                    } else {
                        std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++);
                        // Fix 024: right 被 inferExprType 误判为 Variant, 但实际标量. 用 FromValue 包装.
                        // Fix 132: 裸 COM 结果必须走 VariantFromComResult。
                        std::string wrapR = ((right.find("vb6_ComCall(") != std::string::npos
                                              || right.find("vb6_ComCallByDispid(") != std::string::npos)
                                             && right.find("vb6_VariantFromComResult(") == std::string::npos)
                                            ? ("vb6_VariantFromComResult(" + right + ")") : ("vb6_VariantFromValue(" + right + ")");
                        c_.emitLine("vb6_VARIANT " + tmp + " = " + wrapR + ";");
                        lastExpr_ = "(" + cmpStem990L + revCmpFn + "(&" + tmp + ", " + scalarArg158m(left, lPtrWide990) + "))";
                    }
                    return;
                }
            }
            // Variant vs Variant: 使用VarCmp函数
            // P25: 检测rvalue, 非左值需要存临时变量
            // Fix 084aa: 常量宏 (#define) 不可取址 → 视为非左值走临时变量
            auto isLvalue = [this](const std::string& s) -> bool {
                if (s.empty()) return false;
                if (isConstIdent(s)) return false;
                if (!(std::isalpha(static_cast<unsigned char>(s[0])) || s[0] == '_')) return false;
                for (char c : s) { if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') return false; }
                return true;
            };
            // Fix 132: 裸 COM 调用结果 (vb6_ComCall 返回 VARIANT*) 不能用
            // vb6_VariantFromValue 包装 —— 它按"值指针"解释 void* 得 VT_EMPTY,
            // 使 `If coll.Item(i) <= 0` 恒真 (TreeMaps 所有值被判 <=0 而写成 0.0001,
            // 蓝色梯度消失)。COM 结果必须走 vb6_VariantFromComResult 解引用。
            auto wrapOperand132 = [&](const std::string& e, Expr* ast) -> std::string {
                if (e.rfind("vb6_ComCall(", 0) == 0 || e.rfind("vb6_ComCallByDispid(", 0) == 0)
                    return "vb6_VariantFromComResult(" + e + ")";
                if (e.rfind("vb6_VariantFromComResult(", 0) == 0
                    || e.rfind("vb6_VariantFromValue(", 0) == 0)
                    return e;
                if ((e.find("vb6_ComCall(") != std::string::npos
                     || e.find("vb6_ComCallByDispid(") != std::string::npos)
                    && e.find("vb6_VariantFromComResult(") == std::string::npos)
                    return "vb6_VariantFromComResult(" + e + ")";
                if (e.find("vb6_VariantFromComResult(") != std::string::npos
                    || e.find("vb6_VariantFromValue(") != std::string::npos)
                    return e;
                // §11.191 (第二百零八刀): Date 侧必须装成 **VT_DATE**。旧法用 FromValue(_Generic)
                // 把 double 装成 VT_R8, RTL 就按「数值恒小于字符串」比 ⇒ 真机 Z1/Z2/Z8 全反。
                if (ast && inferExprType(*ast) == Vb6Type::Date)
                    return "vb6_VariantDate(" + e + ")";
                return "vb6_VariantFromValue(" + e + ")";
            };
            // 账 #238: 取址之前还要问"这个名字是不是 vb6_VARIANT 那份存储" —— 判据在一处
            // (CCodeGen::cmpOperandMayTakeAddr), 裸标识符的形状测试本身不够: `Dim d As Double`
            // 的地址当 vb6_VARIANT* 递进 RTL 会按 VARIANT 布局读一个 8 字节标量。
            std::string leftAddr = (isLvalue(left) && cmpOperandMayTakeAddr(left, node.left.get()))
                ? ("&" + left)
                : ([&]{ std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++); c_.emitLine("vb6_VARIANT " + tmp + " = " + wrapOperand132(left, node.left.get()) + ";"); return "&" + tmp; }());
            std::string rightAddr = (isLvalue(right) && cmpOperandMayTakeAddr(right, node.right.get()))
                ? ("&" + right)
                : ([&]{ std::string tmp = "_vcmp_" + std::to_string(vcmpCounter_++); c_.emitLine("vb6_VARIANT " + tmp + " = " + wrapOperand132(right, node.right.get()) + ";"); return "&" + tmp; }());
            lastExpr_ = "(vb6_VarCmp" + cmpFn + "(" + leftAddr + ", " + rightAddr + "))";
            return;
        }
    }

    // ucTreeView (2026-11-06): `X Is <晚绑定调用的结果>` —— 右侧发成 `vb6_ComCall(...)`,
    // 交回的是一枚**堆上 VARIANT*** (VT_DISPATCH, 里面装的是 vb6_ComObject 包装器),
    // 而左侧 X 是裸实例指针 (vb6_cls_Node*)。原样 `==` 是拿两种不同档的地址比 ⇒
    // **恒假**。实测 Node.cls 的单选段 (RecurCalcNodeCheckBox 的 4 条
    // `N Is TheNode.Childs(i)`) 全 eq=0 ⇒ 每次点选都把整组 Checked 清空。
    // 出口两档:
    //   · 堆 VARIANT 形态 (vb6_ComCall/ByDispid) ⇒ vb6_ComResultIdentity: 拆宿主包装 →
    //     拆工程类包装 (UnboxVb6Instance) → 交出裸实例, 顺手收回那枚堆块;
    //   · 已拆封的 object 视图 (vb6_ComCallObject / ComGetObjectProp) ⇒ 只拆工程类包装。
    // 非调用形态 (裸实例 / Nothing / 宿主对象) 逐字不变。
    if (node.op == BinaryOp::Is) {
        auto identIsOperand = [](const std::string& e) -> std::string {
            if (e.rfind("vb6_ComCall(", 0) == 0
                || e.rfind("vb6_ComCallByDispid(", 0) == 0)
                return "vb6_ComResultIdentity(" + e + ")";
            if (e.rfind("vb6_ComCallObject(", 0) == 0
                || e.rfind("vb6_ComCallObjectDefault(", 0) == 0
                || e.rfind("vb6_ComGetObjectProp(", 0) == 0)
                return "vb6_ComObjectUnbox(" + e + ")";
            return e;
        };
        left = identIsOperand(left);
        right = identIsOperand(right);
    }

    std::string op = mapBinaryOp(node.op);

    // Fix 039: VB6 And/Or/Xor are bitwise operators that require integer operands.
    // Cast to int32_t to handle double (from vb6_Pow) and pointer (BSTR, void*, SafeArray*)
    // operands. VB6 semantics: And/Or/Xor convert operands to Long before bitwise op.
    // Fix 039b: For Variant operands (knownVariantVars_ or cExprIsVariant), use
    // vb6_VariantToLong() instead of (int32_t)() cast, since VARIANT can't be cast to int.
    if (node.op == BinaryOp::And || node.op == BinaryOp::Or || node.op == BinaryOp::Xor) {
        // Fix 082: VBA7 LongPtr 字面量 (^ 后缀) 参与位运算时必须保持指针宽度.
        // LongPtr 是平台相关宽度 (32 位机 4 字节 / 64 位机 8 字节) -> intptr_t.
        // 一律 (int32_t) 截断会丢弃符号位:
        //   &H8000000000000000^ -> 0 (符号位被截掉),
        //   intptr_t 变量 -> 32 位 -> 再赋值回 intptr_t 时符号扩展 -> 结果错误.
        // (Common.bas: UnsignedAdd / UnsignedSub / Get_Wheel_Delta_wParam)
        // 无 LongPtr 字面量时保持原有 int32_t 行为不变.
        bool wide82 = false;
        for (const Expr* e82 : {node.left.get(), node.right.get()}) {
            if (e82 && e82->kind == ASTNodeKind::LiteralExpr &&
                static_cast<const LiteralExpr*>(e82)->literalKind == LiteralKind::LongPtr) {
                wide82 = true;
                break;
            }
        }
        // ai/032: 无符号档 (ULong/ULongLong) 参与 & | ^ —— 一律 (int32_t) 会截断,
        // ULongLong 的高 32 位整段丢掉 (实测 `u3 = (1 << 40) Or 255` 得 255),
        // ULong 的 bit31 会被当符号位。按档改用 uint32_t / uint64_t。
        // 两档的判据与 TypeSystem::bitwiseResult / inferExprType 一致 (结果类型那边
        // 由 promote 提高位宽, 这里是同一件事的"发码侧"一半)。
        const Vb6Type ltB = inferExprType(*node.left);
        const Vb6Type rtB = inferExprType(*node.right);
        const bool wideU64 = (ltB == Vb6Type::ULongLong || rtB == Vb6Type::ULongLong);
        const bool wideU32 = !wideU64 && (ltB == Vb6Type::ULong || rtB == Vb6Type::ULong);
        auto castBitwise = [&](const std::string& cExpr, const Expr* astExpr) -> std::string {
            if (wideU64 || wideU32) {
                const char* ctU = wideU64 ? "uint64_t" : "uint32_t";
                bool isVarU = isVariantSlot(cExpr, nullptr);  // P1.3: ast 不可得 (lambda 形参)
                if (!isVarU && astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                    auto& idU = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                    if (knownVariantVars_.count(Symbol::toLower(idU.name))) isVarU = true;
                }
                // Variant 提取走 LongPtr 版 (64 位档用 ToLong 会先截成 int32_t)
                if (isVarU) return "(" + std::string(ctU) + ")vb6_VariantToLongPtr(" + cExpr + ")";
                return "((" + std::string(ctU) + ")(" + cExpr + "))";
            }
            if (wide82) {
                // Variant 提取用 vb6_VariantToLongPtr (返回 intptr_t) 而非
                // vb6_VariantToLong (int32_t), 否则会先截断再拓宽.
                if (isVariantSlot(cExpr, nullptr)) return "vb6_VariantToLongPtr(" + cExpr + ")";  // P1.3: ast 不可得 (lambda 形参)
                if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                    auto& ident82 = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                    if (knownVariantVars_.count(Symbol::toLower(ident82.name))) {
                        return "vb6_VariantToLongPtr(" + cExpr + ")";
                    }
                }
                return "((intptr_t)(" + cExpr + "))";
            }
            if (isVariantSlot(cExpr, nullptr)) return "vb6_VariantToLong(" + cExpr + ")";  // P1.3: ast 不可得 (lambda 形参)
            // Fix 110m: 本函数返回变量 (vb6_ret_X, C 类型 vb6_VARIANT) 参与位运算.
            // VB6 中函数名即返回变量, 且返回值是 Variant —
            //   Function ARGB(...): ARGB = ARGB Or CLng(Red) * &H10000 Or ...
            // 里读 ARGB 得到 Variant. VARIANT 结构体不能直接做 | (C2440 "无法从
            // vb6_VARIANT 转换为 int32_t", 且会使外层 vb6_VariantBool 报 C2198).
            // (Charts 2020 ppProgressCircular.pag 550)
            if (!currentReturnVar_.empty() && cExpr == currentReturnVar_
                && currentReturnCType_ == "vb6_VARIANT") {
                return "vb6_VariantToLong(" + cExpr + ")";
            }
            if (astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                auto& ident = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                std::string lower = ident.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownVariantVars_.count(lower)) return "vb6_VariantToLong(" + cExpr + ")";
                if (currentProc_ && Symbol::toLower(currentProc_->name) == lower
                    && currentReturnCType_ == "vb6_VARIANT") {
                    return "vb6_VariantToLong(" + cExpr + ")";
                }
            }
            return "(int32_t)(" + cExpr + ")";
        };
        lastExpr_ = "(" + castBitwise(left, node.left.get()) + " " + op + " " + castBitwise(right, node.right.get()) + ")";
        return;
    }

    // Fix 086: 算术运算 (+,-,*) 的 Variant 操作数提取 — VARIANT 结构体不能直接
    // 参与 C 算术运算 (C2088). 用 vb6_VariantToLong 提取 (覆盖 ByRef Variant
    // 参数解引用 (*maxLen) 与 vb6_VariantArrayGet 等返回 Variant 的表达式).
    // 账 #305 §B145: 走到这里说明上面那条改道**没接管**这一对操作数（两侧都不是 Variant，
    // 或有一侧静态是 String）—— 那两种形状维持 Fix 086 的原样，逐字节未动。
    if (node.op == BinaryOp::Add || node.op == BinaryOp::Sub || node.op == BinaryOp::Mul) {
        auto extractVar86 = [&](std::string& cExpr, const Expr* astExpr) {
            if (isVariantOperand86(cExpr, astExpr)) {
                cExpr = "vb6_VariantToLong(" + cExpr + ")";
            }
        };
        extractVar86(left, node.left.get());
        extractVar86(right, node.right.get());
    }

    // Fix 108: 走到这里说明左右操作数都将按 C 原生运算符发射 (类型特化分支都未命中).
    // 无类型 COM 调用 (vb6_ComCall) 的静态 C 类型是 void* (指向 VARIANT),
    // 直接参与算术/关系运算会报 C2440 (void* 与 float/int 比较) 或 C2111
    // (指针 +/-). 实例: Charts 2020 ucChartBar GetMax
    //   `If M < m_Serie(i).Values(j) Then` → `M < vb6_ComCall(...)`
    // 这里补一次显式数值解包. 仅识别无类型形式, vb6_ComCallInt/Double/BSTR/
    // Object 前缀不同, 不受影响; `Is` (对象引用比较) 排除在外.
    if (node.op != BinaryOp::Is) {
        auto unwrapBareComCall108 = [](const std::string& cExpr) -> std::string {
            if (cExpr.compare(0, 12, "vb6_ComCall(") == 0
                || cExpr.compare(0, 20, "vb6_ComCallByDispid(") == 0
                || cExpr.compare(0, 15, "vb6_ComGetProp(") == 0) {
                return "vb6_VariantToDouble(vb6_VariantFromComResult(" + cExpr + "))";
            }
            return cExpr;
        };
        left = unwrapBareComCall108(left);
        right = unwrapBareComCall108(right);
    }

    // C3 扩展 (ai/032): 移位 `<<` / `>>`。
    //
    // 为什么不能直接发 C 的 `(a << b)`: 三处语义都与 VB.NET 不同, 且两处是 UB。
    //   1) 移位计数。VB.NET 把计数**屏蔽到左操作数位宽内** (Long 上 `1 << 32` 得 1),
    //      C 则对 计数 >= 位宽 是未定义行为 —— 变量计数时这是真会咬人的 (编译期
    //      优化可以把 UB 变成任意结果)。RTL 的 vb6_Shl/vb6_Shr* 在 64 位中间量上
    //      按 63 取模, 再经下面的"投回左操作数类型"截断, 对 8/16/32 位操作数得到的
    //      低位与"按自身位宽取模"完全一致。
    //   2) 有符号左移溢出。`&H80000000 << 1` 在 C 里是 int32 有符号溢出 UB, 在
    //      RTL 里按 uint64 位模式做完再截断, 结果是确定的。
    //   3) `>>` 的有符号性。VB.NET 对有符号整型的 >> 是**算术**右移 (符号扩展),
    //      对无符号整型 (Byte/UInteger/ULong/ULongLong) 是**逻辑**右移。C 的 >> 对
    //      有符号数是实现定义, 所以按左操作数的有符号性分别发 vb6_Shr / vb6_ShrU。
    // 结果类型 = 两操作数提升后的类型, 但窄整型抬到 32 位 (理由见下面 castBack 处);
    // 这样 inferExprType (走 promote) 与生成的 C 类型自洽, 上层 CStr/装箱/收窄检查
    // 不会看到意料外的宽度。
    if (node.op == BinaryOp::Shl || node.op == BinaryOp::Shr) {
        Vb6Type ltShift = inferExprType(*node.left);
        // Variant 操作数不能直接进 (int64_t) 强转 —— 先取数值面。VB6 字面/变量混进
        // Variant 的写法太常见, 漏这一步就是 C 编译错而不是运行期错。
        auto shiftOperand = [&](std::string cExpr, const Expr* astExpr) -> std::string {
            bool isVar = isVariantSlot(cExpr, nullptr);  // P1.3: ast 不可得 (lambda 形参)
            if (!isVar && astExpr && astExpr->kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<IdentifierExpr&>(const_cast<Expr&>(*astExpr));
                if (knownVariantVars_.count(Symbol::toLower(id.name))) isVar = true;
            }
            // 用 LongPtr 版提取器 (它认得 VT_I8/VT_UI8), 别用 ToLong 把 64 位砍成 32
            if (isVar) return "vb6_VariantToLongPtr(" + cExpr + ")";
            return cExpr;
        };
        std::string lhsShift = shiftOperand(left, node.left.get());
        std::string rhsShift = shiftOperand(right, node.right.get());

        bool lhsUnsigned = (ltShift == Vb6Type::Byte || ltShift == Vb6Type::UInteger
                            || ltShift == Vb6Type::ULong || ltShift == Vb6Type::ULongLong);
        std::string core;
        if (node.op == BinaryOp::Shl) {
            core = "vb6_Shl((int64_t)(" + lhsShift + "), (int64_t)(" + rhsShift + "))";
        } else if (lhsUnsigned) {
            core = "vb6_ShrU((uint64_t)(" + lhsShift + "), (int64_t)(" + rhsShift + "))";
        } else {
            core = "vb6_Shr((int64_t)(" + lhsShift + "), (int64_t)(" + rhsShift + "))";
        }
        // 结果类型: **左操作数**类型, 但窄整型一律抬到 32 位。
        // MSDN 的移位表就是把移位当"一元运算作用在左操作数上"(VB.NET 甚至要求右
        // 操作数是 Integer), 所以计数不参与结果类型 —— 改前这里写的是
        // promote(左, 右), 右操作数的类型会污染结果: `u >> 4` (u As ULong, 4 是
        // Long 字面量) 按新的混符号规则会被提升成 LongLong, 与这里投回的 uint32_t
        // 两个口径。类型口径与 inferExprType (cgen_util_type.cpp 的 Shl/Shr 分支)
        // 是同一份, 两处都只看左操作数。
        // 为什么不照抄 VB.NET 的"结果 = 左操作数类型": C3 的 Integer 是 **16 位**
        // (VB6 口径), 而 VB.NET 的是 32 位。照搬的话 `1 << 20` 会被截成 0
        // (1<<20 = 0x100000, 低 16 位全 0), 而任何人的直觉与 VB.NET 实测都是
        // 1048576 —— 因为 VB.NET 里字面量 1 是 32 位。抬到 32 位既符合 C 的整型
        // 提升方向, 又让 C 实际类型与 inferExprType 自洽。
        // 认不出类型 (Unknown/Variant/浮点/字符串) 时不投, 让 C 自己按 int64 走。
        const char* castBack = nullptr;
        switch (ltShift) {
            case Vb6Type::SByte: case Vb6Type::Byte:
            case Vb6Type::UInteger: case Vb6Type::Integer:
            case Vb6Type::Boolean: case Vb6Type::Long:
                castBack = "int32_t";   break;
            case Vb6Type::ULong:     castBack = "uint32_t"; break;
            case Vb6Type::LongLong:  castBack = "int64_t";  break;
            case Vb6Type::ULongLong: castBack = "uint64_t"; break;
            case Vb6Type::LongPtr:   castBack = "intptr_t"; break;
            default:                 break;
        }
        lastExpr_ = castBack ? ("(" + std::string(castBack) + ")(" + core + ")") : core;
        return;
    }

    // Fix 126 (rev2): Currency 现在与 Date 一样按**值语义**映射为 double
    // (见 cgen_base_type.cpp), 因此混合运算无需任何缩放 —— 两侧已经是数值。
    // 早前的"Currency 一侧 /10000.0"补丁必须移除, 否则会二次缩放 (图形坐标/颜色
    // 被除到近 0, 表现为"整个图表只剩文字").
    // 放大整数 (cyVal = 值×10000) 只存在于 VT_CY 的 VARIANT 里, 由读取侧除回来
    // (rtl: vb6_VariantToDouble / vb6_Format 的 vb6_vtCurrency 分支)。

    // b978 (AnimatedChart): VB6 允许 String 直接参与算术 (`oChartItem.ItemID - 1`，
    // ItemID="1" ⇒ 0)。C 侧 BSTR 是 wchar_t*，裸发 `-` 成了指针算术/`Mod` 拿地址取余
    // （实测 10 根柱只出现 Colors(6)/Colors(0) 两种颜色）。字符串操作数先按 VB6 规则
    // 转数值：vb6_CDbl 的 _Generic BSTR 档走 vb6_CDblBSTR（非数字抛 Err 13，同 VB6）。
    if (node.op == BinaryOp::Mod) {
        if (inferExprType(*node.left) == Vb6Type::String) left = "vb6_CDbl(" + left + ")";
        if (inferExprType(*node.right) == Vb6Type::String) right = "vb6_CDbl(" + right + ")";
    }
    // Fix 108b: VB6 Mod 的语义是"操作数先转 Long 再取余"; C 的 % 不接受浮点
    // 操作数 (C2296). 这里显式取整, 与 VB6 一致.
    if (node.op == BinaryOp::Mod) {
        // Task #44 → 变量除数也补上: 同 Div, 统一走 vb6_Num_Mod (错误 11 语义)。
        // ai/032 rev2: 与 `\` 完全同一份分档 (intDivResultType) —— vb6_Num_Mod 的形参
        // 也是 int32_t, 无符号/64 位操作数会被先按有符号解释。
        Vb6Type ltM = inferExprType(*node.left);
        Vb6Type rtM = inferExprType(*node.right);
        switch (intDivResultType(ltM, rtM)) {
            case Vb6Type::ULongLong:
                lastExpr_ = "vb6_Num_ModULongLong("
                          + asUnsignedOperand(left,  *node.left,  "uint64_t") + ", "
                          + asUnsignedOperand(right, *node.right, "uint64_t") + ")";
                return;
            case Vb6Type::LongLong:
                lastExpr_ = "vb6_Num_ModLongLong("
                          + asUnsignedOperand(left,  *node.left,  "int64_t") + ", "
                          + asUnsignedOperand(right, *node.right, "int64_t") + ")";
                return;
            case Vb6Type::ULong:
                lastExpr_ = "vb6_Num_ModULong("
                          + asUnsignedOperand(left,  *node.left,  "uint32_t") + ", "
                          + asUnsignedOperand(right, *node.right, "uint32_t") + ")";
                return;
            default: {
                // 账 §56.40: (int32_t)(x) 对 vb6_VARIANT 结构体是 C2440
                // (PhotoDemon Evaluator.c 494: (int32_t)(vb6_Evaluator_Eval(l))) ——
                // 按上下文拆箱, 与整除那一路 (Fix 084o) 同一枚 toLongIfVariant。
                std::string core = "vb6_Num_Mod(" + toLongIfVariant(left, node.left.get())
                          + ", " + toLongIfVariant(right, node.right.get()) + ")";
                // C30-10 第四十六刀: 与 `\` 同一条 —— 两侧 Integer 档 ⇒ 结果 Integer
                // （真 VB6 F12 `7 Mod 2` = 2/Integer）。
                if (isNarrowIntExpr(node.left.get()) && isNarrowIntExpr(node.right.get()))
                    core = "vb6_ChkInt(" + core + ")";
                lastExpr_ = core;
                return;
            }
        }
    }

    // VB6的And/Or/Not是逻辑运算也是位运算（取决于操作数类型）
    // 简化处理: 直接映射为C位运算, VB6语义兼容
    // Fix 092v: VB6 关系比较 (=,<>,<,>,<=,>=,Is) 结果为 Boolean(-1/0),
    // 而 C 原生比较为 0/1. 取负转 -1/0, 使上层 Not(位反)/And/Xor/算术
    // 与 VB6 一致. 只有关系运算符需要转; 算术(+-*/等)保持原样.
    // ---- ai/032 rev2: 有符号/无符号混算的显式加宽 (判据见 mixedSignWidenCType) ----
    // 走到这里的 = 算术 `+ - *` 与关系比较 —— 两者在 C 里都是裸发运算符, 而 C 对
    // "同宽异符号"取无符号, 方向与 VB.NET 相反 (见上面那个函数的注释)。
    // 插在这一步之前: 后面只剩"取负转 Boolean(-1/0)"这一道收口。
    // 账 §56.57: 算术站里的 LongPtr 操作数（StrPtr/ObjPtr/VarPtr/AddressOf、
    // LongPtr 变量）在 C 侧是裸指针。`int32 - void*` 是 C2113，MSVC 恢复时还会
    // 把外层调用级联成 C2198（PhotoDemon pdString.c:286/299:
    //   `(StrPtr - StrPtr) \ 2` → `vb6_IntDiv((int32 - void*), 2)`）。
    // VB6 里 Ptr 函数本来就交 Long(值) —— 算术站统一折成 intptr_t。
    if (node.op == BinaryOp::Add || node.op == BinaryOp::Sub
        || node.op == BinaryOp::Mul || node.op == BinaryOp::Div
        || node.op == BinaryOp::Mod) {
        if (inferExprType(*node.left) == Vb6Type::LongPtr
            && left.compare(0, 10, "(intptr_t)") != 0)
            left = "(intptr_t)(" + left + ")";
        if (inferExprType(*node.right) == Vb6Type::LongPtr
            && right.compare(0, 10, "(intptr_t)") != 0)
            right = "(intptr_t)(" + right + ")";
        // b978 (AnimatedChart): 同上，字符串操作数按数值参与 + - * /。
        if (inferExprType(*node.left) == Vb6Type::String && left.compare(0, 10, "vb6_CDbl(") != 0)
            left = "vb6_CDbl(" + left + ")";
        if (inferExprType(*node.right) == Vb6Type::String && right.compare(0, 10, "vb6_CDbl(") != 0)
            right = "vb6_CDbl(" + right + ")";
    }

    if (const char* widenC = mixedSignWidenCType(inferExprType(*node.left),
                                                inferExprType(*node.right))) {
        left  = "((" + std::string(widenC) + ")(" + left  + "))";
        right = "((" + std::string(widenC) + ")(" + right + "))";
    }

    static const std::unordered_set<std::string> relOps092v = {
        "==", "!=", "<", ">", "<=", ">="
    };
    if (relOps092v.count(op)) {
        lastExpr_ = "(-(" + left + " " + op + " " + right + "))";
    } else if ((node.op == BinaryOp::Add || node.op == BinaryOp::Sub
                || node.op == BinaryOp::Mul)
               && isNarrowIntExpr(node.left.get()) && isNarrowIntExpr(node.right.get())) {
        // C30-10 第四十六刀: VB6 的 Integer ⊕ Integer 仍是 **Integer**，而且**每一步**
        // 越界即错误 6（真 VB6 F05 30000+30000 / F07 200*200 / F08 30000*2 / F19 同 F05）。
        // C 侧 int16 参与运算会被提成 int ⇒ 结果悄悄变 Long，`(int16_t)` 硬截又会静默回卷；
        // 这里显式抬到 int32 算（int16×int16 ≤ 2^30，中间量不会先溢出），再交
        // vb6_ChkInt 收回 16 位 ——— vb6_OvfChk 越界就 vb6_RaiseError(6)。
        lastExpr_ = "vb6_ChkInt((int32_t)(" + left + ") " + op + " (int32_t)(" + right + "))";
    } else if ((node.op == BinaryOp::Add || node.op == BinaryOp::Sub
                || node.op == BinaryOp::Mul || node.op == BinaryOp::Div)
               && inferExprType(node) == Vb6Type::Single) {
        // C30-10 第四十七刀: Single 档的**每一步**都在 32 位浮点里做。真 VB6 读数：
        //   SG15 `16777216! + 1!` = 1.677722E+07（仍是 16777216，24 位尾数已溢）
        //   SG16 `1.1! * 3` = 3.3（Single 的 7 位有效数字，不是 3.3000000000000003）
        // C 侧裸发会把两侧提成 double（整数操作数也提），多出来的尾数就是与 VB6 的差。
        // 两侧都显式落回 float，结果再收一次 —— 与 vb6_CStrSingle / VT_R4 装籍同一档。
        lastExpr_ = "(float)((float)(" + left + ") " + op + " (float)(" + right + "))";
    } else if ((node.op == BinaryOp::Add || node.op == BinaryOp::Sub
                || node.op == BinaryOp::Mul)
               && inferExprType(node) == Vb6Type::Currency) {
        // 账 #305 §11.163 (第一百八十刀): VB6 的 Currency 中间量**每一步都圈**到 4 位。
        // 真机 P183 (.temp/k180p):
        //   T4 `(c + 0.00004) * 2`  -> 20.247   （不圈中间量我们发 20.2471）
        //   T8 `c + 0.00004 + 0.00004` -> 10.1235（我们发 10.1236）
        // 而 Double 段的链不圈 (T1/T3/T5/T6 两边相同)。所以判据只看**本节点的结果类型**:
        // 只有 inferExprType(node)==Currency 的 + - * 才套一次 vb6_CCur; Div/Pow 恒
        // Double, 不进这一支。折数仍只问 RTL 那一位主人 (不手写 round)。
        // 嵌套时内层先圈, 外层再圈 —— 与 VB6 逐步圈的可观察结果一致 (幂等)。
        lastExpr_ = "vb6_CCur((" + left + " " + op + " " + right + "))";
    } else {
        lastExpr_ = "(" + left + " " + op + " " + right + ")";
    }
}

} // namespace vb6c3
