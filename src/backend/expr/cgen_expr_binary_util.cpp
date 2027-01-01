#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>
#include <cstdio>

namespace vb6c3 {

// --- cgen_expr_binary_util.cpp: BSTR 包装 + 二元运算符映射 ---
// 由 src/backend/expr/cgen_expr_binary.cpp 拆出（2026-09-17），纯搬移、零行为改动。

// Fix 100a: 返回 BSTR 的内建"顶层"清单 — 表达式以此开头即为已是 BSTR, 无需包装.
// 这是 092a 修法的同族应用: 用**顶层前缀**替代旧的**未锚定子串**判定.
// 数组有序按最长前缀优先匹配无影响 (全部互不为前缀).
static const char* kBstrReturningCalls[] = {
    "vb6_BSTR_",            // vb6_BSTR_FromStr / vb6_BSTR_Empty / vb6_BSTR_Concat ... 全族
    "vb6_CStr",             // vb6_CStr / vb6_CStrLong / vb6_CStrDbl / vb6_CStrBool ...
    // §11.225: `&` 的 Null 侧折算（BSTR 返回），否则会被再套一层 CStr。
    "vb6_AmpStr(",
    "vb6_ChrW(", "vb6_Chr(",
    "vb6_Mid(", "vb6_Left(", "vb6_Right(", "vb6_LTrim(", "vb6_RTrim(", "vb6_Trim(",
    "vb6_UCase(", "vb6_LCase(",
    "vb6_Format(", "vb6_StrConv(", "vb6_Str(", "vb6_String(", "vb6_Space(",
    "vb6_Replace(",
    "vb6_Dir(", "vb6_Command(", "vb6_Environ(", "vb6_CurDir(", "vb6_InputBox(",
    "vb6_Console_ReadLine(", "vb6_Console_ReadKey(",  // Fix 161: Console 输入返回 BSTR
    "vb6_ErrDescription(", "vb6_ErrSource(",
    "vb6_App_Path(", "vb6_App_EXEName(", "vb6_App_Title(", "vb6_App_HelpFile(",
    "vb6_App_LogPath(", "vb6_App_CompanyName(", "vb6_App_ProductName(", "vb6_App_FileDescription(",
    "vb6_App_LegalCopyright(", "vb6_App_LegalTrademarks(", "vb6_App_Comments(",
    "vb6_App_OleServerBusyMsgTitle(", "vb6_App_OleServerBusyMsgText(",
    "vb6_App_OleRequestPendingMsgTitle(", "vb6_App_OleRequestPendingMsgText(",
    "vb6_GetControlText(", "vb6_GetControlCaption(",
    // EBuilder FrmAddM: MaskEdBox.Text getter is a BSTR (CInt(...) must bridge via NumVal).
    "vb6_MaskEd_GetText(",
    // Fix 194: 下列 RTL 取值函数的 C 声明是 `void*`(RTL 统一风格), **语义上是 BSTR**。
    // 漏登记会被判成 Variant → `vb6_CStr(vb6_VariantFromValue(void*))` → _Generic 无
    // void* 分支, 落到 default `vb6_VariantObject` → CStr 得空串。
    // 实测: Form1.frm 的 `B = List2.List(J)` 恒不相等 ("aaa" vs ""), 对比数据把所有项
    // 都当成"未找到"塞进 List3 (应为 List4)。
    "vb6_GetListItem(",
    "vb6_GetSelText(", "vb6_GetToolTipText(", "vb6_GetMenuCaption(",
    // P20-39: ListImage.Key (原生复刻的 ImageList) —— 同上, C 签名是 void*、语义是 BSTR。
    "vb6_GetImageListKeyAt(",
    "vb6_GetImageListKeyByKey(",
    // P20-40: StatusBar 的 Panels 取值函数同样是 `void*` 声明 / BSTR 语义
    // (vb6_StatusBar_GetPanelText / Key / ToolTip / SimpleText ...) —— 漏登记
    // 的表现很隐蔽: 数字类属性 (Count/Style/Width/MinWidth) 全对, 只有所有
    // 字符串恒为空串, 一眼看去还像"面板没建起来"。
    "vb6_StatusBar_GetPanelText",
    "vb6_StatusBar_GetPanelTextByKey",
    "vb6_StatusBar_GetPanelKey",
    "vb6_StatusBar_GetPanelKeyByKey",
    "vb6_StatusBar_GetPanelToolTip",
    "vb6_StatusBar_GetSimpleText",
    // P20-42: SSTab 的 TabCaption(i) —— C 签名 `void*`、语义 BSTR, 同一类。
    // 漏登记时 Debug.Print 会打出空串, 看着像"页标题没设进去"。
    "vb6_SSTab_GetTabCaption",
    // Task #44: SSTab 的 TabToolTipText(i) —— 同类 (void* 声明 / BSTR 语义)。
    // 漏登记的表现: Set 后立刻 Get 打出空串 (Variant 包装吞掉了真 BSTR)。
    "vb6_SSTab_GetTabToolTipText",
    // P20-44: OLE 拖放 DataObject 取值 —— 同类 (void* 声明 / BSTR 语义)
    "vb6_oleDD_GetText",
    // C30-6: MSHFlexGrid / MSFlexGrid 的字符串面 —— 同类 (void* 声明 / BSTR 语义)。
    // 漏登记的现场：`s = grd.TextMatrix(1,2)` 看着写得进去（Set 端没事），读回来恒空串，
    // 而 `Debug.Print grd.Text` 也空 —— 像“矩阵根本没存”。
    "vb6_MshFlexGrid_GetText",
    "vb6_MshFlexGrid_GetTextMatrix",
    "vb6_MshFlexGrid_GetTextArray",
    "vb6_MshFlexGrid_GetFormatString",
    "vb6_MshFlexGrid_GetDataSource",
    // 账 #305 §11.137 (第一百五十六刀): 晚绑定属性读的 BSTR 出口。
    // `vb6_ComGetStringProp` 交回的就是 `BSTR`（`vb6_ComUnpackBSTR` 内部
    // `VariantChangeType(…, VT_BSTR)`，VT_I4/VT_R8/VT_BOOL 都能折成 "11" / "True"）——
    // 漏登记会导致它按 `inferExprType` 的**同名符号**档位再套一层 `vb6_CStrLong(`：
    // 把 BSTR 指针当 int32_t 交给格式化（实测 `"Q5=" & o.Held` 改前 x64 打 128849432、
    // x86 打 14248540）。登记后同一个表达式直通，值由 RTL 那一步转换说话。
    "vb6_ComGetStringProp(",
    // b984: 字符串数组元素 `VB6_SA_AT(BSTR, arr, i)` 本身就是 BSTR（与 wrapToBSTR
    // 里长度 15 的守卫同源）；漏这一项会让 `strArr(i) + Chr$(30)` 的 + 不判拼接，
    // 反而落到数值路径包成 `strArr(i) + vb6_CDbl(Chr$(30))`（BSTR + double，C 编译错）。
    "VB6_SA_AT(BSTR,",
};

bool CCodeGen::isBstrReturningCall(const std::string& expr) {
    for (const char* pfx : kBstrReturningCalls) {
        if (expr.compare(0, strlen(pfx), pfx) == 0) return true;
    }
    return false;
}

// Fix 159-B (声明见 cgen.hpp / cgen_helpers.inc)
bool CCodeGen::isScalarImplicitStr159(Vb6Type t) {
    switch (t) {
        case Vb6Type::Date:
        case Vb6Type::Double:
        case Vb6Type::Single:
        case Vb6Type::Long:
        case Vb6Type::Integer:
        case Vb6Type::Byte:
        case Vb6Type::Boolean:
        case Vb6Type::Currency:  return true;
        default:                 return false;
    }
}

bool CCodeGen::concatOperandCanBeNull(const Expr& e) const {
    if (e.kind == ASTNodeKind::LiteralExpr) {
        const auto& lit = static_cast<const LiteralExpr&>(e);
        // 只有 Null 字面量能是 Null。Empty（以及数值/串/日期）永远不是 Null。
        return lit.literalKind == LiteralKind::Null;
    }
    // 其余只认**真声明成 Variant** 的那几形。猜错代价不对称:
    //   · 把「未必是 Null」当成能 Null ⇒ 串走 AmpStr，静态档也跟着变 Variant ⇒
    //     控件属性 getter 那类「inferExprType 回退 Variant」的表达式整片改道（实测
    //     tests/ctrlsstab 的 TabCaption/TabToolTipText 四条检查点全丢，值成了空串）；
    //   · 把真 Variant 当成不能 Null ⇒ 只是维持改前的旧口径（94），不新增错值。
    // 所以这里宁可窄: 只收声明过的那几形，inferExprType 的 Variant 回退不参与判断。
    if (e.kind == ASTNodeKind::IdentifierExpr) {
        const auto& id = static_cast<const IdentifierExpr&>(e);
        std::string lower = id.name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownBstrVars_.count(lower)) return false;
        if (knownVariantVars_.count(lower)) return true;
        const Symbol* sym = symTab_.lookup(id.name);
        return sym && sym->type == Vb6Type::Variant;
    }
    // 成员读: 只认工程里声明成 Variant 的成员 (与赋值站 classVariantMembers_ 同源)。
    if (e.kind == ASTNodeKind::MemberAccessExpr) {
        const auto& ma = static_cast<const MemberAccessExpr&>(e);
        std::string lower = ma.memberName;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (classVariantMembers_.count(lower)) return true;
        // §11.228 (第二百四十六刀): UDT 成员声明成 Variant 也算（真机 P358 F3/F4:
        // `u.V = Null` 时 `"x" & u.V` ⇒ "x"、两侧都是 Null 时结果 Null）。
        return inferUdtFieldVb6Type(&e) == Vb6Type::Variant;
    }
    // §11.228: `With .V` —— 与成员读同一条类型表（只认 UDT 那一支）。
    if (e.kind == ASTNodeKind::WithMemberExpr) {
        return inferUdtFieldVb6Type(&e) == Vb6Type::Variant;
    }
    // 调用/索引: 只认「callee 声明返回 Variant」的那一形 (`f()` / `Property Get f() As Variant`)。
    if (e.kind == ASTNodeKind::IndexOrCallExpr) {
        const auto& call = static_cast<const IndexOrCallExpr&>(e);
        if (call.callee && call.callee->kind == ASTNodeKind::IdentifierExpr) {
            const auto& cid = static_cast<const IdentifierExpr&>(*call.callee);
            // §11.228: 数组元素 —— 数组声明成 Variant() 时元素能是 Null
            // （真机 P358 F5/F6: 两侧都是 Null 元素 ⇒ Variant 目标 IsNull=True、String 目标 94）。
            auto itArr228 = arrayElemTypes_.find(Symbol::toLower(cid.name));
            if (itArr228 != arrayElemTypes_.end() && itArr228->second == Vb6Type::Variant)
                return true;
            const Symbol* sym = symTab_.lookup(cid.name);
            if (sym && (sym->kind == SymbolKind::Function
                        || sym->kind == SymbolKind::PropertyGet)) {
                return sym->type == Vb6Type::Variant;
            }
        }
        return false;
    }
    // 拼接链的那一壳: `(v & w) & x` —— 结果能不能是 Null 只在**两侧都能**时成立，
    // 与 inferExprType 对 Concat 的那条回答同源（真机 .temp/k233p: (nv & nv & nv) 仍是 Null；
    // 不接这一句时 tests/test_joinfilter 的 JF-nullcat3/4/4g 三格从 True 翻成 False）。
    if (e.kind == ASTNodeKind::BinaryExpr) {
        const auto& bin = static_cast<const BinaryExpr&>(e);
        if (bin.op == BinaryOp::Add) {
            // b984: 嵌套 `+` 已经走 vb6_VarAddV（任一侧能 Null/Empty）时，结果本身
            // 也可能是 Null；外层再 `+ Chr$(29)` 若按静态 String 路径包 vb6_CDbl
            // 会生成 `vb6_VariantToLong(...) + double` 的非法 C 并丢 Null 传播。
            // 让外层继续走 vb6_VarAddV，与 VB6 的 Variant + 语义一致。
            return addNeedsVarArith226(e);
        }
        if (bin.op != BinaryOp::Concat) return false;
        return concatOperandCanBeNull(*bin.left) && concatOperandCanBeNull(*bin.right);
    }
    return false;
}

bool CCodeGen::addNeedsVarArith226(const Expr& e) const {
    // §11.226 (第二百四十四刀): `+` 与 Null/Empty 的口径 —— 与 `&` 相反，`+` 是
    // **Null 传播**（真机 .temp/k233p/P355）:
    //   "x" + Null ⇒ 94（String 目标，目标不变）; v = "x" + Null ⇒ IsNull=True;
    //   v = 1 + Null / Null + 1 / Null + "" ⇒ Null; n = v + w（两侧 Null）⇒ 94 且 n 不变;
    //   "x" + Empty ⇒ "x"; 1 + Empty ⇒ 1; Empty + Empty ⇒ 0。
    // 判据 = **任一侧能是 Null**（Null 字面量 / 声明成 Variant）**或任一侧是 Empty 字面量**。
    // 这两种形整式交 vb6_VarAddV（oleaut32 的 VarAdd = VB6 的 Variant 加法引擎），
    // 发码站与 inferExprType 共用这一枚 —— 一处答「发 VarAdd」，一处答「结果是 Variant」。
    if (e.kind != ASTNodeKind::BinaryExpr) return false;
    const auto& bin = static_cast<const BinaryExpr&>(e);
    if (bin.op != BinaryOp::Add) return false;
    auto isEmptyLit226 = [](const Expr& x) {
        return x.kind == ASTNodeKind::LiteralExpr
            && static_cast<const LiteralExpr&>(x).literalKind == LiteralKind::Empty;
    };
    return concatOperandCanBeNull(*bin.left) || concatOperandCanBeNull(*bin.right)
        || isEmptyLit226(*bin.left) || isEmptyLit226(*bin.right);
}

std::string CCodeGen::concatOperandToBSTR(const std::string& expr, Expr& node) {
    // Empty 不是 Null，但它在 `&` 里恒当**空串**（真机 B6 `Empty & Empty` ⇒ ""，
    // A2 `"x" & Empty` ⇒ "x"）。改前这一格落 wrapToBSTR 的数值臂 ⇒
    // vb6_CStrLong(vb6_VariantEmpty()) ⇒ 打成 "x0"。
    if (node.kind == ASTNodeKind::LiteralExpr
        && static_cast<LiteralExpr&>(node).literalKind == LiteralKind::Empty) {
        return "vb6_AmpStr(vb6_VariantEmpty())";
    }
    if (!concatOperandCanBeNull(node)) return wrapToBSTR(expr, node);
    // COM 后期绑定读数回来的**不是** vb6_VARIANT 本体（vb6_ComCall / vb6_ComGetProp 交的是
    // `void*` 指向的 VARIANT，vb6_ComCallObject 交的是 IDispatch*）—— 直接套
    // VariantFromValue 会把指针当值。与 wrapToBSTR 那几支同口径先折成 vb6_VARIANT。
    if (expr.compare(0, 18, "vb6_VariantFromComResult(") == 0) return "vb6_AmpStr(" + expr + ")";
    if (expr.compare(0, 12, "vb6_ComCall(") == 0
        || expr.compare(0, 20, "vb6_ComCallByDispid(") == 0
        || expr.compare(0, 15, "vb6_ComGetProp(") == 0) {
        return "vb6_AmpStr(vb6_VariantFromComResult(" + expr + "))";
    }
    if (expr.compare(0, 18, "vb6_ComCallObject(") == 0) {
        return "vb6_AmpStr(vb6_VariantFromComResult(vb6_ComGetDefaultValue(" + expr + ")))";
    }
    // 字面量 Null / 真 Variant 槽: 折成 vb6_AmpStr（Null⇒NULL、Empty⇒""、其余 CStr）。
    // 已是 vb6_VARIANT 的表达式原样进；其余（未知符号回退的）用 VariantFromValue 包一层
    // —— 与 wrapToBSTR 的 Variant 臂同一个包法（_Generic 按 C 实参类型分派）。
    if (expr.compare(0, 12, "vb6_AmpStr(") == 0) return expr;
    if (expr.compare(0, 11, "vb6_Variant") == 0 || expr.compare(0, 11, "vb6_AmpVar(") == 0
        || isVariantSlotElemRead(expr)) {
        return "vb6_AmpStr(" + expr + ")";
    }
    return "vb6_AmpStr(vb6_VariantFromValue(" + expr + "))";
}

std::string CCodeGen::comCallObjectToVariant(const std::string& cExpr) const {
    // 第394格: 晚绑定对象出口只交 IDispatch*。实测 cToolsStr.IsEmptyEx（VB6 声明 As Boolean）
    // 在 C3 构建的 DLL 里方法体完全正确（生成的 C 与 EXE 跑通的那份逐字相同），却在对象
    // 出口上答 NULL —— 于是宿主 `Debug.Print ...; o.M("")` 打成指针低 32 位，
    // `If o.M("") = True` 也恒假。标量上下文改走主 VARIANT 出口。
    // 住在本文件而不是 cgen_util_type.cpp: 那里是 condition_truth_authority 的哨兵区，
    // 名单只许有 cExprIsBareComResult 一份。
    static const char kObj[] = "vb6_ComCallObject(";
    const size_t n = sizeof(kObj) - 1;
    if (cExpr.compare(0, n, kObj) == 0) return "vb6_ComCall(" + cExpr.substr(n);
    return std::string();
}

std::string CCodeGen::wrapToBSTR(const std::string& expr, Expr& node) {
    // 账 #118 续: UDT 定长串字段 (`Type T: f As String * N` 的 `r.f`) 的 C 类型
    // 是 char[N] (VB6 ABI 内联 ANSI), 进 BSTR 上下文必须换算。裸定长串变量仍是
    // BSTR 模型 (上方 knownFixedStringLen_), 不在此列 —— 只认成员访问。
    if (node.kind == ASTNodeKind::MemberAccessExpr
        || node.kind == ASTNodeKind::WithMemberExpr) {
        const std::string fsLen = fixedStrLenOfExpr(node);
        if (!fsLen.empty()
            && expr.compare(0, 19, "vb6_FixedStrToBSTR(") != 0) {
            return "vb6_FixedStrToBSTR(" + expr + ", " + fsLen + ")";
        }
    }
    // b919: 宿主伪对象的窗口/DC 句柄全局是 void*（C 存储），但 VB6 语义是数值句柄
    // (UserControl.HWnd/ContainerHwnd/hDC 都是 Long)。落 fallback 的
    // vb6_CStr(vb6_VariantFromValue(expr)) 时，_Generic 把 void* 装成 VT_DISPATCH
    // 活对象，vb6_CStr 按 §11.276 报 450。实测 LAUNCH ME 的 vkSysTray.AddToTray
    // 尾部 "_" & CStr(HWnd) & CStr(ID) 每次点击弹 VB6 Runtime Error（托盘已加仍报错）。
    // 这里按句柄整数转十进制串（x86 HWND/HANDLE 32 位，与真机 CStr(HWnd) 同文）。
    if (expr == "vb6_UserControl_hWnd" || expr == "vb6_UC_VisibleHwnd()"
        || expr == "vb6_UserControl_ContainerHwnd"
        || expr == "vb6_UserControl_hDC") {
        return "vb6_CStrLongLong((int64_t)(intptr_t)(" + expr + "))";
    }
    // P24-01: 后期绑定COM调用返回VARIANT*, 需解包为BSTR(必须在vb6_BSTR检查之前)
    // P24-02: Variant数组索引返回vb6_VARIANT, 需转BSTR
    if (isVariantSlotElemRead(expr)) {
        // C30-11 第六十二刀: String 目标收 Null ⇒ **94**（VB6 口径）。本函数是
        // "→ BSTR" 的总口（赋值站 / 实参站 / COM 写均经此），统一改严格出口。
        return "vb6_CStrStrict(" + expr + ")";
    }
    // C30-9 实测（江西省医保药品查询系统 frmlogin.frm:189 `userpow = rs_login.Fields(2)`）:
    // `Fields(n)` 的生成码是 vb6_ComCallObject(...)，交回的是**对象指针 (IDispatch*)**。
    // 不带这一档时它会原样落进 vb6_BSTR_Assign(&s, <对象指针>) —— BSTR 拷贝例程把这枚
    // 指针当字符串读, 栈回溯落在 libvcruntime 的 memcpy/memmove 里, 进程 0xC0000005
    // (实测 av read target 0xa419f8c / 0x11df000, 每次不同 = 野指针)。
    // VB6 语义: 对象当字符串用 ⇒ 取默认成员 (DISPID_VALUE) 再转串; 无默认成员或默认
    // 成员又是对象 ⇒ 空串 (与 vb6_Format 的 dispatch 档同一口径, 只取一层防递归)。
    // 所有权: vb6_ComGetDefaultValue 交回堆上 VARIANT (可能 NULL ⇒ FromComResult 认),
    // FromComResult 吃掉那枚堆块, VariantToString = vb6_CStr = vb6_Format 现造新 BSTR。
    if (expr.compare(0, 18, "vb6_ComCallObject(") == 0) {
        // 第391格: 链式晚绑定 (`o.Prop.Method(...)`, 接收者是 inline 属性 GET) 的返回值
        // 未必是对象 —— 实测 B633Inner.Echo 答 BSTR (COM_TRACE: vt=8), 对象出口把它解成
        // NULL, 再走默认成员就是空串。接收者是 ComGetObjectProp 的，按 VARIANT 收再转串。
        if (expr.compare(18, 21, "vb6_ComGetObjectProp(") == 0) {
            return "vb6_CStrStrict(vb6_VariantFromComResult(vb6_ComCall("
                   + expr.substr(18) + "))";
        }
        return "vb6_CStrStrict(vb6_VariantFromComResult(vb6_ComGetDefaultValue("
               + expr + ")))";
    }
    if (expr.find("vb6_ComCall(") == 0 || expr.find("vb6_ComCallByDispid(") == 0) {
        return "vb6_CStrStrict(vb6_ComDefaultVariant(vb6_VariantFromComResult(" + expr + ")))";
    }
    // Fix 092w: 链式默认属性访问结果 (vb6_VariantFromComResult(vb6_ComCall(...))) 是
    // vb6_VARIANT — BSTR 上下文需提取为字符串, 否则 C2440 (Demo_Database 506)。
    // 必须放在 vb6_BSTR 子串检查之前 (实参中可能含 vb6_BSTR_FromStr)。
    if (expr.find("vb6_VariantFromComResult(") == 0) {
        return "vb6_CStrStrict(vb6_ComDefaultVariant(" + expr + "))";
    }
    // P24-01: COM属性返回int/double, 需转BSTR
    // ⚠ 必须是**顶层前缀**判定 (与 Fix 100a / 100d 同一族修法)。原来这里是未锚定的
    // find(): 实参里带一个 COM 整数读的法向调用 —— 实测 `TF(tv1.Nodes.Count = 3)`,
    // 其中 TF 是 `Function TF(...) As String` —— 会整条命中, 于是返回 String 的项目
    // 函数被当数值处理, 发成 `vb6_CStrLong(vb6_TF(...))`: 把 BSTR 指针当数字打出来
    // (读数全是一串 -99xxxxxxx)。
    auto topHead = [&](const char* h) {
        return expr.compare(0, strlen(h), h) == 0;
    };
    if (topHead("vb6_ComGetIntProp(") || topHead("vb6_ComVtableGetInt(")) {
        return "vb6_CStrLong(" + expr + ")";
    }
    if (topHead("vb6_ComGetDoubleProp(") || topHead("vb6_ComVtableGetDouble(")) {
        return "vb6_CStrDbl(" + expr + ")";
    }
    // Fix 100a (原 092a 同族): 此处原为 expr.find("vb6_BSTR") != npos 的**未锚定子串**
    // 检查, 实参中含 vb6_BSTR_FromStr 就会整体命中 → vb6_Len("abc") / vb6_InStr(...) /
    // vb6_Val(...) / vb6_Asc(...) 等"带字符串实参的标量函数"被判为"已是 BSTR"直通,
    // 绕过后面的数值清单与类型推断 (整数型静默误编→0xC0000005, 浮点型 C2440)。
    // 判定改为**顶层前缀**: 只有表达式本身就是 BSTR 返回函数调用才直通 (092a 的修法)。
    if (isBstrReturningCall(expr)) return expr;
    // Fix 049a: VB6_SA_AT(BSTR, arr, idx) returns BSTR — no wrapping needed
    // 账 #118 续: 这里的长度曾写成 16 (字面量只有 15 个字符), 这枚守卫**从来没命中过**
    // —— 实测 (同一台机器、同一份源码, 只改这一处) `tests/test_array.bas` 发码:
    //   compare(0,16,…) ⇒ sha256=5edb5298… bytes=5407 (`vb6_CStr(vb6_VariantFromValue(VB6_SA_AT(…)))`)
    //   compare(0,15,…) ⇒ sha256=dc61cfa7… bytes=5375 (裸 `VB6_SA_AT(BSTR, names, 1)`, 即期望形状)
    // 守卫失效时 BSTR 数组元素被当 Variant 解包 ⇒ Debug.Print 打出指针而不是字符串。
    // 长度必须与字面量逐字相同。
    if (expr.compare(0, 15, "VB6_SA_AT(BSTR,") == 0) return expr;
    // vb6_Now() returns double (Date), NOT BSTR — removed early return
    // vb6_Now will fall through to inferExprType → Vb6Type::Date → vb6_CStrDate()
    // BSTR变量: 已知BSTR变量或者vb6_Module1_xxx 格式的BSTR
    // 简化: 如果以vb6_开头且非数值函数, 假定是BSTR
    if (expr.compare(0, 4, "vb6_") == 0) {
        // Fix 100c (B3): 取顶层函数名精确匹配, 替换原未锚定 find() ——
        // 原 `expr.find("vb6_Time")` 会把 vb6_Timer 吞进 CStrDate 分支;
        // 数值清单同样未锚定且一律归 vb6_CStrLong, 导致 Sqr/Abs/CDbl/CSng/
        // Timer/Rnd/Fix/Int/Val 的 double/float 返回值被截断 (MSVC C4244,
        // "x=" & Sqr(2) 输出 "1" 而非 "1.4142135623731"). 按 src/rtl 真实
        // 返回类型拆成 CStrDbl / CStrLong 两组.
        const size_t pfn = expr.find('(');
        const std::string fn = (pfn != std::string::npos) ? expr.substr(0, pfn) : expr;
        // Date类: vb6_Now/vb6_Date/vb6_Time 返回double(Date)
        if (fn == "vb6_Now" || fn == "vb6_Date" || fn == "vb6_Time") {
            return "vb6_CStrDate(" + expr + ")";
        }
        // 数值函数: RTL 返回 double/float → vb6_CStrDbl
        if (fn == "vb6_Abs" || fn == "vb6_CDbl" || fn == "vb6_CSng" ||
            fn == "vb6_Timer" || fn == "vb6_Rnd" || fn == "vb6_Sqr" ||
            fn == "vb6_Fix" || fn == "vb6_Int" || fn == "vb6_Val") {
            return "vb6_CStrDbl(" + expr + ")";
        }
        // 数值函数: RTL 返回整数 → vb6_CStrLong
        if (fn == "vb6_CLng" || fn == "vb6_CInt" || fn == "vb6_CBool" ||
            fn == "vb6_CByte" || fn == "vb6_Len" || fn == "vb6_LenB" ||
            fn == "vb6_InStr" || fn == "vb6_InStrRev" || fn == "vb6_Sgn" ||
            fn == "vb6_VarType") {
            return "vb6_CStrLong(" + expr + ")";
        }
        // ai/032: VB.NET 四档转换函数 —— 返回类型就是那四档, 这里直接按档选格式化,
        // 不去绕 inferExprType 查符号表 (那个名字不在 symTab 就等于白查)。
        if (fn == "vb6_CULng")    return "vb6_CStrULong(" + expr + ")";
        if (fn == "vb6_CULngLng") return "vb6_CStrULongLong(" + expr + ")";
        if (fn == "vb6_CSByte" || fn == "vb6_CUInt") return "vb6_CStrLong(" + expr + ")";
        // twinBASIC 形 CLngPtr 返回 LongPtr (intptr_t): 按 LongPtr 档走 CStrLongLong
        // (与 cstr inc 里 LongPtr 实参的分诊同款 int64 提升), 不能落"其他 vb6_ 函数假定 BSTR"。
        if (fn == "vb6_CLngPtr") return "vb6_CStrLongLong((int64_t)(intptr_t)(" + expr + "))";
        // Fix 091i: 项目内返回 Variant 的函数 (driver 预扫描 variantReturnFuncs_,
        // 含 vb6_<cls>_prop_get_<name>) 不能按"其他 vb6_ 函数假定为 BSTR"直通 —
        // 需 vb6_VariantToString 提取. 此前字符串拼接 / BSTR 形参处生成
        // vb6_BSTR_Concat(L"...", vb6_cDataBase_LastInsertId(...)) C2440
        // (Demo_Database.c 310/506/678).
        if (variantReturnFuncs_) {
            size_t p091i = expr.find('(');
            if (p091i != std::string::npos
                && variantReturnFuncs_->count(expr.substr(0, p091i))) {
                // 第六十二刀: 同一站统一走严格出口（Null → 94）
                return "vb6_CStrStrict(" + expr + ")";
            }
        }
        // Fix 100b: 原为 `return expr; // 其他vb6_函数假定为BSTR` —— 清单外且无字符串
        // 实参的标量返回函数 (vb6_ErrNumber / vb6_UBound / vb6_Screen_Width 等) 被
        // 直接当 BSTR 直通: 整数型只报 C4047 警告→运行期把整数当指针 0xC0000005,
        // 浮点型 C2440 编译失败. 兜底不再假定 BSTR, 落到下方 inferExprType(node):
        //   识别出具体类型 → 对应 vb6_CStrXxx (Err.Number 已由 cgen_util_type.cpp:109
        //                    判为 Vb6Type::Long);
        //   识别不出 → Variant → vb6_CStr(vb6_VariantFromValue(expr)), 由 _Generic
        //              按实参 C 类型分派, 对 BSTR 返回同样安全.
        // 即不再存在"静默传标量", 风险从"猜错就 UB"变为"多套一层转换".
    }
    // string literal L"..." —— 必须**顶层前缀**判定 (Fix 100d, B1-A1 同族收尾):
    // 原为未锚定 find(), 实参含字符串字面量的标量函数 (vb6_Asc(vb6_BSTR_FromStr(L"A")))
    // 会整体命中而直通, 绕过数值清单与 inferExprType → 整数当指针传, 运行期 0xC0000005
    // (与 Fix 100a 同一处缺陷类, A-1 只改了前者, 此处的未锚定检查当时被漏掉).
    if (expr.compare(0, 17, "vb6_BSTR_FromStr(") == 0) return expr;
    // 推断类型
    Vb6Type t = inferExprType(node);
    switch (t) {
        case Vb6Type::String: return expr;
        case Vb6Type::Integer:
        case Vb6Type::Long:   return "vb6_CStrLong(" + expr + ")";
        // Fix 084m: LongLong 走 64 位格式化 —— 落到 default 的 vb6_CStrLong 会先截成
        // int32_t (实测 4000000000 → -294967296)。
        case Vb6Type::LongLong: return "vb6_CStrLongLong(" + expr + ")";
        // ai/032: 无符号两档 —— 落到 default 的 vb6_CStrLong 会把 2^31 以上打成负数
        // (与 Fix 084m 另开 LongLong 同一条处理由)。SByte/UInteger 的值域 ⊆ int32_t,
        // 有符号与无符号十进制同字面 ("-128" / "65535"), 故复用 vb6_CStrLong。
        case Vb6Type::ULong:     return "vb6_CStrULong(" + expr + ")";
        case Vb6Type::ULongLong: return "vb6_CStrULongLong(" + expr + ")";
        case Vb6Type::SByte:
        case Vb6Type::UInteger:  return "vb6_CStrLong(" + expr + ")";
        // LongPtr 复用 LongLong 的 64 位格式化: x64 下 intptr_t 就是 int64_t; x86 下
        // intptr_t 为 32 位, 但该分支只在 LongPtr 变量作字符串拼接时命中, 传 intptr_t
        // 给 int64_t 形参是合法提升, 无截断风险 (x86 值本来就只有 32 位)。
        case Vb6Type::LongPtr:  return "vb6_CStrLongLong((int64_t)" + expr + ")";
        case Vb6Type::Single:   return "vb6_CStrSingle(" + expr + ")";
        case Vb6Type::Double:   return "vb6_CStrDbl(" + expr + ")";
        // 账 #305 §11.153 (第一百七十一刀): Currency 必须在这里有一格。
        // 病: Currency 的 C 存储就是 double (`Dim c As Currency` 的标识符档走 Double ⇒
        // `vb6_CStrDbl(c)`, 10.5 打 10.5 是对的), 但**属性读**那一形经
        // memberReturnTypes 答 Currency (cgen_util_type.cpp:652), 本 switch 没有
        // Currency 臂 ⇒ 落 default 的 vb6_CStrLong((int64_t)double): 10.5 打 "10",
        // 10.5+1 打 "11"。实测 tests/b170.../B170Box.C1 (Currency 属性)。
        // 账 #305 §11.296 (第四百五十九刀): 出口从 vb6_CStrDbl 换成 Currency 的主人
        // vb6_CStrCur —— 15 位 Double 口径对 Currency 是错的: 922337203685477.5807 打
        // "9.22337203685478E+14"、123456789012.3456 丢第 16 位打 "123456789012.346"
        // (真机 A10/A16/E03)。4 位以内的常见值两枚出口同文, 形状漂移由 bless 登记。
        case Vb6Type::Currency: return "vb6_CStrCur(" + expr + ")";
        case Vb6Type::Boolean: return "vb6_CStrBool(" + expr + ")";
        case Vb6Type::Byte:   return "vb6_CStrByte(" + expr + ")";
        case Vb6Type::Date:   return "vb6_CStrDate(" + expr + ")";
        case Vb6Type::Variant: {
            // Fix 049a: inferExprType falls back to Variant for unknown symbols.
            // If the AST node is a known BSTR variable, return as-is to avoid
            // generating vb6_CStr(BSTR_expr) which causes C2440 (BSTR→VARIANT).
            // For all other cases (including actual Variant variables), keep
            // vb6_CStr(expr) which correctly converts VARIANT→BSTR.
            if (node.kind == ASTNodeKind::IdentifierExpr) {
                auto& id = static_cast<IdentifierExpr&>(node);
                std::string lower = id.name;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownBstrVars_.count(lower)) return expr;
            }
            // Fix 084: inferExprType 回退 Variant 的表达式可能是标量(int32_t等)、
            // BSTR 或已是 vb6_VARIANT. 直接 vb6_CStr(expr) 会因实参类型不匹配触发
            // C2440 (如 vb6_CStr((int32_t)GetCurrentThreadId())). 用 vb6_VariantFromValue
            // 按 C 实参类型 _Generic 自动包装: 标量→VariantLong, BSTR→VariantString,
            // 已是 vb6_VARIANT→identity 直通, 再交给 vb6_CStr 统一转 BSTR.
            return "vb6_CStr(vb6_VariantFromValue(" + expr + "))";
        }
        default: return "vb6_CStrLong(" + expr + ")";  // fallback
    }
}

// Fix 194: 字符串型控件属性 (Caption/Text/ToolTipText/MenuCaption) 的写入值必须转 BSTR。
//
// 现象 (用户报的 Form1.frm): `Label1(0).Caption = List1.ListCount` 点一下就
// 0xC000041D (用户回调未处理异常, 进程直接消失); `Label1(1).Caption = List4.ListCount`
// 当 List4 为空时"没反应"(不崩也不改)。
//
// 根因: 生成 `vb6_SetControlText(vb6_CtrlArr_GetAt(&vb6_arr_Label1, 0), vb6_GetListCount(...))`
// —— 第二参形参是 `void* bstr`, 实参却是 int32 计数。于是
//   * 计数 ≠ 0 → SetWindowTextW(hwnd, (BSTR)3) 解引用地址 3 → 访问违例;
//   * 计数 == 0 → 传 NULL → 函数内 `if (bstr)` 为假 → **静默不生效**
//     (这正是"点了没什么反应"的来源, 也是最难查的一种)。
//
// 原来只有"默认属性写入"和"With 块"两条路径手动调了 wrapToBSTR, 控件数组元素具名
// 属性 (`Label1(0).Caption = v`)、WithEvents 变量、显式 Let/Set 这几条都漏了 ——
// 同一缺陷类散在 6 处, 修一处补一处迟早再漏。收敛到本函数: 凡写字符串型控件属性,
// 值一律过这里; 非字符串型属性 (Picture/Value/ListIndex …) 原样返回。
std::string CCodeGen::controlPropValueExpr(const std::string& writeFn,
                                           const std::string& valExpr, Expr& valueNode) {
    if (writeFn.find("SetControlText") != std::string::npos
        || writeFn.find("SetMenuCaption") != std::string::npos
        // 账 (LVStyles FLVStyles.frm Option1_Click): `Frame1.Tag = Index` 的 RHS 是
        // **Integer**，Tag 在 VB6 里是 String ⇒ 必须 CStr 后传 BSTR。此前 Tag/
        // ToolTipText 不在本表内，值原样当指针透传，`vb6_SetControlTag(hwnd, 2)`
        // 里 SysAllocString((BSTR)2) 直接解引用地址 2 → 访问违例，进程无提示退出
        // (点「Collection Lookup Sort」/「IListItem Hack」两个单选即复现)。
        // 两支 setter 的第二形参都是 void* bstrText/bstrTag，语义同为 BSTR。
        || writeFn.find("SetControlTag") != std::string::npos
        || writeFn.find("SetToolTipText") != std::string::npos
        // 账 #399 扩展: FontName 写入直连 vb6_SetControlFontName(hwnd, BSTR) 后，
        // 右值可能是宽字面量 / 普通串；必须按 BSTR 包好（RTL 内部 SysStringLen）。
        || writeFn.find("SetControlFontName") != std::string::npos
        || writeFn == "vb6_SetSelText") {
        return wrapToBSTR(valExpr, valueNode);
    }
    // DTPicker/MonthView 的日期型 setter (Value/MinDate/MaxDate) 在 C 侧收 double 日期序列。
    // VB6 源常把字符串 (Date 文本 / MSHFlexGrid.TextMatrix 等 BSTR 回值) 直接赋过去；
    // 裸 BSTR 指针传给 double 形参编译期 C2440，运行期也拿不到日期。统一经 vb6_CDate
    // 换算 (字符串走 VariantString 装箱; 非法日期按 VB6 运行期错误 13 处理)。
    if (writeFn == "vb6_DTP_SetValue" || writeFn == "vb6_DTP_SetMinDate"
        || writeFn == "vb6_DTP_SetMaxDate" || writeFn == "vb6_MV_SetValue") {
        const bool rhsStr = inferExprType(valueNode) == Vb6Type::String
            || valExpr.compare(0, 8, "vb6_BSTR") == 0
            || valExpr.find("GetTextMatrix") != std::string::npos;
        if (rhsStr) {
            return "vb6_CDate(vb6_VariantString((BSTR)(const void*)(" + valExpr + ")))";
        }
        // Non-string operands (bare Date double / Long) keep the original shape.
        return valExpr;
    }
    // Fix <vbeclipse> 2026-10-06: Picture 属性写遇到 Variant 载体实参 (如
    // `Set imgA.Picture = LoadResPicture(...)` — LoadRes* 实装后返回 vb6_VARIANT)
    // 时按对象解包, 与赋值路 (Fix 038b-6 名单) 同口径; 否则 C2172 "实参不是指针"。
    if (writeFn == "vb6_SetControlPicture" || writeFn == "vb6_SetControlPictureFromCom") {
        if (isVariantSlot(valExpr, nullptr)) {  // P1.3: ast 不可得 (valExpr 为形参, 与 valueNode 对应关系非本地可见)
            return "vb6_VariantToObjectVal(" + valExpr + ")";
        }
    }
    // 账 (prjNewAniGif ucGIF.ctl:1633): 晚绑定成员读默认发 vb6_ComGetStringProp
    // (C 侧返回 wchar_t*, 即 BSTR), 而控件属性写的形参多是数值 —— 指针被当整数
    // 直接递进去。实测 `tmrGIF.Interval = colFrames(uAniFrame).frameDelay`
    // (frameDelay 声明 As Integer) 发成
    //   vb6_SetTimerInterval(hwnd, vb6_ComGetStringProp(...))
    // ⇒ SetTimer 周期 = BSTR 指针截断值, 定时器此后不再按 10ms 触发, 动画停在
    //   帧 2 (标签 `帧: 2` 不再前进, 1.2s 内 192 采样点 moved=0)。
    // 数值 setter 一律过 Variant 解箱 (BSTR 档走 vb6_Val, 与 VB6 的 CLng 同语义);
    // 字符串落点的 setter 在上面两支已返回, 不受影响。
    // CS Internet Tools: `ws1.LocalPort = port3.text` (String -> numeric port setter)
    if (writeFn == "vb6_Ws_SetLocalPort" || writeFn == "vb6_Ws_SetRemotePort") {
        if (inferExprType(valueNode) == Vb6Type::String
            || valExpr.rfind("vb6_BSTR", 0) == 0
            || valExpr.rfind("vb6_GetControlText(", 0) == 0) {
            return "(int32_t)vb6_Val((BSTR)(const void*)(" + valExpr + "))";
        }
    }
    if (valExpr.rfind("vb6_ComGetStringProp(", 0) == 0
        && writeFn.find("SetControlPicture") == std::string::npos
        && writeFn.find("SetControlFontName") == std::string::npos
        && writeFn.find("SetListItem") == std::string::npos) {
        return "vb6_VariantToLong(vb6_VariantString(" + valExpr + "))";
    }
    // 账 (Outlook2013 frmTimeZone:310/381): Boolean 档控件属性写
    // (`chk.Enabled = IsAutoAdjustDaylight_Exists(tzi)`) 的右值是 **Variant 回值
    // 过程调用** (VB 未声明返回类型 ⇒ C 侧交回 vb6_VARIANT 结构体) 时按 Bool 折算
    // —— 裸传 int16_t 形参 = C2440。
    // ⚠ 判据必须收窄到「**本模块用户过程**的调用」(vb6_<本模块>_<Proc>(...)):
    // inferExprType 对 IIf/GetCheckValue 这类也答 Variant, 但它们的发码是
    // vb6_IIfLong/vb6_GetCheckValue (交 int32_t), 折 vb6_VariantToBool 反而
    // C2440 (frmEditEvent:465 实测)。
    // 账 #305 第三百四十五刀: 数值几何写 (Left/Top/Width/Height, 缇) 的右值是
    // **Variant 回值内置函数** (GetSetting 返回 BSTR) —— BSTR 指针被当地址/坐标
    // 直传 (GUISample `Me.Width = GetSetting(...)` → x=32767 屏外, 用户看不到窗口)。
    // VariantToLong 的 BSTR 档走 vb6_Val 解析, 与 VB6 的 CLng 同语义。
    if (writeFn == "vb6_SetControlLeft" || writeFn == "vb6_SetControlTop"
        || writeFn == "vb6_SetControlWidth" || writeFn == "vb6_SetControlHeight") {
        if (inferExprType(valueNode) == Vb6Type::Variant || isVariantSlot(valExpr, nullptr)  // P1.3: ast 不可得 (valExpr 为形参)
            || valExpr.compare(0, 15, "vb6_GetSetting(") == 0) {
            return "vb6_VariantToLong(vb6_VariantFromValue(" + valExpr + "))";
        }
    }
    if (writeFn == "vb6_SetControlEnabled" || writeFn == "vb6_SetControlVisible") {
        const std::string modProcPrefix = "vb6_" + cIdent(moduleName_) + "_";
        // 账 (Outlook2013 frmProperties.frm:253): Boolean 档控件属性写
        // (`cmbEndTime.Visible = IIf(chkAllDayEvent.Value = 1, False, True)`) 的右值
        // 现在会发成 vb6_IIfVariant —— 两支含 Boolean 时 IIf 按 VB6 口径交「被选中
        // 那一支自己的子类型」(第二百七十五刀), 整只 vb6_VARIANT 裸递给 int 形参 ⇒
        // C2440。判据交给 isVariantSlot (名单由 RTL 声明派生, 含 vb6_IIfVariant),
        // 不拿 inferExprType 猜: 它对 vb6_IIfLong 也答 Variant, 折 Bool 反而 C2440
        // (frmEditEvent:465 的旧账)。本模块用户过程那一档单独留着 (预扫描可能没登记)。
        if (isVariantSlot(valExpr, nullptr)
            || (inferExprType(valueNode) == Vb6Type::Variant
                && valExpr.compare(0, modProcPrefix.size(), modProcPrefix) == 0)) {
            return "vb6_VariantToBool(" + valExpr + ")";
        }
    }
    if (writeFn == "vb6_SetSelStart" || writeFn == "vb6_SetSelLength"
        || writeFn == "vb6_SetListIndex") {
        // b954: `Text1.SelStart = IIf(Text1.SelStart = 0, 0, Text1.SelStart - 1)`
        // 的右值是 Variant 回值 (vb6_IIfVariant)；setter 收 int32_t，裸递 C2440。
        if (isVariantSlot(valExpr, nullptr)
            || inferExprType(valueNode) == Vb6Type::Variant) {
            return "vb6_VariantToLong(vb6_VariantFromValue(" + valExpr + "))";
        }
    }
    if (writeFn == "vb6_SetCheckValue" || writeFn == "vb6_SetOptionValue"
        || writeFn == "vb6_SetMenuChecked") {
        // CS Internet Tools FrmSettings/FrmMain: Check1.Value = maximized (real vb6_VARIANT).
        // Do NOT box int-returning expressions like vb6_IIfLong(...) that merely infer as
        // Variant (Charts ucTreeMaps / VBFlexGridDemo regression: C2440 int32_t -> vb6_VARIANT).
        bool actualVariantVal = isVariantSlot(valExpr, nullptr);
        if (!actualVariantVal && valueNode.kind == ASTNodeKind::IdentifierExpr) {
            std::string vLower = Symbol::toLower(static_cast<IdentifierExpr&>(valueNode).name);
            actualVariantVal = knownVariantVars_.count(vLower) != 0;
        }
        if (actualVariantVal) {
            return "vb6_VariantToBool(" + valExpr + ")";
        }
    }
    if (writeFn == "vb6_SetSelected" || writeFn == "vb6_SetItemData") {
        // 账 #305 第381刀: `.Selected(i) = <Variant>` / `.ItemData(i) = <Variant>` 的右值常是
        // Variant 回值 (如 `IIf(...)` → vb6_IIfVariant)。vb6_SetSelected(hwnd,int,int selected)/
        // vb6_SetItemData(hwnd,int,int) 收标量形参, 裸递 vb6_VARIANT → C2440 (demo 4998)。判据走
        // isVariantSlot (名单由 RTL 声明派生, 含 vb6_IIfVariant), 与上面 Enabled/Visible 同一口径。
        // Selected 是布尔档折 Bool; ItemData 是 Long 档折 Long。
        if (isVariantSlot(valExpr, nullptr)) {
            return writeFn == "vb6_SetSelected"
                       ? ("vb6_VariantToBool(" + valExpr + ")")
                       : ("vb6_VariantToLong(vb6_VariantFromValue(" + valExpr + "))");
        }
    }
    // b935: 滚动条/进度条数值属性 setter 形参是 int / int32_t. 右值可能是 b931 改发的
    // vb6_VarSubV(...) / vb6_VarDivV(...) 等 C 类型为 vb6_VARIANT 的裸 COM 算术
    // (ucSegmentedControl PropPagSC: VScroll1.Max = oSC.Object.Height - ScaleHeight),
    // 裸传给 int 形参 C2440. 与上方几何/布尔档同一口径: Variant 解箱到 Long.
    if (writeFn == "vb6_SetScrollMax" || writeFn == "vb6_SetScrollMin"
        || writeFn == "vb6_SetScrollValue" || writeFn == "vb6_SetSmallChange"
        || writeFn == "vb6_SetLargeChange"
        || writeFn == "vb6_SetProgressBarMin" || writeFn == "vb6_SetProgressBarMax"
        || writeFn == "vb6_SetProgressBarValue"
        || writeFn == "vb6_SetProgressBarOrientation"
        || writeFn == "vb6_SetProgressBarScrolling") {
        if (isVariantSlot(valExpr, nullptr) ||
            inferExprType(valueNode) == Vb6Type::Variant) {
            return "vb6_VariantToLong(vb6_VariantFromValue(" + valExpr + "))";
        }
    }
    // .ctl 的 UserControl_ReadProperties 里大量形如
    //   Txt.BackColor = PropBag.ReadProperty("BackColor", ...)
    //   Txt.ForeColor = PropBag.ReadProperty("ForeColor", ...)
    //   Txt.Alignment = PropBag.ReadProperty("Alignment", 0)
    // 右值直接是 vb6_ComCall(PropBag, L"ReadProperty", ...)（堆上 VARIANT*，不是
    // vb6_VARIANT 槽，isVariantSlot 不认）。以前裸传给整数形参，取的是指针低位当
    // 颜色/对齐值 —— SnowCalcBox 的 Txt 背景变成各不相同的随机纯色（绿/橄榄/橙…）。
    // 对这些数值型控件 setter 统一拆 VARIANT→Long。
    {
        const size_t sRawCom = valExpr.find_first_not_of(" \t\r\n(");
        bool rawCom = false;
        if (sRawCom != std::string::npos) {
            static const char* const rawComPrefixes[] = {
                "vb6_ComCall(", "vb6_ComCallByDispid(",
                "vb6_ComGetProp(", "vb6_ComGetPropArg("
            };
            for (const char* pr : rawComPrefixes) {
                if (valExpr.compare(sRawCom, strlen(pr), pr) == 0) { rawCom = true; break; }
            }
        }
        if (rawCom) {
            if (writeFn == "vb6_SetControlBackColor"
                || writeFn == "vb6_SetControlForeColor"
                || writeFn == "vb6_SetAlignment"
                || writeFn == "vb6_SetControlEnabled"
                || writeFn == "vb6_SetControlVisible"
                || writeFn == "vb6_SetBorderStyle"
                || writeFn == "vb6_SetMousePointer"
                || writeFn == "vb6_SetTabIndex"
                || writeFn == "vb6_SetTabStop"
                || writeFn == "vb6_SetTimerInterval"
                || writeFn == "vb6_SetTimerEnabled"
                || writeFn == "vb6_SetMultiLine"
                || writeFn == "vb6_SetScrollBars"
                || writeFn == "vb6_SetMaxLength"
                || writeFn == "vb6_SetLocked"
                || writeFn == "vb6_SetSelStart"
                || writeFn == "vb6_SetSelLength"
                || writeFn == "vb6_SetListIndex") {
                return "vb6_VariantToLong(vb6_VariantFromComResult(" + valExpr + "))";
            }
        }
    }
    return valExpr;

}


std::string CCodeGen::mapBinaryOp(BinaryOp op) const {
    switch (op) {
        case BinaryOp::Or:     return "|";    // VB6 Or = 位或
        case BinaryOp::Xor:    return "^";    // VB6 Xor = 位异或
        case BinaryOp::And:    return "&";    // VB6 And = 位与
        case BinaryOp::Eq:     return "==";
        case BinaryOp::Neq:    return "!=";
        case BinaryOp::Lt:     return "<";
        case BinaryOp::Gt:     return ">";
        case BinaryOp::Le:     return "<=";
        case BinaryOp::Ge:     return ">=";
        case BinaryOp::Add:    return "+";
        case BinaryOp::Sub:    return "-";
        case BinaryOp::Mod:    return "%";
        case BinaryOp::Mul:    return "*";
        case BinaryOp::Div:    return "/";
        case BinaryOp::Is:     return "==";   // 对象引用比较
        // C3 扩展 (ai/032): 移位。正常路径在 visit(BinaryExpr&) 里被 RTL helper 接管
        // (计数屏蔽 + 有符号性), 这里只是给 Select Case/其它按 op 取字符串的调用点
        // 一个正确答案, 免得它们拿到 "/* unhandled BinaryOp */"。
        case BinaryOp::Shl:    return "<<";
        case BinaryOp::Shr:    return ">>";
        // 以下运算符在visit(BinaryExpr&)中已特殊处理, 此处不应到达
        case BinaryOp::Concat: return "/* CONCAT */";
        case BinaryOp::IntDiv: return "/* INTDIV */";
        case BinaryOp::Pow:    return "/* POW */";
        case BinaryOp::Eqv:    return "/* EQV */";
        case BinaryOp::Imp:    return "/* IMP */";
        case BinaryOp::Like:   return "/* LIKE */";
        default:               return "/* unhandled BinaryOp */";
    }
}

} // namespace vb6c3
