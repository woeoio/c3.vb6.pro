#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_decl_func.cpp: FunctionDecl 声明生成 ---
// 由 src/backend/decl/cgen_decl_proc.cpp 拆出（2026-09-17），纯搬移、零行为改动。


void CCodeGen::emitImplicitReDimArrayDecl(const std::string& n, const std::string& nLower,
                                         Vb6Type elemType) {
    std::string cName = cIdent(n);
    if (!isShadowForcedVarName(n)) c_.emitLine("#undef " + cName);
    c_.emitLine("vb6_SafeArray1D* " + cName + " = NULL;  /* 隐式 ReDim 数组 */");
    knownLocalVars_.insert(nLower);
    knownArrays_.insert(nLower);
    arrayElemTypes_[nLower] = elemType;
    arrayDimCounts_[nLower] = 1;
    if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(nLower);
    trackArrayCarrierForRelease(cName, n);
}

void CCodeGen::visit(FunctionDecl& node) {
    bumpInferEpoch();   // ai/030 续: 过程入口推推断缓存 epoch (形参/局部表在这里重建)
    // 泛型模板 (tB, G2/G3): 模板本体不发码 (泛型器注入特化副本)
    if (!node.typeParams.empty()) return;
    // ai/vb-asm-extension-spec: Asm 块过程 → x64 独立 MASM 过程 / x86 内联 __asm 块
    if (tryEmitAsmProc(node.name, node.access, node.params, node.returnType.get(),
                       node.body, node.loc, node.isNaked)) return;
    std::string sig = makeProcSignature(node);

    // Fix 055: Form事件处理函数不能为static, 因为wndproc用extern引用它们
    bool isFormEventFunc = isFormModule_ && node.name.find("Form_") == 0;
    // Fix 089e: 仅 Private 成员编译为 static (Friend/Public 跨模块可调用)
    if (node.access == AccessLevel::Private && !isFormEventFunc && !isImplementsProcName(node.name)) {
        c_.emitLine("static " + sig + " {");
    } else {
        c_.emitLine(sig + " {");
    }

    c_.indent();
    // b907: 对 Nothing 调用类 Function 在 VB6 抛运行时错误 91，不是读 NULL me。
    if (isClassModule_) {
        std::string nullRet = mapTypeRef(node.returnType.get());
        c_.emitLine("if (!me) { vb6_ErrRaise(91, NULL, NULL); " + nullRet
                    + " vb6_null_ret_ = {0}; return vb6_null_ret_; }");
    }

    // 查找符号获取参数信息 (重载组内按声明位置取本变体, 无重载时等价旧 lookupModule)
    auto* sym = symTab_.lookupModuleOverloadByLoc(node.name, node.loc);
    currentProc_ = sym;

    // Fix 056b: 清理局部数组注册 (模块级/类成员数组跨过程保留)
    clearProcArrayTracking();
    ansiTempsToFree_.clear();
    ansiOutParams_.clear();
    slotsToRelease_.clear();  // tB Interface B05 / 账 #305 §B218 (甲) 腿④
    // 账 #305 §B218 (甲) 第一百五十六刀: 「这档局部数组的载体能不能在出口销毁」在过程入口
    // 一次答完 (登记表在发尾之前没人再问), 登记口只照结论决定要不要发那一发销毁。
    scanLocalArrayEscapes(node.body);
    ansiCounter_ = 0;
    asmMixedBlockCounter_ = 0;   // ai/vb-asm-extension-spec 项2: 混排片段序号按过程重置
    knownBstrVars_.clear();
    knownDoubleVars_.clear();
    knownSingleVars_.clear();
    knownDateVars_.clear();   // Fix 175
    knownCurrencyVars_.clear();   // §11.158 第一百七十五刀
    knownBoolVars_.clear();     // ai/022 W1
    knownByteVars_.clear();     // 账 #123
    knownIntVars_.clear();       // ai/009 5.10
    knownIntConsts_.clear();     // C30-10 第三十四刀: Const 的 Integer 档名单 (per-过程)
    knownNarrowIntVars_.clear(); // ai/032: SByte/UInteger/ULong/ULongLong 专属表
    knownLongVars_.clear();
    knownLongPtrVars_.clear();  // Bug #2 fix: 也清空LongPtr集合
    knownPictureVars_.clear();
    currentParamNames_.clear();
    knownVariantVars_.clear();
    procObjectVars_.clear();  // §11.280: 本过程 Object 变量/形参表 —— 与变体表同点清
    // M22-fix: 只清空UDT变量map(旧条目会冲突), set类型不清空(WithEvents等模块级条目需跨过程保留)
    knownUdtVars_.clear();
    knownFixedStringLen_.clear();
    fixedStrArrayElemLen_.clear();  // §11.232: 局部定长串数组的元素宽度（过程级）
    // Fix 010o: 清空局部变量集合
    knownLocalVars_.clear();
    procNonArrayLocalVars_.clear();
    knownNewVars_.clear();
    knownNewVars_.insert(moduleNewVars_.begin(), moduleNewVars_.end());
    // C30-10 第三十刀: 模块/类级的 As New <外部 ProgID> 惰性表同样带进过程作用域。
    knownNewProgIdVars_.insert(moduleNewProgIdVars_.begin(), moduleNewProgIdVars_.end());  // Fix 090v
    // Fix 091m: 回灌模块级 Variant 变量 (knownVariantVars_ 已被 clear)
    knownVariantVars_.insert(moduleVariantVars_.begin(), moduleVariantVars_.end());
    knownByRefParams_.clear();  // Fix 081g
    // Fix 160w: 过程入口重置 COM 属性派发标记与 With 栈 — 上一个过程的 WithMemberExpr
    // 值 (如 `.Result`, `PropCellFont.Size`) 只把对象表达式留在 lastExpr_, 成员名挂
    // 在 comObjExpr_/comMemberName_/isComMarker_… 若不清, 会泄漏到下一个过程被其
    // BinaryExpr/赋值误当作 COM 属性读取 → C2065 (_vb6_with_14/_vb6_with_15,
    // Command5_Click -> Command10_Click) / C2440 (vb6_ComIface_Font*→float).
    isComMarker_ = false;
    comObjExpr_.clear();
    comMemberName_.clear();
    isEarlyBoundCom_ = false;
    earlyBoundSym_ = nullptr;
    withObjectVars_.clear();
    withObjectInfoStack_.clear();
    // 账 #305 #408: 形参名册按过程重开 (上面那张表全程不清空)。
    procObjectFormals_.clear();
    // 第357刀: 同 cgen_decl_prop/proc —— 擦掉上一过程登记的类形参档, 防 knownClassVars_
    // 同名跨过程泄漏把裸变量误展开成工程类默认成员 (emitObjectBareVariant285)。
    for (const std::string& cf357 : procClassFormals_) knownClassVars_.erase(cf357);
    // 账 #305 第399刀: 擦掉上一过程登记的控件类型形参档 (按过程重开, 同 procClassFormals_)。
    for (const std::string& cvf399 : ctrlVarFormals_) ctrlVarType_.erase(cvf399);
    ctrlVarFormals_.clear();
    formObjFormals_.clear();
    procClassFormals_.clear();  // 账 #305 §B218 (甲): 与上面那张同一条"按过程重开"
    // 账 #305 #408: 模块级那一档先恢复进来, 下面形参那一档的遮蔽才只吃本过程。
    knownClassVars_.insert(moduleClassVars_.begin(), moduleClassVars_.end());
    // Fix 010r/010r-10: 类模块中注册me到knownClassVars_ (使Me.Method()正确分发)
    // 改为map赋值: me → 当前模块名(类名)
    if (isClassModule_) knownClassVars_["me"] = moduleName_;
    // P6.11: 恢复类模块成员变量类型 (clear后从持久化集合恢复)
    knownBstrVars_.insert(classBstrMembers_.begin(), classBstrMembers_.end());
    // 账 #118: 同上, 模块级定长串也要跨过程恢复 —— 否则第一个过程一入口
    // `knownFixedStringLen_.clear()` 就把 declaration 阶段那条登记抹了
    // (`Private gT As String * 5` 的 `gT = "ab"` / `Len(gT)` 双双退回动态串口径)。
    knownFixedStringLen_.insert(moduleFixedStringLen_.begin(), moduleFixedStringLen_.end());
    fixedStrArrayElemLen_.insert(moduleFixedStrArrayElemLen_.begin(), moduleFixedStrArrayElemLen_.end());  // §11.232
    knownDoubleVars_.insert(classDoubleMembers_.begin(), classDoubleMembers_.end());
    knownLongVars_.insert(classLongMembers_.begin(), classLongMembers_.end());
    // 账 #305 §B183: Integer 类字段的窄档名单也要在过程入口恢复一份，否则裸名成员左值问「有多窄」只查到放宽档。
    knownIntVars_.insert(classIntMembers_.begin(), classIntMembers_.end());
    // C30-10 第三十四刀: 模块级 Const 的 Integer 档回灌 (clear 之后必须重新种上)
    knownIntConsts_.insert(moduleIntConsts_.begin(), moduleIntConsts_.end());
    // Fix 010n: 恢复类模块UDT成员变量 (knownUdtVars_被clear后需要从classUdtMembers_恢复)
    knownUdtVars_.insert(classUdtMembers_.begin(), classUdtMembers_.end());
    // Fix 010n (扩展): 恢复普通模块模块级UDT变量 (同 classUdtMembers_ 机制)
    knownUdtVars_.insert(moduleUdtMembers_.begin(), moduleUdtMembers_.end());

    // M22-fix: 注册参数中的UDT/类/接口变量到跟踪集合
    for (auto& p : node.params) {
        { std::string lk = p->name; std::transform(lk.begin(), lk.end(), lk.begin(), ::tolower); currentParamNames_.insert(lk); }  /* b910: 形参名遮蔽同名全局符号 (仅出参左值判定用) */
        // Fix 081g: Register ByRef params for For-loop dereference fix
        if (!p->isByVal) {
            std::string brKey = p->name;
            std::transform(brKey.begin(), brKey.end(), brKey.begin(), ::tolower);
            knownByRefParams_.insert(brKey);
        }
        // Fix 084m: 无类型子句的 Optional 参数 (如 Optional RecordsAffected) 默认是
        // Variant, C 类型 vb6_VARIANT*; 必须注册到 knownVariantVars_,
        // 否则 `RecordsAffected = 123` 生成裸赋值 → C2440 (cDataBase Exec).
        if (!p->asType) {
            std::string pLower = p->name;
            std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);
            knownVariantVars_.insert(pLower);
        }
        // 账 #118: 形参若与模块级定长串同名也算遮蔽 —— 先撤掉过程入口恢复进来的那条
        // (定长形参下面那一格会重新登记, 非定长就该撤)。
        {
            std::string pShadowFs = p->name;
            std::transform(pShadowFs.begin(), pShadowFs.end(), pShadowFs.begin(), ::tolower);
            knownFixedStringLen_.erase(pShadowFs);
        }
        // 账 #118 ③: 定长串形参。`Sub S(ByVal x As String * 4)` 的 typeRef 是
        // FixedStringTypeRef **不是** SimpleTypeRef ⇒ 下面整条登记链 (BSTR 桶、长度桶)
        // 全部跳过, 于是过程体内:
        //   · `Debug.Print x` 落"按数值解包"那条 → `vb6_DebugWriteLong((int32_t)x)`
        //     —— 把 BSTR 当数值打, x64 上还要把指针截成 32 位;
        //   · `Len(x)` 落 sizeof 兜底 → 发成**指针宽度** (x64 读 8 / x86 读 4), VB6 应为 4。
        // C 侧形参类型本来就对 (mapTypeRef 的 FixedStringTypeRef 分支给 BSTR), 这里只补登记。
        if (p->asType && p->asType->kind == ASTNodeKind::FixedStringTypeRef) {
            std::string pFsLower = p->name;
            std::transform(pFsLower.begin(), pFsLower.end(), pFsLower.begin(), ::tolower);
            knownBstrVars_.insert(pFsLower);
            emitExpr(*static_cast<FixedStringTypeRef&>(*p->asType).length);
            if (!lastExpr_.empty()) knownFixedStringLen_[pFsLower] = lastExpr_;
        }
        if (p->asType && p->asType->kind == ASTNodeKind::SimpleTypeRef) {
            auto& simpleP = static_cast<SimpleTypeRef&>(*p->asType);
            std::string pLower = p->name;
            std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);

            // 账 #305 #408: 这一档形参在 C 侧是裸对象指针 (void*), 把名字记进本过程名册, 让类推断先落空。
            if (Symbol::toLower(simpleP.name) == "object") {
                procObjectFormals_.insert(pLower);
                // 账 #305 #408: 同上面 UDT 形参那一格的形状 —— 名字在本过程是裸对象指针,
                // 把按名那张表里**别的**登记撤掉 (成员读那几站是直接查表的)。
                knownClassVars_.erase(pLower);
            }
            // P20-44: `As DataObject` 形参 → 记入 dataObjectParams_, 成员访问改道 RTL
            if (Symbol::toLower(simpleP.name) == "dataobject")
                dataObjectParams_.insert(pLower);
            // Fix 161f: 带命名空间限定的 COM 形参类型 (ComctlLib.ColumnHeader /
            // MSComctlLib.ListImage 等) — 用与 mapTypeRef **同一个**类型查找
            // (lookupTypeSymbol, 含 $ty 回退) 按全名→末段逐个试; 早先用
            // symTab_.lookupModule(全名) 查不中 ⇒ 形参不进 knownTypedComVars_
            // ⇒ 成员读落 M22 裸名 vb6_ColumnHeader_Index → C2065
            // (extlist ListView1_ColumnClick 实测)。
            std::string pLookup161f = simpleP.name;
            size_t pDot161f = pLookup161f.find('.');
            if (pDot161f != std::string::npos) pLookup161f = pLookup161f.substr(pDot161f + 1);
            auto* pSym = lookupTypeSymbol(simpleP.name);
            if (!pSym && pLookup161f != simpleP.name) pSym = lookupTypeSymbol(pLookup161f);
            // Fix <vbeclipse> rev7: 工程类名表兜底 —— 同 cgen_decl_proc.cpp 同款。
            // `ByRef View As View` / `ByRef Folder As Folder` 是跨模块 .cls 形参,
            // 本过程作用域查不到 ⇒ 形参不进 knownClassVars_ ⇒ 过程体内成员访问
            // 走"模块限定"路径丢实参 (C2224)。
            if (!pSym || pSym->kind != SymbolKind::Class) {
                const std::string projClsP092r = projectClassNameOf(simpleP.name);
                if (!projClsP092r.empty()) registerClassFormal(pLower, projClsP092r);
            }
            if (pSym && pSym->kind == SymbolKind::UserDefinedType) {
                knownUdtVars_[pLower] = "vb6_type_" + cIdent(pSym->name.empty() ? simpleP.name : pSym->name);
            } else if (pSym && pSym->kind == SymbolKind::Class) {
                registerClassFormal(pLower, pSym->name);
            } else if (pSym && (pSym->kind == SymbolKind::ComClass || pSym->kind == SymbolKind::ComInterface)) {
                // Fix <vbeclipse>-2: 本工程有同名类模块 ⇒ 类型名指工程类, 走原生
                // (VB6: 工程内定义优先于引用库). 类型库自动加载会把 Shell32 的
                // coclass Folder / ScrRun 的 Dictionary 注进每个模块且 isExternal=false,
                // 若登记进 knownTypedComVars_ 就会把原生 vb6_cls_<Name>* 当 IDispatch
                // 解 vtable (ucPerspective CreateFolder 的 `With Folder.Views` →
                // 0xC0000005). 判据与 mapTypeRef 同源: projectClassNameOf.
                const std::string projCls2 = projectClassNameOf(simpleP.name);
                if (!projCls2.empty()) {
                    registerClassFormal(pLower, projCls2);
                } else {
                    knownTypedComVars_[pLower] = pSym;
                }
            }
            auto* pSym2 = symTab_.lookup(pLookup161f);
            if (pSym2 && pSym2->kind == SymbolKind::Class && pSym2->isInterface) {
                knownIfaceVars_[pLower] = pSym2->name;
                // 账 #305: 同一枚形参在**新式**那张名册里也要有名字。接口被 A2 归一之后它的
                // C 类型是薄指针 `vb6_ivref_<I>*`, 没有 `.vtbl` / `.obj` 两格; 只登 legacy
                // 名册会让 `target.Value()` 落成 `target.vtbl->Value(target.obj)` ⇒ cl C2039
                // (k172_viewarg 实测, R4 放宽 A2 之后)。判据只问形状主人 ivrefCType, 不另立名单。
                if (!ivrefCType(pSym2->name).empty()) knownIvrefVars_[pLower] = pSym2->name;
            }
            // Fix 161f: `Sub RefillList(lv As ListView)` —— 形参类型名就是内置
            // ListView 控件 (含 ComctlLib.ListView 这种限定写法, 与
            // frm_parser_util.cpp:186 的 `lower.find("listview")` 同口径)。
            // 这类槽在 C 侧**本身就是 HWND** (调用点传 vb6_hwnd_ListView1),
            // 登记后 `lv.ListItems` / `With lv` 才能改道 vb6_ListView_ListItems(lv)
            // 的真集合对象; 不登记就落 vb6_ComGetObjectProp(lv, …) = 拿 HWND 当
            // IDispatch 用 —— 编得过, 运行期集合全空 (extlist: 窗口起来但 0 行)。
            if (Symbol::toLower(simpleP.name).find("listview") != std::string::npos)
                listViewSlotVars_.insert(pLower);
            // 账 #305 第399刀: `As <标准控件类>` 形参 → 登记 ctrlVarType_ (成员读/索引/方法/写各点认它)。
            { FrmControlType cvc399 = controlTypeFromName(simpleP.name);
              if (cvc399 != FrmControlType::Unknown) { ctrlVarType_[pLower] = cvc399; ctrlVarFormals_.insert(pLower); } }
            {
                std::string pFormTy = Symbol::toLower(simpleP.name);
                if (pFormTy.compare(0, 3, "vb.") == 0) pFormTy = pFormTy.substr(3);
                if (pFormTy == "form" || pFormTy == "mdiform") formObjFormals_.insert(pLower);
            }
            // 注册BSTR/Double/Long类型参数到类型跟踪集合
            Vb6Type paramType = typeSys_.resolveTypeName(simpleP.name);
            if (paramType == Vb6Type::String) knownBstrVars_.insert(pLower);
            // Fix 123b: Currency/Single/Date 形参同属 C double 组 — 此前漏注册,
            // inferExprType(形参) 落符号表查找 (129 模块工程里同名符号撞车) 或
            // Variant → RaiseEvent 实参打包误走 BSTR 分支 (cZipArchive
            // frFireProgress 的 Current/Total As Currency → vb6_BSTR_FromStr(double)
            // C2440, cZipArchive.c 2341/2343).
            else if (paramType == Vb6Type::Double || paramType == Vb6Type::Currency
                     || paramType == Vb6Type::Single || paramType == Vb6Type::Date) {
                knownDoubleVars_.insert(pLower);
                // Fix 175: Date 形参额外登记 —— C 层 Date/Double 同型, 只按
                // C 类型串分派会让 inferExprType 看不见 Date (打出序列号)。
                if (paramType == Vb6Type::Date) knownDateVars_.insert(pLower);
                // §11.158 第一百七十五刀: Currency 形参也是 double 承载, 需另登记
                // 才能让赋值站认出「定点 4 位」(currencyAssignWrap)。
                if (paramType == Vb6Type::Currency) knownCurrencyVars_.insert(pLower);
            }
            else if (paramType == Vb6Type::Long || paramType == Vb6Type::Integer || paramType == Vb6Type::Boolean
                     || paramType == Vb6Type::Byte) {
                knownLongVars_.insert(pLower);
                // 账 #305 §B182: Integer 形参也要进窄档表 —— knownIntVars_ 是 narrowTargetTypeOf
                // 「这个左值有多窄」的唯一问句, 缺这一档就不套 vb6_ChkInt ⇒ C 把 40000 静默截成
                // -25536, 而 ByRef 那形还把它写回调用方的变量。口径同 Fix 175 的 Date、账 #123 的
                // Byte: 放宽档登记过不等于窄档看得见。
                if (paramType == Vb6Type::Integer) knownIntVars_.insert(pLower);
                // ai/022 W1: 布尔形参另登记一份 (口径同 Fix 175 的 Date 形参)
                if (paramType == Vb6Type::Boolean) knownBoolVars_.insert(pLower);
                // 账 #123: Byte 形参一并进这一支 (口径同 ai/022 W1 的 Boolean —— C 型不同串
                // 就永远看不见 ⇒ 比较被当 Variant 取地址)。另登记一份到 knownByteVars_,
                // inferExprType 先判 Byte 那张表, 所以这里进 knownLongVars_ 不会把它读成 Long。
                if (paramType == Vb6Type::Byte) knownByteVars_.insert(pLower);
            }
            // ai/032: SByte/UInteger/ULong/ULongLong 形参走专属表 (口径同账 #123 的 Byte
            // —— C 型不同串就永远看不见; 局部/形参在 symTab_ 里不可达, 只能靠登记)。
            else if (isNarrowIntVbType(paramType)) knownNarrowIntVars_[pLower] = paramType;
            // Bug #2 fix: LongPtr 参数注册到独立集合
            // Fix 084m: LongLong 同路 —— 二者都是标量整数 (intptr_t / int64_t), 表达式侧
            // 需要绕开 Variant 分派走直接 C 运算, 复用同一集合即可 (宽度由 C 整型提升决定)。
            else if (paramType == Vb6Type::LongPtr || paramType == Vb6Type::LongLong) knownLongPtrVars_.insert(pLower);
            // Fix 035: Variant 参数也要注册, 否则 `(*X) = concrete` 赋值不会触发
            // wrapVariantValue 包装, 导致 C2440 (ByRef Variant 参数写穿透场景).
            else if (paramType == Vb6Type::Variant) knownVariantVars_.insert(pLower);

            // Fix 023c: 注册 void* 参数 (As Object / As Collection / 外部 COM 类型如
            // ADODB.Recordset / Scripting.Dictionary 等) 到 knownObjectVars_ —
            // 让成员访问走 COM dispatch (vb6_ComCall / vb6_ComGet*Prop),
            // 而非直接 obj.member 字段访问, 避免 C2224 (void* 上 .member).
            // 仅当参数未被前面分支精确注册为 Class / ComClass / Interface / UDT 时
            // 才查 C 类型, 避免对 vb6_cls_* / vb6_ComIface_* 等 C 类型参数的错误
            // 注册. 与 visit(VariableDecl) line 651-656 行为一致 (局部 void* 同样注册).
            // Fix <VBFlexGridDemo>: UDT 形参**优先**登记 (必须排在 knownClassVars_ 守卫
            // 之前)。knownClassVars_ 全程不清空 (全后端无一处 .clear()/.erase()), 于是
            // VBFlexGridBase.bas:332 `Dim This As VBFlexGrid` 把 "this" 留在里面, 跨模块
            // 泄漏到 VTableHandle.bas 的 `ByRef This As VTableIPAODataStruct` —— 形参被当
            // 工程类实例, `This.OriginalIOleIPAO` 走类成员分发找不到该成员 ⇒ 回落 COM
            // 后期绑定 vb6_ComGetObjectProp((*This), …) —— 实参是结构体值不是指针 ⇒
            // C2172×20 (VTableHandle.c)。UDT 与类互斥, 故这里直接擦掉残留的类条目。
            {
                std::string udtCTypeF = mapTypeRef(p->asType.get());
                while (!udtCTypeF.empty() && (udtCTypeF.back() == '*' || udtCTypeF.back() == ' '))
                    udtCTypeF.pop_back();
                if (udtCTypeF.compare(0, 9, "vb6_type_") == 0) {
                    knownUdtVars_[pLower] = udtCTypeF;
                    // 与 UDT 互斥的那几张表全程不清空 (全后端无一处 .clear()), 同名形参
                    // 会从别的模块/过程泄漏过来, 且它们的判定分支都排在 obj_dispatch 的
                    // UDT 字段分支 (Fix 031) 之前 ⇒ 必须一并擦掉, 否则补登记无效。
                    knownClassVars_.erase(pLower);
                    knownTypedComVars_.erase(pLower);
                    knownIfaceVars_.erase(pLower);
                    knownIvrefVars_.erase(pLower);
                    knownObjectVars_.erase(pLower);
                    knownVariantVars_.erase(pLower);
                }
            }
            if (!knownClassVars_.count(pLower) && !knownTypedComVars_.count(pLower)
                && !knownIfaceVars_.count(pLower) && !knownUdtVars_.count(pLower)) {
                std::string paramCType = mapTypeRef(p->asType.get());
                if (paramCType == "void*") {
                    knownObjectVars_.insert(pLower);
                    // b917: StdPicture/Picture/IPictureDisp 形参的 C 槽同样是 void*。
                    if (p->asType && p->asType->kind == ASTNodeKind::SimpleTypeRef) {
                        std::string tn917 = Symbol::toLower(
                            static_cast<SimpleTypeRef&>(*p->asType).name);
                        if (tn917 == "stdpicture" || tn917 == "picture"
                            || tn917 == "ipicturedisp") {
                            knownPictureVars_.insert(pLower);
                        }
                    }
            // §11.280: 只收**字面声明为 Object** 的形参 —— 枚举/未知类型在 C 侧同样是 `void*`,
            // 但它们参与二元运算时是整数（`nTheme = xtpAppearance...`），不是对象值站。
            if (p->asType && p->asType->kind == ASTNodeKind::SimpleTypeRef) {
                std::string tn280 = static_cast<SimpleTypeRef&>(*p->asType).name;
                std::transform(tn280.begin(), tn280.end(), tn280.begin(), ::tolower);
                if (tn280 == "object") procObjectVars_.insert(pLower);
            }
                }
                // Bug #2 fix: Enum等未知类型参数, C类型为int32_t时注册为Long
                else if (paramCType == "int32_t" || paramCType == "int16_t" || paramCType == "VBABOOL") {
                    if (!knownLongVars_.count(pLower)) knownLongVars_.insert(pLower);
                }
                // Bug #2 fix: C类型为intptr_t时注册为LongPtr
                else if (paramCType == "intptr_t") {
                    if (!knownLongPtrVars_.count(pLower)) knownLongPtrVars_.insert(pLower);
                }
                // Fix 082: COM interface pointer types (vb6_ComIface_*) are pointer-sized on x64
                else if (paramCType.find("vb6_ComIface_") != std::string::npos) {
                    if (!knownLongPtrVars_.count(pLower)) knownLongPtrVars_.insert(pLower);
                    if (paramCType.find("Picture") != std::string::npos) knownPictureVars_.insert(pLower);  /* b910 */
                }
            }
        } else if (p->asType && p->asType->kind == ASTNodeKind::ArrayTypeRef) {
            // Fix 010r-6: Register array parameters so arr(idx) generates VB6_SA_AT instead of (*arr)(idx)
            Vb6Type elemType = resolveArrayElemType(p->asType.get());
            std::string pLower = p->name;
            std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);
            knownArrays_.insert(pLower);
            // b943: 同 cgen_decl_proc.cpp —— 清掉同名非数组变量的残留互斥登记
            // （APIBible ResultItem() 与早期形参 ResultItem As Recordset 撞名）。
            knownClassVars_.erase(pLower);
            knownTypedComVars_.erase(pLower);
            knownIfaceVars_.erase(pLower);
            knownIvrefVars_.erase(pLower);
            knownObjectVars_.erase(pLower);
            knownVariantVars_.erase(pLower);
            knownUdtVars_.erase(pLower);
            arrayElemTypes_[pLower] = elemType;
            arrayDimCounts_[pLower] = 1;
            // Fix 055: 注册UDT数组元素C类型
            std::string udtCType = resolveArrayUdtElemCType(p->asType.get());
            if (!udtCType.empty()) arrayUdtElemTypes_[pLower] = udtCType;
            // Fix 192 补口: 类数组**形参** (`ByRef srcChannels() As pdPSPChannel`) 此前只进
            // knownArrays_ / arrayElemTypes_, 没进 arrayClassElemTypes_ ⇒ `srcChannels(i).Method`
            // 的接收者推断不出类, 通用成员访问发成 `VB6_SA_AT(void*, (*srcChannels), i).Method`
            // ⇒ C2224 (void* 取成员)。与 cgen_decl_var.cpp:99 的局部/模块数组登记路对称。
            {
                std::string cls = resolveArrayClassElemType(p->asType.get());
                if (!cls.empty()) arrayClassElemTypes_[pLower] = cls;
                if (const Symbol* comElem = resolveArrayComElemType(p->asType.get()))
                    arrayComElemTypes_[pLower] = comElem;
            }
            // 账 #305 §B181 (第七十一刀): 形参这一档以前只进上面那几张表, **没进字节数组名单**
            // (knownByteArrayVars_ 的写者只有模块级两条 + 局部两条声明路) ⇒
            // `StrPtr(b)` / `StrConv(b, …)` 里 b 是 `ByRef b() As Byte` 时按裸名查不到,
            // 静默把 SafeArray **描述符**指针交给要 BSTR 的 Win32 形参。与
            // cgen_decl_var.cpp:85 / cgen_localdecl.cpp:104 那两条登记路对称。
            if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(pLower);
            knownLocalVars_.insert(pLower);
        }
    }


    // 富贵竹 FIX-012 (账 #610 第341刀): ByVal 串形参先进函数先拷副本 ——
    // VB6 语义是「被调方拿到自己的副本」; 此前 C 签名 BSTR p 直接别名调用方的串,
    // 体里任何一次赋值 (vb6_BSTR_Assign/AssignMove 都先 free 旧值) 就把调用方的串
    // 放了 → 悬垂读出别的堆内容 (上游实测 AddText 画出 "*Model_Space")。
    // 凡 ByVal String 形参一律拷, 不依赖「体里有没有赋值」的人工判断。
    // 副本在过程退出时不释放 (与既有局部 BSTR 不释放同口径, 每调用泄一枚; 要收
    // 需在 proc_exit 统一 free, 另开一格)。定长串 (String*N) 形参不在此列。
    for (auto& p012 : node.params) {
        if (!p012->isByVal || !p012->asType
            || p012->asType->kind != ASTNodeKind::SimpleTypeRef) continue;
        if (Symbol::toLower(static_cast<SimpleTypeRef&>(*p012->asType).name) != "string") continue;
        std::string pn012 = cIdent(p012->name);
        c_.emitLine(pn012 + " = vb6_BSTR_FromBSTR(" + pn012 + ");  /* FIX-012: ByVal 串副本 */");
    }

    // VB6 Static Function: 过程内所有局部变量都是static
    inStaticProc_ = node.isStatic;

    // 检测GoSub并声明返回地址栈
    hasGoSub_ = hasGoSubInStmts(node.body);
    gosubReturnCounter_ = 0;

    // Bug #1 fix (082h): 预扫描UBound/LBound(arr,N>1)收集ND数组名
    scanNDArraysInStmts(node.body);

    // Function返回值变量
    std::string retType = mapTypeRef(node.returnType.get());
    currentReturnVar_ = "vb6_ret_" + cIdent(node.name);
    currentReturnCType_ = retType;  // Fix 054: 保存返回类型C名称, 供With块UDT检测
    // 账 #116 同族: returnType 也可以是 FixedStringTypeRef (`Function F() As String * 5`),
    // 把它当 SimpleTypeRef 读 name 会拿 unique_ptr 的字节当 std::string ⇒ 张口要几十 GB。
    // 语义层 (semantic_analyzer_typeref.cpp:146) 对定长串回的就是 String, 这里同口径;
    // 只有 SimpleTypeRef 才真的持有 name。
    Vb6Type funcRetVb6Type = Vb6Type::Variant;   // 无返回类型
    if (node.returnType) {
        funcRetVb6Type = Vb6Type::Unknown;       // 数组返回 (`As Long()`): '0' 就是它的空值
        if (node.returnType->kind == ASTNodeKind::SimpleTypeRef) {
            funcRetVb6Type = typeSys_.resolveTypeName(
                static_cast<SimpleTypeRef*>(node.returnType.get())->name);
        } else if (node.returnType->kind == ASTNodeKind::FixedStringTypeRef) {
            funcRetVb6Type = Vb6Type::String;
        }
    }
    // Fix 038/054: UDT 返回值不能用 = 0 初始化 (C2440), 改用 {0} 零初始化
    // 修复: 仅检查 C 类型名前缀即可 (typeSys 可能将 UDT 解析为 Unknown/Variant)
    {
        std::string initVal = defaultValue(funcRetVb6Type);
        // 账 #305 第一百八十八刀: 值聚合 (UDT / legacy 接口视图) 用 `{0}`, 其余档照旧 `= 0`。
        if (cTypeIsValueAggregate(retType)) {
            initVal = "{0}";
        }
        c_.emitLine(retType + " " + currentReturnVar_ + " = " + initVal + ";");
    }
    // P6.11: 注册返回值变量类型 (用于BSTR安全赋值)
    std::string funcRetLower = currentReturnVar_;
    std::transform(funcRetLower.begin(), funcRetLower.end(), funcRetLower.begin(), ::tolower);
    if (funcRetVb6Type == Vb6Type::String) knownBstrVars_.insert(funcRetLower);
    else if (funcRetVb6Type == Vb6Type::Double) knownDoubleVars_.insert(funcRetLower);
    else if (funcRetVb6Type == Vb6Type::Long || funcRetVb6Type == Vb6Type::Integer || funcRetVb6Type == Vb6Type::Boolean) {
        knownLongVars_.insert(funcRetLower);
        // ai/022 W1: 返回布尔的函数, 结果拼进字符串/走 String 形参都要按 True/False 打
        if (funcRetVb6Type == Vb6Type::Boolean) knownBoolVars_.insert(funcRetLower);
    }
    // Bug #2 fix: LongPtr 返回值变量注册到独立集合
    // Fix 084m: LongLong 同路 (见参数处注释)
    // ai/032: 四档无符号/窄整型同路 —— 返回槽 `vb6_ret_X` 不在 symTab_ 里, 不登记则
    // `CStr(F())` / `Debug.Print F()` 看不见返回类型 (Half() As ULong 实测)。
    else if (isNarrowIntVbType(funcRetVb6Type)) knownNarrowIntVars_[funcRetLower] = funcRetVb6Type;
    else if (funcRetVb6Type == Vb6Type::LongPtr || funcRetVb6Type == Vb6Type::LongLong) knownLongPtrVars_.insert(funcRetLower);
    // Fix 035: Variant 返回值变量也要注册, 否则 `Foo = concrete_expr` 赋值不会触发
    // wrapVariantValue 包装, 导致 C2440 (BSTR/int32_t → vb6_VARIANT).
    else if (funcRetVb6Type == Vb6Type::Variant) knownVariantVars_.insert(funcRetLower);
    // 账 #118 ①: 定长串返回类型 (`Function F() As String * 5`)。返回槽本身就是那只定长串 ——
    //   · `F = "ab"` 必须收口到 5 (补齐/截断, 见 cgen_assign_value_sem.inc);
    //   · `Len(F)` 恒为 5, 不是值长 2。
    // 键两个都记: AST 侧名字是 `F`(过程名), 而目标发码时已被换成 vb6_ret_F
    // (cgen_assign_value_sem.inc 的"给函数名赋值=给返回值赋值"那条), 两处查表都能命中。
    if (node.returnType && node.returnType->kind == ASTNodeKind::FixedStringTypeRef) {
        emitExpr(*static_cast<FixedStringTypeRef&>(*node.returnType).length);
        if (!lastExpr_.empty()) {
            knownFixedStringLen_[Symbol::toLower(node.name)] = lastExpr_;
            knownFixedStringLen_[funcRetLower] = lastExpr_;
        }
    }
    // Fix 088c: 函数返回类实例 → 注册返回值变量 (vb6_ret_X) 到 knownClassVars_,
    // 使函数体内 FuncName.Method(...)/FuncName.Field 走类成员分发.
    // 此前该变量未注册, MemberAccessExpr 主 fallback 找不到 → 生成
    // vb6_ret_X->Method (C2039: Method 不是 vb6_cls_X 的成员).
    if (retType.rfind("vb6_cls_", 0) == 0) {
        std::string clsName088c = retType.substr(8);  // strip "vb6_cls_" (8 chars)
        if (!clsName088c.empty() && clsName088c.back() == '*') clsName088c.pop_back();
        knownClassVars_[funcRetLower] = clsName088c;
    }
    // Fix 089c: 函数返回内置 COM 对象 (As Collection / As Object → C void*)
    // 时注册返回值变量到 knownObjectVars_, 使函数体内 FuncName.Add(...)/
    // FuncName.Remove(...) 走 COM dispatch (vb6_ComCall) 而非结构成员调用
    // (C2224: vb6_ret_json_ParseArray.Add — json_ParseArray As Collection).
    // 与变量注册 (941-946: cType=="void*" → knownObjectVars_) 对齐.
    else if (retType == "void*") {
        knownObjectVars_.insert(funcRetLower);
    }
    // 账 #305 §B221/#449 (§B222 那格最靠上游的一条): 返回类型是新式接口 ⇒ 返回槽本身
    // 就是一枚视图 (`vb6_ivref_I* vb6_ret_F`)，必须进那张按名表，否则函数体内
    // `Set <本函数名> = <实例>` 进不了 visit(SetStmt&) 的 ivref 目标臂，今天发的是
    // 裸类指针塞进视图槽 (两台实测 C2172/C2039，交出去的值压根是坏的那一枚)。
    // 刻意**不进** ivrefLocalsToRelease_：那一枚引用是交出去的那一枚，出口再放手 =
    // 调用方刚接手的视图当场读已释放块 (#448 钉住的那条夹子)。
    else if (retType.rfind("vb6_ivref_", 0) == 0) {
        std::string ivRet221 = retType.substr(10);
        size_t star221 = ivRet221.find('*');
        if (star221 != std::string::npos) ivRet221 = ivRet221.substr(0, star221);
        if (!ivRet221.empty()) knownIvrefVars_[funcRetLower] = ivRet221;
    }
    // 账 #305 第一百八十八刀: 返回类型是 legacy 接口视图 (`vb6_iface_<I>`) ⇒ 返回槽自己就是
    // 一枚视图值。登进 knownIfaceVars_ 之后 `Set <函数名> = New <实现类>` 走 P6.4 的 wrap
    // 那一臂、`Set <函数名> = <视图>` 维持裸拷贝；不登记时腿② 会把它当类槽，发
    // `vb6_cls_<I>* __clsold = vb6_ret_X;` ⇒ cl C2440。与前面几档互斥，先擦掉残留同名项。
    else {
        const std::string ifaceRet188 = legacyIfaceNameOfCType(retType);
        if (!ifaceRet188.empty()) {
            knownIfaceVars_[funcRetLower] = ifaceRet188;
            knownClassVars_.erase(funcRetLower);
            knownIvrefVars_.erase(funcRetLower);
        }
    }
    // Fix 090i: 函数返回 UDT → 注册返回值变量到 knownUdtVars_ (如 pvVfsOpen /
    // pvVfsCreate / pvArrPtr 等 As ZipVfsType 的内部函数). 此前漏注册, 函数体内
    // vb6_ret_X.Field 的字段类型推断失败 (inferExprType → inferUdtTypeOfExpr
    // 查 knownUdtVars_ 落空 → 字段按 Unknown/Variant 处理), UDT 内 Variant/
    // LongPtr 字段被误当 String (包装 .vt=VT_BSTR 复合字面量传 ByRef Variant
    // 形参) / SafeArray (UBound/ReDim 直接把 VARIANT 字段传 SafeArray*) /
    // Variant (VariantToLong 解包 LongPtr 字段) → C2440/C2198 (cZipArchive
    // pvVfsOpen/pvVfsCreate 函数簇 22 错).
    if (retType.rfind("vb6_type_", 0) == 0) {
        knownUdtVars_[funcRetLower] = retType;
    }

    if (hasGoSub_) {
        c_.emitLine("int vb6_gosub_stack[32];");
        c_.emitLine("int vb6_gosub_sp = 0;");
    }

    // Fix 081: Apply default values for Optional parameters when not passed
    // VB6: Optional ByVal Ecl As Long = 1  →  if (!_has_Ecl) Ecl = 1;
    // This ensures the parameter variable has the correct default value
    // when the caller omits it, instead of the type's zero value.
    if (sym) {
        for (auto& pi : sym->P().params) {
            if (pi.isOptional && !pi.isParamArray && pi.hasDefaultValue && !pi.defaultValueExpr.empty()) {
                std::string pName = cIdent(pi.name);
                std::string hasFlag = "_has_" + pName;
                if (pi.isByVal) {
                    // 账 §56.43: ByVal Variant 的缺省回填在这里是**裸赋值** —— 但 vb6_VARIANT
                    // 是结构体, 裸字面量赋不上 (cl C2440 "'=' 无法从 int 转换为 vb6_VARIANT")。
                    // 装箱不在本处做: 语义层 (SemanticAnalyzer::evalOptionalDefault) 已按
                    // 「ByVal + Variant + 显式默认值」把 defaultValueExpr 折成装箱形式
                    // (vb6_VariantLong(N)), 这里照抄即可 —— **装箱口径只有那一个权威**。
                    // (ByRef Variant 那一档在本分支之下, 仍由本文件自己按整数字面量判定。)
                    c_.emitLine("if (!" + hasFlag + ") " + pName + " = " + pi.defaultValueExpr + ";");
                } else {
                    // ByRef Optional: dereference then assign default
                    // E.g. if (!_has_sText) (*sText) = vb6_BSTR_FromStr(L"");
                    std::string cType = mapType(pi.type);
                    if (pi.type == Vb6Type::String) {
                        c_.emitLine("if (!" + hasFlag + ") vb6_BSTR_Assign(" + pName + ", " + pi.defaultValueExpr + ");");
                    } else if (pi.type == Vb6Type::Variant) {
                        // Variant ByRef 缺省回填: vb6_VARIANT 是结构体, 裸数值直接
                        // `(*p) = -1` 赋不上 (C2440, Outlook2013 frmInbox GetDate
                        //   `Optional Week = -1` ×6)。整数字面量折 vb6_VariantLong;
                        // 其余维持旧形状 (语料暂无)。
                        std::string dv462 = pi.defaultValueExpr;
                        while (dv462.size() >= 2 && dv462.front() == '(' && dv462.back() == ')')
                            dv462 = dv462.substr(1, dv462.size() - 2);
                        bool isIntLit462 = !dv462.empty()
                            && dv462.find_first_not_of("0123456789-") == std::string::npos;
                        if (isIntLit462) {
                            c_.emitLine("if (!" + hasFlag + ") vb6_VariantAssign(" + pName
                                      + ", vb6_VariantLong(" + dv462 + "));");
                        } else {
                            c_.emitLine("if (!" + hasFlag + ") (*" + pName + ") = " + pi.defaultValueExpr + ";");
                        }
                    } else {
                        c_.emitLine("if (!" + hasFlag + ") (*" + pName + ") = " + pi.defaultValueExpr + ";");
                    }
                }
            }
        }
    }

    // P12.3: 检测On Error并声明局部错误处理
    hasOnError_ = hasOnErrorInStmts(node.body);
    // P14.1.2: 检测Resume/Resume Next
    hasResume_ = hasResumeInStmts(node.body);
    // 第一百九十三刀 (§11.176): Resume Next 也要发 resume 点与 dispatch（见头文件注）。
    hasResumeNext_ = hasResumeNextInStmts(node.body);
    inProtectedBlock_ = false;
    resumePointCounter_ = 0;
    dispatchPoints_.clear();
    currentErrorHandlerLabel_.clear();
    procExitLabelUsed_ = false;
    // 账 #305 §11.119 (第一百三十九刀): 与 cgen_decl_proc 同款 —— 本过程一句 `Resume` 都没有才启用名册。
    hoistOwnN_ = (!hasResume_ && hasOnError_) ? countWithStmts(node.body) : 0;
    hoistOwnActive_ = (hoistOwnN_ > 0);
    hoistOwnNext_ = 0;
    // §11.116 五 (第一百四十一刀): 标签 → With 层深 (与 cgen_decl_proc 同款)。
    labelWithDepth_.clear();
    collectLabelWithDepth(node.body, 0, labelWithDepth_);
    if (hasOnError_) {
        c_.emitLine("jmp_buf vb6_local_err_jmp;");
        errFrameReady_ = true;   // 第一百九十三刀: 本入口把帧/局部量/尾部 switch 三样发齐了
        if (hasResume_ || hasResumeNext_) {
            c_.emitLine("volatile int32_t vb6_err_resume_point = 0;");
            c_.emitLine("volatile int32_t vb6_err_resume_next_point = 0;");
        }
        c_.emitLine("vb6_SaveErrState();");
        if (hoistOwnActive_) {
            c_.emitLine("void** volatile _vb6_own[" + std::to_string(hoistOwnN_) +
                        "] = {0};  /* 账 #305 §11.119: 活载体名册 (setjmp/longjmp 跨跳必须 volatile) */");
            // 第一百四十二刀: 每槽的放手函数 (工程类那一档用, 见 cgen_with 登记站)。
            c_.emitLine("unsigned long (* volatile _vb6_ownRel[" + std::to_string(hoistOwnN_) +
                        "])(void*) = {0};  /* 账 #305 §11.119 四.4: 每槽的放手函数 */");
        }
    }


    // 生成过程体 (P14.1.2: 传入hasResume_以启用resume点生成)
    // Fix 086: 先将块内 Dim/Const 提升到过程顶部 (VB6 局部声明是过程级作用域)
    hoistLocalDecls(node.body);
    // Fix <vbeclipse>: VB6 隐式变量 (无 Option Explicit 时未声明即使用) ——
    // 语义层登记的名字在此预声明为 Variant C 局部并注册 knownVariantVars_。
    implicitMacroNames_.clear();
    if (currentProc_) {
        auto* impl = symTab_.implicitVarsFor(Symbol::toLower(moduleName_),
                                             Symbol::toLower(currentProc_->name));
        if (impl) {
            for (const auto& n : *impl) {
                std::string nLower = Symbol::toLower(n);
                if (!knownLocalVars_.count(nLower)) {
                    knownLocalVars_.insert(nLower);
                    knownVariantVars_.insert(nLower);
                    // EBuilder SYSObj.cls AdjustToken: implicit globals named TOKEN_QUERY /
                    // TOKEN_ADJUST_PRIVILEGES / SE_PRIVILEGE_ENABLED collide with Win32 macros.
                    // Same isolation as cgen_decl_proc (push_macro/undef here, pop at exit).
                    c_.emitLine("#pragma push_macro(\"" + n + "\")");
                    c_.emitLine("#undef " + n);
                    implicitMacroNames_.push_back(n);
                    c_.emitLine("vb6_VARIANT " + cIdent(n) + " = vb6_VariantEmpty();  /* 隐式变量 */");
                }
            }
        }
        auto* implArr = symTab_.implicitArrayVarsFor(Symbol::toLower(moduleName_),
                                                     Symbol::toLower(currentProc_->name));
        if (implArr) {
            for (const auto& kv : *implArr) {
                const std::string& nLower = kv.first;
                const std::string& n = kv.second.first;
                if (knownLocalVars_.count(nLower)) continue;
                emitImplicitReDimArrayDecl(n, nLower, kv.second.second);
            }
        }
    }
    // 账 #179: 控件代码运行在自己的宿主上下文里 —— 不管调用方是窗体、别的控件还是消息泵。
    if (ucCtxScoped()) c_.emitLine("vb6_UC_PushInstance((void*)me);");
    emitStmtList(node.body, hasResume_);

    // Fix <vbeclipse>: 统一出口 (Exit Function → goto vb6_proc_exit),
    // 保证 vb6_RestoreErrState() 在提前返回路径上也执行。
    if (procExitLabelUsed_) {
        c_.emitLine("vb6_proc_exit:;");
    }

        // P12.3: 恢复调用者的错误处理状态
    if (hasOnError_) {
        // §11.249 (第二百六十七刀): 没走 Resume 就从 handler 里退出去 ⇒ 那枚错误结掉、清 Err。
        // 真机 .temp/k249p P255 的 D1/D2/D3 三格（Exit Sub / 掉出末尾 / Exit Function）。
        c_.emitLine("vb6_ErrLeaveHandler();");
        c_.emitLine("vb6_RestoreErrState();");
    }

    // M22: 释放当前过程中残留的ANSI临时变量 (正常退出路径)
    for (auto& ansiVar : ansiTempsToFree_) {
        c_.emitLine("vb6_FreeANSI(" + ansiVar + ");");
    }
    ansiTempsToFree_.clear();
    ansiOutParams_.clear();

    // 账 #305 §B166 (第五十六刀): 本次调用现造的 ParamArray 数组在统一出口销毁(口径见那枚出口)。
    // Exit Sub 那条形同 M22 的 ANSI 临时量, 走不到这一行。
    emitParamArrayReclaim(node.params);

    // tB Interface B05: 接口变量持有引用, 正常出口处经槽 Release (Exit Sub 例外, 同 ANSI 临时变量)
    emitIvrefScopeRelease();

    // 返回值
    if (ucCtxScoped()) c_.emitLine("vb6_UC_PopInstance();");   // 账 #179: 与体首成对
    c_.emitLine("return " + currentReturnVar_ + ";");

    // P14.1.2: Resume dispatch switch - 仅通过goto可达 (在return之后)
    if (!dispatchPoints_.empty()) {
        c_.emitLine("vb6_err_dispatch_switch:;");
        c_.emitLine("switch(vb6_err_dispatch) {");
        c_.indent();
        for (int pt : dispatchPoints_) {
            c_.emitLine("case " + std::to_string(pt) + ": goto vb6_resume_" + std::to_string(pt) + ";");
        }
        c_.dedent();
        c_.emitLine("}");
    }

    // Fix <vbeclipse>: 复原过程内被 #undef 的 Win32 宏 (隐式变量名隔离)
    for (const auto& n : implicitMacroNames_) {
        c_.emitLine("#pragma pop_macro(\"" + n + "\")");
    }
    implicitMacroNames_.clear();
    currentProc_ = nullptr;

    currentProc_ = nullptr;
    currentReturnVar_ = "";
    currentReturnCType_ = "";  // Fix 054
    inStaticProc_ = false;
    hasGoSub_ = false;
    hasOnError_ = false;
    hasResume_ = false;
    hasResumeNext_ = false;
    errFrameReady_ = false;
    inProtectedBlock_ = false;
    dispatchPoints_.clear();
    currentErrorHandlerLabel_.clear();
    procExitLabelUsed_ = false;
    c_.dedent();
    c_.emitLine("}");
    c_.emitBlank();
}

} // namespace vb6c3



