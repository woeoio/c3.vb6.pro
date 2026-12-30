#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_decl_proc.cpp: 过程声明生成（SubDecl / FunctionDecl） ---


// ============================================================
// 声明 visit 方法
// ============================================================

void CCodeGen::visit(SubDecl& node) {
    bumpInferEpoch();   // ai/030 续: 过程入口推推断缓存 epoch (形参/局部表在这里重建)
    // 泛型模板 (tB, G2/G3): 模板本体不发码 (泛型器注入特化副本)
    if (!node.typeParams.empty()) return;
    // ai/vb-asm-extension-spec: Asm 块过程 → x64 独立 MASM 过程 / x86 内联 __asm 块
    if (tryEmitAsmProc(node.name, node.access, node.params, nullptr, node.body, node.loc,
                       node.isNaked)) return;

    // Fix <vbeclipse> rev17: WithEvents 事件处理器 (<控件>_<事件名>) 的形参一律按**事件
    // ABI = ByVal** 发。事件是"跨对象边界"的回调, emitEventSink 早就立了这条规矩
    // (`pi.isByVal = true` + typedef 用 mapTypeRef 的单指针), RaiseEvent 发送侧也照它发
    // (`onXxx(handler, (*Editor))`) —— 唯独处理器的**定义**是从它自己的 VB 签名来的:
    // `Sub ucPerspective1_OpenEditor(Editor As Object)` 里没写 ByVal ⇒ VB6 默认 ByRef
    // ⇒ C 侧 `void** Editor`, 体里 `(*Editor)`。于是处理器把"对象指针"再解一层引用:
    //   实证 play78: Editor.Caption 取到 NULL (av read 0x0)
    //   @ _vb6_frmMain_ucPerspective1_OpenEditor+0x19。
    // 这里直接把 AST 形参的 isByVal 置真, 签名与函数体**一起**跟着变 (两处都读它),
    // 不改符号表也不动事件侧, 与 prelude 只发一次前向声明互相自洽。
    // 账 #222: 这段从 visit 里抽成 applyEventHandlerAbi 一处实现 —— 模块级前置声明那一趟与
    // 定义这一趟翻的必须是同一份 AST, 否则声明按 ByRef、定义按 ByVal, 中间还冒出一份零形参
    // 声明 (实测 ucProgressCircular: 一枚函数三种形参表 => 1 条 C2084 + 24 条 C2198)。
    if (ucEventHandlers_.count(Symbol::toLower(node.name)) > 0) applyEventHandlerAbi(node);

    std::string sig = makeProcSignature(node);

    // Fix 055: Form事件处理函数不能为static, 因为wndproc用extern引用它们
    bool isFormEventProc = isFormModule_ && node.name.find("Form_") == 0;
    // Fix 089e: 仅 Private 成员编译为 static — Friend 成员跨模块调用
    // (VB6 Friend = 工程内可见, 如 cHttpServer.OnDataArrival 被
    // cClientCallback 调用 / cSerialConfig.BuildTimeouts 被 cSerialPort
    // 调用), 若 static 则调用方 TU 中"声明但未定义" → C2129.
    if (node.access == AccessLevel::Private && !isFormEventProc && !isImplementsProcName(node.name)) {
        c_.emitLine("static " + sig + " {");
    } else {
        c_.emitLine(sig + " {");
    }

    c_.indent();
    // b907: 对 Nothing 调用类方法/属性在 VB6 抛运行时错误 91，不是读 NULL me。
    if (isClassModule_) {
        c_.emitLine("if (!me) { vb6_ErrRaise(91, NULL, NULL); return; }");
    }

    // 查找符号获取参数信息 (重载组内按声明位置取本变体, 无重载时等价旧 lookupModule)
    auto* sym = symTab_.lookupModuleOverloadByLoc(node.name, node.loc);
    currentProc_ = sym;
    currentReturnVar_ = "";
    currentReturnCType_ = "";  // Fix 054

    // Fix 056b: 清理局部数组注册 (模块级/类成员数组跨过程保留)
    clearProcArrayTracking();
    ansiTempsToFree_.clear();
    ansiOutParams_.clear();
    byValStrCopies_.clear();  // 账 #610 第343刀: ByVal 串副本登记表 (过程入口清一次)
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
    // 第357刀: 同 cgen_decl_prop/func —— knownClassVars_ 全程不清空, 上一过程的类形参会
    // 跨过程泄漏, 让同名裸变量被误当工程类实例并展开其默认成员 (见 emitObjectBareVariant285)。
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
    // 账 #118: 同 cgen_decl_func.cpp —— 模块级定长串跨过程恢复 (窗体/类模块过程走本文件)。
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
        // 账 #118: 形参同名遮蔽模块级定长串 → 先撤掉过程入口恢复进来的那条
        // (定长形参下面那一格会重新登记)。与 cgen_decl_func.cpp 同款。
        {
            std::string pShadowFs = p->name;
            std::transform(pShadowFs.begin(), pShadowFs.end(), pShadowFs.begin(), ::tolower);
            knownFixedStringLen_.erase(pShadowFs);
        }
        // 账 #118 ③: 定长串形参 — 与 cgen_decl_func.cpp 那处一字一样 (窗体/类模块的
        // 过程走本文件, 漏这里就收不到)。理由见那边的长注释。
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
            // P20-44: `As DataObject` 形参 → 记入 dataObjectParams_ (与 func.cpp 同款;
            // 窗体事件处理器走的是本文件不是 func.cpp, 漏这里就收不到)。
            if (Symbol::toLower(simpleP.name) == "dataobject")
                dataObjectParams_.insert(pLower);
            // Fix 161f: 同 cgen_decl_func.cpp — 限定名 (ComctlLib.ColumnHeader) 用
            // lookupTypeSymbol 按全名→末段查, 与 mapTypeRef 同口径。
            auto* pSym = lookupTypeSymbol(simpleP.name);
            if (!pSym) {
                size_t pDot161f = simpleP.name.find('.');
                if (pDot161f != std::string::npos)
                    pSym = lookupTypeSymbol(simpleP.name.substr(pDot161f + 1));
            }
            // Fix <vbeclipse> rev7: **工程类名表兜底** —— 与 mapTypeRef 的上移同根因。
            // `ByRef View As View` (ucFolder.AddView) / `ByRef Folder As Folder`
            // 这类**跨模块** .cls 形参在过程作用域查不到 (lookupTypeSymbol 只按本
            // 模块+类型库), 下面的 if 链全落空 ⇒ 形参不进 knownClassVars_ ⇒
            // 过程体内 `View.View` / `l_View.hWnd` 被当"模块限定符"或裸标识符
            // ⇒ 生成 `vb6_View_prop_get_View.hWnd` (丢实参, C2224)。
            // 三分支自带 pSym 守卫, 这里置的 knownClassVars_ 不会被后面覆盖。
            if (!pSym || pSym->kind != SymbolKind::Class) {
                const std::string projClsP092r = projectClassNameOf(simpleP.name);
                if (!projClsP092r.empty()) registerClassFormal(pLower, projClsP092r);
            }
            if (pSym && pSym->kind == SymbolKind::UserDefinedType) {
                knownUdtVars_[pLower] = "vb6_type_" + cIdent(pSym->name.empty() ? simpleP.name : pSym->name);
            } else if (pSym && pSym->kind == SymbolKind::Class) {
                registerClassFormal(pLower, pSym->name);
            } else if (pSym && (pSym->kind == SymbolKind::ComClass || pSym->kind == SymbolKind::ComInterface)) {
                // Fix <vbeclipse>-2: 同 cgen_decl_func.cpp —— 本工程有同名类模块时走原生
                // (判据 projectClassNameOf, 不是 isExternal; 类型库自动加载注进来的
                // 内建 coclass isExternal=false).
                const std::string projCls2 = projectClassNameOf(simpleP.name);
                if (!projCls2.empty()) {
                    registerClassFormal(pLower, projCls2);
                } else {
                    knownTypedComVars_[pLower] = pSym;
                }
            }
            // 接口类型的参数
            auto* pSym2 = symTab_.lookup(simpleP.name);
            if (pSym2 && pSym2->kind == SymbolKind::Class && pSym2->isInterface) {
                knownIfaceVars_[pLower] = pSym2->name;
            }
            // Fix 161f: `lv As ListView` 形参槽就是 HWND —— 同 cgen_decl_func.cpp。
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
            // C2440, cZipArchive.c 2341/2343). 与 visit(FunctionDecl) 同步.
            else if (paramType == Vb6Type::Double || paramType == Vb6Type::Currency
                     || paramType == Vb6Type::Single || paramType == Vb6Type::Date) {
                knownDoubleVars_.insert(pLower);
                // Fix 175: Date 形参额外登记 —— C 层 Date/Double 同型, 只按
                // C 类型串分派会让 inferExprType 看不见 Date (打出序列号)。
                if (paramType == Vb6Type::Date) knownDateVars_.insert(pLower);
                // §11.158 第一百七十五刀: Currency 形参同属 double 承载, 需另登记。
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
            // ai/032: SByte/UInteger/ULong/ULongLong 形参走专属表 (口径同账 #123 的 Byte)
            else if (isNarrowIntVbType(paramType)) knownNarrowIntVars_[pLower] = paramType;
            // Bug #2 fix: LongPtr 参数注册到独立集合
            else if (paramType == Vb6Type::LongPtr || paramType == Vb6Type::LongLong) knownLongPtrVars_.insert(pLower);   // Fix 084m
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
            // Fix <VBFlexGridDemo>: UDT 形参**优先**登记 (口径同 cgen_decl_func.cpp 那处)。
            // knownClassVars_ 全程不清空, 别的模块 `Dim This As <工程类>` 会把同名条目
            // 泄漏过来 ⇒ UDT 形参被当类实例 ⇒ 成员访问回落 COM 后期绑定
            // vb6_ComGetObjectProp((*This), …) C2172。UDT 与类互斥, 故擦掉残留类条目。
            {
                std::string udtCTypeF = mapTypeRef(p->asType.get());
                while (!udtCTypeF.empty() && (udtCTypeF.back() == '*' || udtCTypeF.back() == ' '))
                    udtCTypeF.pop_back();
                if (udtCTypeF.compare(0, 9, "vb6_type_") == 0) {
                    knownUdtVars_[pLower] = udtCTypeF;
                    // 同 cgen_decl_func.cpp: 擦掉互斥表里的同名残留 (它们都全程不清空,
                    // 且判定分支排在 obj_dispatch 的 UDT 字段分支之前)。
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
            // b943: 数组形参在别的过程可能是同名 typed COM / 类 / 对象变量，那些表
            // 全程不清空；残留条目会让数组赋值 `ResultItem = strTempText` 被误判成
            // COM 默认属性写（APIBible clsSearchAPI.GetFunction 实测）。与 UDT 形参
            // 同样口径清掉互斥表里的同名残留。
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
            if (!udtCType.empty()) {
                arrayUdtElemTypes_[pLower] = udtCType;
            }
            // Fix 192 补口: 类数组**形参**没进 arrayClassElemTypes_ ⇒ `p(i).Method` 发成
            // `VB6_SA_AT(void*, (*p), i).Method` C2224 (void* 取成员)。与 decl_var/localdecl 对称。
            {
                std::string cls = resolveArrayClassElemType(p->asType.get());
                if (!cls.empty()) arrayClassElemTypes_[pLower] = cls;
                if (const Symbol* comElem = resolveArrayComElemType(p->asType.get()))
                    arrayComElemTypes_[pLower] = comElem;
            }
            // 账 #305 B181 (knife 71): a ByRef Byte() FORMAL used to reach none of the two
            // byte-array name sets (only module-level + local declaration paths write them),
            // so StrPtr(b) / StrConv(b, ...) silently handed the SafeArray DESCRIPTOR pointer
            // to a BSTR formal. Symmetric with cgen_decl_var.cpp:85 / cgen_localdecl.cpp:104.
            if (elemType == Vb6Type::Byte) knownByteArrayVars_.insert(pLower);
            knownLocalVars_.insert(pLower);
        }
    }


    // 富贵竹 FIX-012 (账 #610 第341刀): ByVal 串形参先进函数先拷副本 ——
    // VB6 语义是「被调方拿到自己的副本」; 此前 C 签名 BSTR p 直接别名调用方的串,
    // 体里任何一次赋值 (vb6_BSTR_Assign/AssignMove 都先 free 旧值) 就把调用方的串
    // 放了 → 悬垂读出别的堆内容 (上游实测 AddText 画出 "*Model_Space")。
    // 凡 ByVal String 形参一律拷, 不依赖「体里有没有赋值」的人工判断。
    // 账 #610 第343刀: 副本不再挂在形参身上, 而是**另立一个副本变量**, 形参指向它 ——
    //   出口 (统一出口段, 标签之后 ⇒ Exit Sub 的 goto 也走到) 只在「形参仍是那枚副本」
    //   时才 free: 体里 vb6_BSTR_Assign(p, …) 先 free 旧值 ⇒ p 已不是副本 ⇒ 跳过 ⇒
    //   不二次释放; ByRef 传出后被改写同理 ⇒ 跳过。副本不再每次调用泄一枚。
    //   Function 侧不登记 (返回值可能就是该形参 ⇒ free 它会让返回值悬垂) ⇒ 另开一格。
    //   定长串 (String*N) 形参不在此列。
    //
    //   C89 约束: 副本变量是**带初始化的声明**, 必须落在块首 (任何语句之前)。
    //   ⇒ 这里分两轮: 第一轮只发声明, 第二轮才发「形参指向副本」的赋值语句。
    //   否则第二个 ByVal String 形参的声明会夹在第一个形参的赋值语句之后
    //   ⇒ C2275/C2065 之类。变量名带形参名 ⇒ 多个形参互不撞名。
    std::vector<std::pair<std::string, std::string>> copies343;  // (形参名, 副本变量名)
    for (auto& p012 : node.params) {
        if (!p012->isByVal || !p012->asType
            || p012->asType->kind != ASTNodeKind::SimpleTypeRef) continue;
        if (Symbol::toLower(static_cast<SimpleTypeRef&>(*p012->asType).name) != "string") continue;
        std::string pn012 = cIdent(p012->name);
        std::string copyVar012 = "vb6_byvalcopy_" + pn012;
        c_.emitLine("BSTR " + copyVar012 + " = vb6_BSTR_FromBSTR(" + pn012 + ");  /* FIX-012: ByVal 串副本 */");
        copies343.push_back({pn012, copyVar012});
    }
    for (auto& cp343 : copies343) {
        c_.emitLine(cp343.first + " = " + cp343.second + ";  /* FIX-012: 形参指向自己的副本 */");
        byValStrCopies_.push_back(cp343);
    }

    // VB6 Static Sub: 过程内所有局部变量都是static
    inStaticProc_ = node.isStatic;

    // 检测GoSub并声明返回地址栈
    hasGoSub_ = hasGoSubInStmts(node.body);
    gosubReturnCounter_ = 0;
    if (hasGoSub_) {
        c_.emitLine("int vb6_gosub_stack[32];");
        c_.emitLine("int vb6_gosub_sp = 0;");
    }

    // Bug #1 fix (082h): 预扫描UBound/LBound(arr,N>1)收集ND数组名
    scanNDArraysInStmts(node.body);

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
                    // 账 §56.43: 装箱不在本处做 —— 语义层 (SemanticAnalyzer::evalOptionalDefault)
                    // 已按「ByVal + Variant + 显式默认值」把 defaultValueExpr 折成装箱形式,
                    // 这里照抄即可 (**装箱口径只有那一个权威**); 与 cgen_decl_func.cpp 同源。
                    c_.emitLine("if (!" + hasFlag + ") " + pName + " = " + pi.defaultValueExpr + ";");
                } else {
                    std::string cType = mapType(pi.type);
                    if (pi.type == Vb6Type::String) {
                        c_.emitLine("if (!" + hasFlag + ") vb6_BSTR_Assign(" + pName + ", " + pi.defaultValueExpr + ");");
                    } else if (pi.type == Vb6Type::Variant) {
                        // Variant ByRef 缺省回填: vb6_VARIANT 是结构体, 裸数值直接
                        // `(*p) = -1` 赋不上 (C2440, Outlook2013 frmInbox GetDate
                        //   `Optional Week = -1` ×6 —— 与 cgen_decl_func.cpp 同批)。
                        std::string dv350 = pi.defaultValueExpr;
                        while (dv350.size() >= 2 && dv350.front() == '(' && dv350.back() == ')')
                            dv350 = dv350.substr(1, dv350.size() - 2);
                        bool isIntLit350 = !dv350.empty()
                            && dv350.find_first_not_of("0123456789-") == std::string::npos;
                        if (isIntLit350) {
                            c_.emitLine("if (!" + hasFlag + ") vb6_VariantAssign(" + pName
                                      + ", vb6_VariantLong(" + dv350 + "));");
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
    // 第一百九十三刀 (§11.176): 同 cgen_decl_func —— Resume Next 也发 resume 点与 dispatch。
    hasResumeNext_ = hasResumeNextInStmts(node.body);
    inProtectedBlock_ = false;
    resumePointCounter_ = 0;
    dispatchPoints_.clear();
    currentErrorHandlerLabel_.clear();
    procExitLabelUsed_ = false;
    // 账 #305 §11.119 (第一百三十九刀): 活载体名册的启用判据 —— 本过程**一句 `Resume` 都没有**。
    // 那种 handler 无论如何回不到块内, 错误落点就可以把已登记的载体逐枚放掉 (有 `Resume` 的
    // 一律不动: 宁少退不多退)。槽数取过程体里 With 条的条数 (上界, 见 countWithStmts)。
    hoistOwnN_ = (!hasResume_ && hasOnError_) ? countWithStmts(node.body) : 0;
    hoistOwnActive_ = (hoistOwnN_ > 0);
    hoistOwnNext_ = 0;
    // §11.116 五 (第一百四十一刀): 先扫一遍过程体, 记下每个标签定义处的 With 层深。
    labelWithDepth_.clear();
    collectLabelWithDepth(node.body, 0, labelWithDepth_);
    if (hasOnError_) {
        c_.emitLine("jmp_buf vb6_local_err_jmp;");
        errFrameReady_ = true;   // 第一百九十三刀: 同 cgen_decl_func
        if (hasResume_ || hasResumeNext_) {
            c_.emitLine("volatile int32_t vb6_err_resume_point = 0;");
            c_.emitLine("volatile int32_t vb6_err_resume_next_point = 0;");
        }
        c_.emitLine("vb6_SaveErrState();");
        if (hoistOwnActive_) {
            // 名册放在过程顶层 (setjmp 之前): 落点读到的每个槽都必须是确定的 —— 未登记的是 0。
            // volatile 必需: 槽在 setjmp 之后写、longjmp 回来读；/O2 否则按标准把非 volatile
            // 局部量的值视为 indeterminate，会把落点放手整段优化掉（b138/b141 实测）。
            c_.emitLine("void** volatile _vb6_own[" + std::to_string(hoistOwnN_) +
                        "] = {0};  /* 账 #305 §11.119: 活载体名册 */");
            // 第一百四十二刀: 工程类那一档的槽存的是 `vb6_cls_X` 实例, 落点分不出类名 ——
            // 登记时把类自己的 Release 地址也存进来, 这个数组就是那一列。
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
                    // Fix <vbeclipse>: 隐式变量名可能撞 Win32 宏 (PopupMenu.cls 的
                    // MF_BYPOSITION)。过程内 push_macro/undef 隔离, 出过程 pop 复原。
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
    // 账 #179: 控件代码运行在自己的宿主上下文里 (与下面的 PopInstance 成对)。
    if (ucCtxScoped()) c_.emitLine("vb6_UC_PushInstance((void*)me);");
    emitStmtList(node.body, hasResume_);

    // Fix <vbeclipse>: 过程统一出口。Exit Sub 发的 `goto vb6_proc_exit;` 落在这里,
    // 保证 vb6_RestoreErrState() 与 ivref Release 在所有退出路径上都会执行
    // (VB6: 过程退出自动恢复错误处理状态)。见 cgen_state.inc procExitLabelUsed_ 注释。
    if (procExitLabelUsed_) {
        c_.emitLine("vb6_proc_exit:;");
    }

        // P12.3: 恢复调用者的错误处理状态
    if (hasOnError_) {
        // §11.249: 离开 handler 而未 Resume ⇒ 清 Err（真机 P255 D1/D2）。
        c_.emitLine("vb6_ErrLeaveHandler();");
        c_.emitLine("vb6_RestoreErrState();");
    }

    // M22: 释放当前过程中残留的ANSI临时变量 (正常退出路径)
    for (auto& ansiVar : ansiTempsToFree_) {
        c_.emitLine("vb6_FreeANSI(" + ansiVar + ");");
    }
    ansiTempsToFree_.clear();
    ansiOutParams_.clear();

    // 账 #610 第343刀: ByVal String 形参的**副本**在统一出口释放 (收掉「每调用泄一枚串」)。
    //   位置在 vb6_proc_exit 标签**之后** ⇒ Exit Sub 的 goto 也走到这一段 (标签之前发
    //   的话, goto 会跳过它 ⇒ 那条路径仍在漏)。
    //   只在「形参仍是那枚副本」时才 free: 体里 vb6_BSTR_Assign(p, …) 先 free 旧值
    //   ⇒ p 已不是副本 ⇒ 跳过 ⇒ 不二次释放; ByRef 传出后被改写同理 ⇒ 跳过。
    //   副本变量只是地址比较用, 不解引用 ⇒ 即使它已被释放也只是悬垂指针, 安全。
    for (auto& bc343 : byValStrCopies_) {
        c_.emitLine("if (" + bc343.first + " == " + bc343.second + ") { vb6_BSTR_Free(" + bc343.first + "); }  /* FIX-012: 副本释放 */");
    }
    byValStrCopies_.clear();

    // 账 #305 §B166 (第五十六刀): 本次调用现造的 ParamArray 数组在统一出口销毁(口径见那枚出口)。
    // Exit Sub 那条形同 M22 的 ANSI 临时量, 走不到这一行。
    emitParamArrayReclaim(node.params);

    // tB Interface B05: 接口变量持有引用, 正常出口处经槽 Release (Exit Sub 例外, 同 ANSI 临时变量)
    emitIvrefScopeRelease();

    // 正常退出守卫 - 防止落入dispatch switch
    if (ucCtxScoped()) c_.emitLine("vb6_UC_PopInstance();");   // 账 #179: 与体首成对
    c_.emitLine("return;");

    // P14.1.2: Resume dispatch switch - 仅通过goto可达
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


// 事件处理器的 ABI: **默认**形参按事件 ABI = ByVal 发（跨对象边界的回调）。AST 与 proc 符号两处
// 都要翻 —— 只翻 AST 会得到"签名 void* Editor + 体里 (*Editor)" (cgen_expr_ident_dispatch.inc 读的是
// 符号表里的 isByVal), 实测 frmMain.c 三条 C2100。声明侧与定义侧共用这一处（账 #222）。
// 账 #305 256 唯一的例外: 事件声明里明写 ByRef 的那几位是**出参**（登记表由 prepareEventHandlerProc
// 填，那里才看得见事件的形参表），它们保住 ByRef ⇒ 处理器体里写 `Text = "…"` 才落回递出方那格。
void CCodeGen::applyEventHandlerAbi(SubDecl& node) {
    static const std::vector<char> kNoSlots256;
    auto it256 = ucEventHandlerByAddr_.find(Symbol::toLower(node.name));
    const std::vector<char>& slots256 =
        (it256 != ucEventHandlerByAddr_.end()) ? it256->second : kNoSlots256;
    for (size_t j = 0; j < node.params.size(); ++j) {
        auto& prm = node.params[j];
        if (!prm || prm->isParamArray) continue;
        if (j < slots256.size() && slots256[j]) continue;   // 出参那一档不翻
        prm->isByVal = true;
    }
    if (auto* evtSym = symTab_.lookupModuleOverloadByLoc(node.name, node.loc)) {
        auto& evtParams = evtSym->W().params;
        for (size_t j = 0; j < evtParams.size(); ++j) {
            auto& pi = evtParams[j];
            if (pi.isParamArray) continue;
            if (j < slots256.size() && slots256[j]) continue;
            pi.isByVal = true;
        }
    }
}

// 按名字在本模块里找那枚 <控件>_<事件> 处理器: 登记「哪几位是出参」+ 翻 ABI, 并回答"它的第一形参
// 是不是元素号 Index" (VB6 的控件数组处理器就是这么写的, 与非数组的差别只在这一枚形参)。
// 找不到 = false。
bool CCodeGen::prepareEventHandlerProc(Module& mod, const std::string& loweredName,
                                       const std::vector<char>& evtByAddr) {
    for (auto& d : mod.declarations) {
        if (!d || d->kind != ASTNodeKind::SubDecl) continue;
        auto& sub = static_cast<SubDecl&>(*d);
        if (!sub.typeParams.empty()) continue;          // 泛型模板本体不发码
        if (Symbol::toLower(sub.name) != loweredName) continue;
        const bool hasIndex256 = !sub.params.empty() && sub.params[0] &&
            Symbol::toLower(sub.params[0]->name) == "index";
        // 控件数组的处理器第一形参是元素号 ⇒ 事件形参整体后移一位再对上
        std::vector<char> slots256(sub.params.size(), 0);
        for (size_t j = hasIndex256 ? 1u : 0u; j < slots256.size(); ++j) {
            const size_t e = j - (hasIndex256 ? 1u : 0u);
            if (e < evtByAddr.size()) slots256[j] = evtByAddr[e];
        }
        ucEventHandlerByAddr_[Symbol::toLower(sub.name)] = std::move(slots256);
        applyEventHandlerAbi(sub);
        return hasIndex256;
    }
    return false;
}

// 链接期收口 C (PD §56.65): <控件>_<事件> / <变量>_<事件> 处理器在**本模块**里的声明拼写;
// 找不到返回空串。
// VB6 的名字不区分大小写: 控件叫 cmdOK, 处理器完全可以写成 `Private Sub CmdOK_Click()`
// (PhotoDemon dialog_AutosaveWarning / dialog_IDEWarning / FormEdgeEnhance / FormFindEdges);
// WithEvents 变量叫 m_lastUsedSettings, 处理器写成 m_LastUsedSettings_xxx (PhotoDemon ×9)。
// 处理器的**定义**按声明的拼写发 (visit(SubDecl) 用的是 sub.name), 所以控件 thunk /
// WithEvents 包装器的调用目标只能是这份拼写 —— 拿「控件名 / 变量名 + 事件名」重新拼一遍
// 得到的是另一枚符号 (PD x86 全量构建: LNK2019 ×13)。
// 按本模块的声明找, 不用全局 lookup: 两个窗体各有一枚同名处理器时, 全局 lookup 拿到的
// 可能是别的模块那份拼写。
std::string CCodeGen::handlerDeclaredName(Module& mod, const std::string& handlerName) const {
    const std::string loweredName = Symbol::toLower(handlerName);
    for (auto& d : mod.declarations) {
        if (!d || d->kind != ASTNodeKind::SubDecl) continue;
        auto& sub = static_cast<SubDecl&>(*d);
        if (!sub.typeParams.empty()) continue;
        if (Symbol::toLower(sub.name) == loweredName) return sub.name;
    }
    return std::string();
}

} // namespace vb6c3



