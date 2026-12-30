#include "backend/cgen.hpp"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <functional>

namespace vb6c3 {

// --- cgen_with.cpp: With 块语句生成 ---

void CCodeGen::visit(WithStmt& node) {
    // P17.1: With块 — 根据对象类型创建适当类型的临时变量
    WithObjInfo withInfo;
    std::string tempVar = "_vb6_with_" + std::to_string(tempCounter_++);
    std::string tempType = "void*";
    // 账 #305 新账 #471 站D′ (第一百七十七刀): 接收者本身是一枚 legacy 接口**视图**时,
    // 这一格非空 = 接口名。它同时决定两件事: 临时量的**类型** (视图是值结构体, 不是 void*)
    // 和临时量自己要不要登记进名册 (体内成员那两路主人只认名册里的名字)。
    std::string viewIface177;
    // 账 #305 (R4 收口): 上面那一位记的是 legacy 视图 (值结构体); 这一枚记的是**新式**视图
    // (薄指针 vb6_ivref_<I>*)。R4 之后可创建的空体接口类也进 ivreg_, 同一份 With 夹具
    // (k177/k178) 的接收者从值结构体变成薄指针; 不认这一档就落 COM 兜底 (编得过、读数 0)。
    // 两档共用一个"是不是视图"的判定位, 只有 tempType 与登记哪张名册不同。
    bool viewIvrefR4 = false;

    // 检测With对象类型: 遍历表达式判断
    if (node.object) {
        // 账 #305 第一百九十一刀: `With Me` —— Me 是 MeExpr, 不是 IdentifierExpr,
        // 上面按名查表的整条链都够不着 ⇒ tempType 落 void* ⇒ 体内 `.P` 走
        // vb6_ComGetObjectProp(me, …) (拿类结构体当 IDispatch). 类模块里
        // Me 就是本类实例, 直接按 ClassInstance 处理。
        if (node.object->kind == ASTNodeKind::MeExpr && isClassModule_) {
            withInfo.kind = WithObjKind::ClassInstance;
            withInfo.className = cIdent(moduleName_);
            tempType = "vb6_cls_" + withInfo.className + "*";
            withInfo.ctrlOrigName = withInfo.className;
        }
        // 第三百七十三刀: **窗体模块**里的 `With Me` —— 主体就是本窗体默认实例。
        // 体内 `.Proc` 是本窗体自有的 Sub/Function（与 `Me.Proc` 同一枚名字出口），
        // 不能当宿主属性去问 HWND（那一路答 438）。只立这一位标记，kind/tempType 不动：
        // `.Caption` / `.ScaleWidth` 这些还得走原来的窗口属性与 COM 兜底。
        if (node.object->kind == ASTNodeKind::MeExpr && isFormModule_) {
            withInfo.selfFormSubject = true;
        }
        // --- Fix 086: 方法调用链对象推断 (With .Sql(...) / With obj.Method(...)) ---
        // With 对象是 IndexOrCallExpr/MemberAccessExpr/WithMemberExpr (方法调用链) 时,
        // 用 inferClassTypeOfExpr 推断返回类. 此前 `With .Sql(...)` 解析为
        // IndexOrCallExpr (非裸 WithMemberExpr), 嵌套With分支不命中 → tempType void*
        // → 成员解析回退全局 lookupModule 捡错符号 (如 .Fetch 命中模块级 Sub Fetch,
        // 生成 vb6_Demo_Fetch(_vb6_with_N) 这类带多余参数的非法调用).
        // 仅接受项目 Class (排除 COM 类/接口/UDT), 其余情况走原有分支.
        if (node.object->kind == ASTNodeKind::IndexOrCallExpr
            || node.object->kind == ASTNodeKind::MemberAccessExpr
            || node.object->kind == ASTNodeKind::WithMemberExpr) {
            std::string inferred = inferClassTypeOfExpr(*node.object);
            if (!inferred.empty()) {
                const Symbol* clsSym = lookupModuleDotted(inferred);
                if (clsSym && clsSym->kind == SymbolKind::Class && !clsSym->isInterface) {
                    withInfo.kind = WithObjKind::ClassInstance;
                    withInfo.className = cIdent(inferred);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                    withInfo.ctrlOrigName = withInfo.className;
                } else if (clsSym && clsSym->kind == SymbolKind::Class && clsSym->isInterface) {
                    // 账 #305 第一百九十二刀: `With <返回视图的表达式>` —— 与裸名视图同一格:
                    // 临时量是**值拷贝**, 体内成员交给视图那几位主人 (临时量自身登记进名册)。
                    viewIface177 = clsSym->name;
                    withInfo.kind = WithObjKind::COMObject;
                    // 账 #305 (R4 收口): 同一枚接口若在 canonical 视图表 (ivreg_) 里, 值就是
                    // 薄指针 —— 照 legacy 的 `vb6_iface_<I>` 声明会拿到一枚**未定义**的类型名
                    // (k2947 的 `With MakeI()` / `With h.OwnView` 实测 C2065)。
                    if (ivLookupIface(clsSym->name)) {
                        viewIvrefR4 = true;
                        tempType = "vb6_ivref_" + cIdent(clsSym->name) + "*";
                    } else {
                        tempType = "vb6_iface_" + cIdent(clsSym->name);
                    }
                }
            }
        }
        // --- Fix 010n: New表达式检测 (With New ClassName) ---
        if (node.object->kind == ASTNodeKind::NewExpr) {
            auto& newExpr = static_cast<NewExpr&>(*node.object);
            std::string clsLower = newExpr.className;
            std::transform(clsLower.begin(), clsLower.end(), clsLower.begin(), ::tolower);
            // Fix 086: COM类检测 — With New ADODB.Stream 等 COM 类型没有项目
            // Class 符号 (ComClass/ComInterface 或未注册), 不能按项目类生成
            // vb6_cls_<X>* 临时 (类型未定义 → C2065). 转 COMObject 走后期绑定.
            const Symbol* newClsSym = lookupModuleDotted(newExpr.className);
            // 账 #305 第三百六刀: `With New <窗体>` —— 窗体在符号表里既不是 COM 类也不是
            // 工程 Class, 于是通用路把 New 发成 vb6_NewObject(L"<窗体>") (运行期查不到
            // ProgID, 恒 NULL), 体内 `.Show vbModal` 再落晚绑定 (实测
            // C3_LATEBIND_MISS name="Show" disp=00000000 kind=null ⇒ 窗体不弹;
            // ComCtlsDemo Command1/CommandButtonW1/Command4 三枚按钮全静默)。
            // 窗体在 C3 里是**默认实例 + HWND**, 所以这一格按 Form 控件档记:
            //   New <窗体>      → vb6_form_hwnd_<窗体>()  (首次引用即隐式 Load)
            //   .Show [modal]   → vb6_form_show_<窗体>(NULL) (modal 实参由 com_bind 追加,
            //                     与外部窗体那条 `Frm.Show` 同一个拼法)
            //   标量属性        → getControlPropReadFn(Form, …)(tempVar)
            // 函数名的拼写取 VB_Name (designerFiles_ 的键), 不取源码大小写 ——
            // 源码写 `New richtextboxform` 也得落到 vb6_form_hwnd_RichTextBoxForm。
            std::string formLower306 = Symbol::toLower(newExpr.className);
            if (knownFormModuleNames_.count(formLower306) && formLower306 != knownFormName_) {
                std::string formCanon306 = cIdent(newExpr.className);
                if (designerFiles_) {
                    for (const auto& kvF306 : *designerFiles_) {
                        if (Symbol::toLower(kvF306.first) == formLower306) {
                            formCanon306 = cIdent(kvF306.first);
                            break;
                        }
                    }
                }
                withInfo.kind = WithObjKind::COMObject;
                withInfo.ctrlType = FrmControlType::Form;
                withInfo.ctrlOrigName = formCanon306;
                tempType = "HWND";
            } else if (!newClsSym || newClsSym->kind == SymbolKind::ComClass
                || newClsSym->kind == SymbolKind::ComInterface) {
                withInfo.kind = WithObjKind::COMObject;
                tempType = "void*";
                withInfo.ctrlOrigName = cIdent(newExpr.className);
            } else {
                // "With New X" 总是类实例
                withInfo.kind = WithObjKind::ClassInstance;
                withInfo.className = cIdent(newExpr.className);  // Fix 011r-1
                tempType = "vb6_cls_" + withInfo.className + "*";
                withInfo.ctrlOrigName = withInfo.className;
            }
        }
        // --- Fix 010n: WithMemberExpr (嵌套With: With .Method()) ---
        else if (node.object->kind == ASTNodeKind::WithMemberExpr) {
            // 嵌套With: .Member() — 继承外层With的对象类型
            if (!withObjectInfoStack_.empty()) {
                const auto& outerInfo = withObjectInfoStack_.back();
                if (outerInfo.kind == WithObjKind::ClassInstance ||
                    outerInfo.kind == WithObjKind::COMObject) {
                    // 方法返回值通常是同类或另一个类实例
                    withInfo.kind = WithObjKind::ClassInstance;
                    // Fix <vbeclipse>: 不能无条件继承外层类名 —— 先问该成员的**声明返回类**。
                    // ucPerspective.ctl `With l_Folder` 内的 `With .Position`
                    // (Position As Rectangle) 若继承外层 "Folder", 内层 .Left/.Right/
                    // .Top/.Bottom 会被解析到 Folder 上, 生成 vb6_Folder_prop_let_Left
                    // → LNK2019; 且临时变量被强转成 vb6_cls_Folder* (实际是 Rectangle*).
                    // 取不到返回类时再退回继承外层类名 (Fix 011r-1 原行为).
                    if (!outerInfo.className.empty()
                        && node.object->kind == ASTNodeKind::WithMemberExpr) {
                        auto& wmRet = static_cast<WithMemberExpr&>(*node.object);
                        if (!wmRet.memberName.empty()) {
                            const std::string retClsWM =
                                getClassMethodReturnType(outerInfo.className, wmRet.memberName);
                            if (!retClsWM.empty()) withInfo.className = cIdent(retClsWM);
                        }
                    }
                    if (withInfo.className.empty()) withInfo.className = outerInfo.className;
                    if (!withInfo.className.empty()) {
                        tempType = "vb6_cls_" + withInfo.className + "*";
                    }
                } else if (outerInfo.kind == WithObjKind::FormControl ||
                           outerInfo.kind == WithObjKind::WithEventsCtrl) {
                    // 控件属性返回的对象 → 类实例
                    withInfo.kind = WithObjKind::ClassInstance;
                    // 控件方法返回的对象类型未知, 不设置className
                }
                // UDT/Unknown/BuiltinObject: 保持Unknown (struct.field访问)
            }
        }

        // --- IdentifierExpr: 标识符With对象 ---
        std::string objNameLower;
        std::string objOrigName;  // ucSlider: 设计期宏名保原始大小写 (vb6_hwnd_<Name>)
        if (node.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& idExpr = static_cast<IdentifierExpr&>(*node.object);
            objNameLower = idExpr.name;
            objOrigName = idExpr.name;
            std::transform(objNameLower.begin(), objNameLower.end(), objNameLower.begin(), ::tolower);
        }

        if (!objNameLower.empty()) {
            // 账 #305 新账 #471 站D′ (第一百七十七刀): 视图那一问**排在整条判定链之前**，
            // 只问名册那一位主人 (与 For Each / 站D 同一次查表)。视图就是 COM 对象，
            // 所以 kind 仍留 COMObject、**不开新档** —— WithObjKind 那一族被 15 份文件读，
            // 添一档的代价是整张判定表重排，收益是零；差的只是**值的形状**。
            viewIface177 = slotLegacyIfaceViewName(objNameLower);
            if (!viewIface177.empty()) {
                withInfo.kind = WithObjKind::COMObject;
                tempType = "vb6_iface_" + cIdent(viewIface177);
            } else {
                // 账 #305 (R4 收口): 同一问的**新式**档 —— 同一张名册的主人 (slotIvrefViewName),
                // 只是值是薄指针 (没有 `.vtbl` / `.obj` 两格)。kind 同样留 COMObject。
                const std::string ifaceR4w = slotIvrefViewName(objNameLower);
                if (!ifaceR4w.empty()) {
                    viewIface177 = ifaceR4w;
                    viewIvrefR4 = true;
                    withInfo.kind = WithObjKind::COMObject;
                    tempType = "vb6_ivref_" + cIdent(ifaceR4w) + "*";
                }
            }
            // Fix 161f-extlist: `With lv` —— lv 是**形参/局部持有的 ListView**
            // (`Sub RefillList(lv As ListView)`)。ListView 是真窗口, C 侧槽变量本身
            // 就是 HWND (调用点传的就是 vb6_hwnd_ListView1), 所以:
            //   HWND _vb6_with_N = lv;      ← 不是 (void*)(*lv)
            // 再把 _vb6_with_N 登记进 listViewSlotVars_, 让 .ListItems/.ColumnHeaders
            // 走 listViewHwndExprOf → vb6_ListView_ListItems((void*)_vb6_with_N)。
            // 否则落 COMObject 路径: `void* _vb6_with_N = (void*)(*lv)` +
            // vb6_ComGetObjectProp(_vb6_with_N, L"ListItems") —— 拿 HWND 当 IDispatch
            // 用, 编得过、运行期 0 行 0 列 (extlist RefillList 实测)。
            bool isLvSlot161f = listViewSlotVars_.count(objNameLower) > 0;
            auto itWE = knownWithEventsCtrlVars_.find(objNameLower);
            if (isLvSlot161f) {
                withInfo.kind = WithObjKind::COMObject;  // 让 .ListItems 走 COM 标记链
                withInfo.ctrlType = FrmControlType::ListView;
                withInfo.ctrlOrigName = objNameLower;
                tempType = "HWND";
            } else if (itWE != knownWithEventsCtrlVars_.end() && !witheventsCtrlObjVars_.count(objNameLower)) {  // P16: WithEvents控件 (优先于普通控件)
                withInfo.kind = WithObjKind::WithEventsCtrl;
                withInfo.ctrlType = itWE->second;
                auto itOrig = knownWithEventsCtrlOrigNames_.find(objNameLower);
                // 账 #305 第377刀: map 值现是**消费引用名** —— 类模块 = `me->x` (实例字段, 存 HWND),
                // 已是完整引用, 直接用作 With 块句柄; form/模块级 = 裸名 (仍走 vb6_hwnd_ 句柄别名档)。
                withInfo.ctrlOrigName = (itOrig == knownWithEventsCtrlOrigNames_.end())
                    ? ("vb6_hwnd_" + cIdent(objNameLower))
                    : (itOrig->second.compare(0, 4, "me->") == 0
                           ? itOrig->second
                           : ("vb6_hwnd_" + cIdent(itOrig->second)));
                tempType = "HWND";
            } else {
                // 窗体控件
                auto itCtrl = knownFormControls_.find(objNameLower);
                if (itCtrl != knownFormControls_.end()) {
                    withInfo.kind = WithObjKind::FormControl;
                    withInfo.ctrlType = itCtrl->second;
                    if (itCtrl->second == FrmControlType::Menu) {  // P20-36: Menu stores lowercase name for makeCtrlHwndArg
                        withInfo.ctrlOrigName = objNameLower;
                    } else {
                        withInfo.ctrlOrigName = "vb6_hwnd_" + cIdent(objNameLower);
                    }
                    tempType = "HWND";
                    // Fix <vbeclipse>: 工程内 UserControl 实例作 With 目标 (`With ucPerspective1`)
                    // —— 该名字是 .ctl 类的**实例**, 体内成员是类成员 (Sub/Property), 不是
                    // HWND 控件的 COM 属性. 此前一律 tempType=HWND → 体内 `WithEvents` 式
                    // 调用走 `vb6_ComCall(vb6_hwnd_ucPerspective1, L"AddView", ...)`, 拿 HWND
                    // 当 IDispatch 用 → RTL 报 "method AddView not found" (frmMain.Form_Load
                    // 建 perspective 全失败 → ucPerspective.Perspectives 恒为空 →
                    // InitializeAll 里 List.Item(0) 空表越界 → 0xC0000005 读 0xc).
                    // 与 cgen_expr_member_form_builtin.inc Fix 112 同口径: 成员交给
                    // resolveClassMemberCall 解析, this 取 vb6_UC_InstanceOf(hwnd).
                    auto itUCw = knownUserControlCtrlVars_.find(objNameLower);
                    if (itUCw != knownUserControlCtrlVars_.end()) {
                        withInfo.kind = WithObjKind::ClassInstance;
                        withInfo.className = cIdent(itUCw->second);
                        withInfo.ctrlOrigName = withInfo.className;
                        // 账 (prjNewAniGif): 工程内 UC 实例作 With 目标 —— 记下**设计期控件名**,
                        // 体内 `.Move/.Left/.Top/.Width` 这些是**容器 Extender** 成员, 不在 .ctl 类
                        // 上; 没有这个名字就只能发 `_vb6_with_0->Move` (C2039)。
                        withInfo.designerCtrlName = cIdent(objOrigName);
                        tempType = "vb6_cls_" + withInfo.className + "*";
                    }
                    // ucSlider (Proyecto1.vbp): `.pag` 设计期放的工程内 UserControl 也走上面
                    // 同一档 —— 但 emitDesignerControlDecls 没把它登记进 knownUserControlCtrlVars_
                    // (那份登记只在 .frm 的注册表里做)。于是 `With ucSlider1` 的 tempType 停在
                    // HWND, 体内 `.KnobWidth = ...` / `.LoadImgKnob ...` 全发成 `HWND.X = ...`
                    // (C2039 "KnobWidth 不是 HWND__ 的成员")。这里按控件类型名查 .ctl 规格补上类实例档.
                    if (isPropertyPageDesigner_ && withInfo.kind == WithObjKind::FormControl) {
                        auto itTN = knownFormControlTypeNames_.find(objNameLower);
                        if (itTN != knownFormControlTypeNames_.end()) {
                            if (const FrmFile* ucSpec = findUserControlSpec(itTN->second)) {
                                if (!ucSpec->form.formName.empty()) {
                                    withInfo.kind = WithObjKind::ClassInstance;
                                    withInfo.className = cIdent(ucSpec->form.formName);
                                    withInfo.ctrlOrigName = withInfo.className;
                                    withInfo.designerCtrlName = cIdent(objOrigName);
                                    tempType = "vb6_cls_" + withInfo.className + "*";
                                }
                            }
                        }
                    }
                }
            }

            // COM对象变量检测
            if (withInfo.kind == WithObjKind::Unknown) {
                // Fix 157f: knownObjectVars_ 跨过程不清空 (模块级/Object局部变量需持久),
                // 但先前过程的 Object 类型参数注册 (如 ByRef This As Object) 会残留同名字
                // 段. 若当前已知该名称为 UDT (knownUdtVars_), 优先按 struct 处理,
                // 避免 `With This` (UDT参数) 被误判 COMObject → .field 走 vb6_ComGet*Prop
                // 生成 C2172/C2440.
                if (knownObjectVars_.count(objNameLower) && !knownUdtVars_.count(objNameLower)) {
                    withInfo.kind = WithObjKind::COMObject;
                }
            }

            // Fix 043b: Early-bound COM variable detection (Dim x As Dictionary, etc.)
            // knownObjectVars_ only contains void* (late-binding) variables.
            // Early-bound COM variables (vb6_ComIface_IDictionary*, etc.) are in
            // knownTypedComVars_. Without this check, With blocks on early-bound
            // COM locals fall through as Unknown, causing .Add to be resolved as
            // the class's own method instead of COM dispatch (C2198).
            if (withInfo.kind == WithObjKind::Unknown) {
                if (knownTypedComVars_.count(objNameLower) && !knownUdtVars_.count(objNameLower)) {
                    withInfo.kind = WithObjKind::COMObject;
                }
            }

            // Fix <vbeclipse>: `With <本函数返回值变量>` —— VB 允许直接 With 当前函数的
            // 返回值变量 (名字 = 函数名)。实证 Perspective.cls:
            //     Public Function AddFolder(...) As Folder
            //        Set AddFolder = New Folder
            //        With AddFolder
            //           .FolderId = FolderId : .Ratio = ... : .RefId = ... : .Relationship = ...
            //        End With
            // 该变量在 C 侧叫 `vb6_ret_AddFolder`, 而"按名登记类型"的集合 (Fix 088c 等)
            // 记的是**C 名**; 这里按**裸 VB 名**查 knownClassVars_ 必然落空 → 接收者被
            // 降级成 COMObject → `.FolderId = …` 生成
            // `vb6_ComSetProp((void*)vb6_cls_Folder*, L"FolderId", …)`, RTL 侧
            // vb6_ComIsDispatchable 拒绝裸结构体 → "property not found" **静默丢弃**
            // → perspective 里一个 folder 都没有 → 后面 Err.Raise 1
            // ("No perspective found!") → 未处理 → ExitProcess(1)。
            // 用 currentReturnCType_ (Fix 054 已为 With-UDT 保存的返回类型 C 名) 判类:
            // 它有 "vb6_cls_" 前缀就说明返回值是**原生工程类实例**。天然只在本过程内有效
            // —— 返回值变量本就是过程局部的, 不该去污染模块级集合 (那会让同名的
            // 模块变量/别的过程被误判)。
            if (withInfo.kind == WithObjKind::Unknown && currentProc_
                && !currentProc_->name.empty()
                && currentReturnCType_.rfind("vb6_cls_", 0) == 0
                && Symbol::toLower(objNameLower) == Symbol::toLower(currentProc_->name)) {
                std::string retClsVbe = currentReturnCType_.substr(8);
                if (!retClsVbe.empty() && retClsVbe.back() == '*') retClsVbe.pop_back();
                if (!retClsVbe.empty()) {
                    withInfo.kind = WithObjKind::ClassInstance;
                    withInfo.className = cIdent(retClsVbe);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                }
            }

            // 类实例变量检测
            if (withInfo.kind == WithObjKind::Unknown) {
                auto itClassVar = knownClassVars_.find(objNameLower);
                if (itClassVar != knownClassVars_.end()) {
                    withInfo.kind = WithObjKind::ClassInstance;
                    // Fix 011r-1: 设置className, 让WithMemberExpr能精确解析该类方法
                    withInfo.className = cIdent(itClassVar->second);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                }
            }

            // Fix 043b: Class field detection — knownObjectVars_ and knownClassVars_
            // only contain local variables/parameters, NOT class fields. When a With
            // block targets a class field (e.g., `With Dic` where Dic is `Dim Dic As
            // Dictionary`), we need to check classVoidFieldMap_ (for void*/COM fields)
            // and classTypedFieldMap_ (for typed class fields) to determine the correct
            // WithObjKind. Without this, COM fields like Dictionary fall through as
            // Unknown, and .Add inside the With block gets resolved to the class's own
            // Add method instead of COM dispatch (C2198).
            if (withInfo.kind == WithObjKind::Unknown && isClassModule_) {
                // Check void* (COM) fields first
                if (classVoidFieldMap_) {
                    auto itV = classVoidFieldMap_->find(moduleName_);
                    if (itV != classVoidFieldMap_->end() && itV->second.count(objNameLower)) {
                        withInfo.kind = WithObjKind::COMObject;
                    }
                }
                // Check typed class fields (project class or COM interface)
                if (withInfo.kind == WithObjKind::Unknown && classTypedFieldMap_) {
                    auto itT = classTypedFieldMap_->find(moduleName_);
                    if (itT != classTypedFieldMap_->end()) {
                        auto itField = itT->second.find(objNameLower);
                        if (itField != itT->second.end()) {
                            const std::string& typeName = itField->second;
                            if (typeName.rfind("COM:", 0) == 0) {
                                // COM interface field (e.g., "COM:Dictionary")
                                withInfo.kind = WithObjKind::COMObject;
                            } else {
                                // Project class field (e.g., "cAsyncSocket")
                                withInfo.kind = WithObjKind::ClassInstance;
                                withInfo.className = cIdent(typeName);
                                tempType = "vb6_cls_" + withInfo.className + "*";
                            }
                        }
                    }
                }
            }

            // Fix 010n: UDT变量检测 → 设置正确的struct类型 (而非void*)
            // 这样 struct.field 访问才能通过编译 (C2224修复)
            if (withInfo.kind == WithObjKind::Unknown) {
                auto itUdt = knownUdtVars_.find(objNameLower);
                if (itUdt != knownUdtVars_.end()) {
                    tempType = itUdt->second;  // e.g., "vb6_type_OPENFILENAME"
                    // Keep Unknown kind — struct.field 访问对UDT是正确的
                    // Fix 037: 注册 With 临时变量到 knownUdtVars_, 让嵌套 UDT 字段
                    // 访问 (如 _vb6_with_N.DecrBuffer.Data(0)) 能推断出 UDT 类型,
                    // 正确生成 VB6_SA_AT 而非误当函数调用 (C2064).
                    knownUdtVars_[tempVar] = itUdt->second;
                    knownLocalVars_.insert(tempVar);
                }
            }

            // Fix 054: With目标为当前函数UDT返回值 (如 With QRCodegenMakeBytes → vb6_ret_QRCodegenMakeBytes)
            // 函数返回变量不在 knownUdtVars_ 中, 但返回类型可能是UDT
            if (withInfo.kind == WithObjKind::Unknown && !currentReturnVar_.empty()) {
                std::string retLower = currentReturnVar_;
                std::transform(retLower.begin(), retLower.end(), retLower.begin(), ::tolower);
                if (retLower.find(objNameLower) != std::string::npos) {
                    // objName matches the return variable → check return type
                    if (currentReturnCType_.rfind("vb6_type_", 0) == 0) {
                        tempType = currentReturnCType_;
                        knownUdtVars_[tempVar] = currentReturnCType_;
                        knownLocalVars_.insert(tempVar);
                    }
                }
            }

            // 账 #305 第二百六十九刀: `With <本类的一枚成员过程>` —— 裸名既不是变量也不是
            // 字段, 上面那几张"按名登记"的名册都问不中 ⇒ kind 留 Unknown ⇒ 行尾兜底成
            // COMObject。但它在 VB 里就是"调本类的 Function/Property Get 拿到的对象",
            // 返回类型是工程类 ⇒ 它就是类实例, 体内成员该走类成员直调那一条既有路。
            // 实证靶工程 ComCtlsDemo\Builds\ListView\LvwListSubItem.cls:89/103/125/135/142
            // (LvwListSubItem.cls:33 `Private Function ShadowListView() As ListView`):
            // 修复前发
            //   void* _vb6_with_1 = (void*)vb6_LvwListSubItem_ShadowListView((void*)me);
            //   vb6_ComCall(_vb6_with_1, L"FListItemVerify", …)   ← 拿裸结构体指针当 IDispatch
            // 而同一条 VB 写在体外 (LvwListItem.cls:133) 发的是直调
            //   vb6_ListView_FListItemVerify(vb6_LvwListItem_ShadowListView((void*)me), …)
            // ⇒ 同一事实两形两答; x86 名册里这一族空转 7040 次 (台账行 5026)。
            // 与上面"With 本函数返回值变量"那一格同一条判据 (getClassMethodReturnType
            // 只对真实工程 Class 返回类名, rev7 口径), 区别只是那次查的是**过程自己**、
            // 这一次查的是**本类的成员**。位置放在所有名册之后、内置对象之前:
            // 局部/形参/字段在 VB 作用域里都盖过类成员, 先到先得的次序不许倒。
            // 口径(用户定): 不在通用晚绑定出口加类型特判, 只在分类这一处答。
            if (withInfo.kind == WithObjKind::Unknown && isClassModule_) {
                const std::string retCls269 = getClassMethodReturnType(moduleName_, objNameLower);
                if (!retCls269.empty() && isProjectClassName(retCls269)) {
                    withInfo.kind = WithObjKind::ClassInstance;
                    withInfo.className = cIdent(retCls269);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                    withInfo.ctrlOrigName = withInfo.className;
                }
            }

            // Fix 010l: 内置全局对象检测 (Err/App/Screen/Printer/Clipboard/Debug)
            if (withInfo.kind == WithObjKind::Unknown) {
                if (objNameLower == "err" || objNameLower == "app" ||
                    objNameLower == "screen" || objNameLower == "printer" ||
                    objNameLower == "clipboard" || objNameLower == "debug" ||
                    objNameLower == "console") {  // Fix 161: Console (twinBASIC 口径)
                    withInfo.kind = WithObjKind::BuiltinObject;
                    withInfo.ctrlOrigName = objNameLower;  // store lowercase name
                }
            }
        }

        // --- Fix 010n: MemberAccessExpr (With obj.member / With me.member) ---
        if (node.object->kind == ASTNodeKind::MemberAccessExpr && withInfo.kind == WithObjKind::Unknown) {
            auto& memExpr = static_cast<MemberAccessExpr&>(*node.object);
            std::string memberLower = memExpr.memberName;
            std::transform(memberLower.begin(), memberLower.end(), memberLower.begin(), ::tolower);

            // With <native control collection> (e.g. FrmStats `With ListView1.ListItems`):
            // this object is a runtime collection handle (void*), NOT a project class.
            // Leaving kind Unknown let the empty-className ClassInstance fallback below
            // resolve `.Add` to a same-named project method (`vb6_CInterfaces_Add`) and
            // crash (AV in vb6_ComIsProjectObject).  Route .Add/.Clear/... through
            // vb6_ComCall(_vb6_with_N, ...) like direct ListView1.ListItems.Add does.
            {
                FrmControlType collRcvType = FrmControlType::Unknown;
                bool isCtrlColl = false;
                Vb6Type ctrlVisType = Vb6Type::Unknown;
                if (memExpr.object
                    && ctrlMemberPropType(memExpr.object.get(), "Visible", ctrlVisType, &collRcvType)) {
                    if (collRcvType == FrmControlType::ListView
                        && (memberLower == "listitems" || memberLower == "columnheaders")) isCtrlColl = true;
                    else if (collRcvType == FrmControlType::TreeView && memberLower == "nodes") isCtrlColl = true;
                    else if (collRcvType == FrmControlType::Toolbar && memberLower == "buttons") isCtrlColl = true;
                    else if (collRcvType == FrmControlType::StatusBar && memberLower == "panels") isCtrlColl = true;
                    else if (collRcvType == FrmControlType::ImageCombo
                        && (memberLower == "comboitems" || memberLower == "selecteditem")) isCtrlColl = true;
                }
                if (isCtrlColl) {
                    withInfo.kind = WithObjKind::COMObject;
                    withInfo.className.clear();
                    withInfo.ctrlType = FrmControlType::Unknown;
                    withInfo.ctrlOrigName.clear();
                    tempType = "void*";
                }
            }
            if (withInfo.kind != WithObjKind::Unknown) {
                // handled above as native control collection
            } else {

            // Fix 090s: MAE 目标是「宿主类的字段」时按宿主类查字段表 — With
            // Http.RequestDataQuery (Http As cHttpClient, RequestDataQuery As New
            // Dictionary = COM void* 字段): 此前成员不在 knownClassVars_ 后走
            // memSym 全局查找, 捡到 Dictionary 符号按 ClassInstance +
            // vb6_cls_Dictionary* 处理 → .Item("k")=v 生成结构体字段调用 C2039.
            // 正确按宿主类 classVoidFieldMap_/classTypedFieldMap_ 分类: void*/
            // COM: → WithObjKind::COMObject (COM dispatch), 项目类 → ClassInstance.
            std::string hostCls90s = memExpr.object ? inferClassTypeOfExpr(*memExpr.object) : "";
            if (!hostCls90s.empty()) {
                if (classVoidFieldMap_) {
                    auto itV90s = classVoidFieldMap_->find(hostCls90s);
                    if (itV90s != classVoidFieldMap_->end() && itV90s->second.count(memberLower)) {
                        withInfo.kind = WithObjKind::COMObject;
                        withInfo.ctrlOrigName = hostCls90s;
                    }
                }
                if (withInfo.kind == WithObjKind::Unknown && classTypedFieldMap_) {
                    auto itT90s = classTypedFieldMap_->find(hostCls90s);
                    if (itT90s != classTypedFieldMap_->end()) {
                        auto itF90s = itT90s->second.find(memberLower);
                        if (itF90s != itT90s->second.end()) {
                            if (itF90s->second.rfind("COM:", 0) == 0) {
                                withInfo.kind = WithObjKind::COMObject;
                                withInfo.ctrlOrigName = hostCls90s;
                            } else {
                                withInfo.kind = WithObjKind::ClassInstance;
                                withInfo.className = cIdent(itF90s->second);
                                tempType = "vb6_cls_" + withInfo.className + "*";
                                withInfo.ctrlOrigName = withInfo.className;
                            }
                        }
                    }
                }
            }

            // Fix <vbeclipse> rev8: 宿主类已知时, 成员归属**由宿主类决定**, 不得再让
            // 全局同名变量 (knownClassVars_ 等) 认领。三个条件缺一不可:
            //   ① hostCls90s 推得出宿主类 ② resolveClassMemberCall 命中该成员
            //   —— 两者合起来才说明 "这个 .X 是宿主类的 X", 而不是别处的同名变量。
            //
            // 为什么必须加: ucFolder.AddView 的形参就叫 `View` (ByRef View As View),
            // 工程类兜底把 knownClassVars_["view"] 登记成 View 类; 而方法体里
            // `With View.View` 的**成员名**也是 "view" → 下面 line 350 的全局名字
            // 匹配撞车 → kind=ClassInstance(View) → tempType=vb6_cls_View*,
            // 而 vb6_View_prop_get_View() 实际返回 void* (View.cls:66 `As Object`)
            // → 块内 .hWnd/.Caption/.Icon 按类字段发 → C2039 "hWnd 不是
            // vb6_cls_View 的成员" ×12 (ucFolder.c 240/241/262)。
            //
            // 处置: 清空判定让下面 needHostCls113 段接手, 由 getClassMethodReturnType
            // 按属性**真实返回类型**分流 (工程类 → ClassInstance; As Object → 空,
            // 由本段末尾的 rev8 补成 COMObject 晚绑定)。
            const bool hostOwnsMemberV8 =
                !hostCls90s.empty()
                && !resolveClassMemberCall(hostCls90s, memExpr.memberName).empty();
            if (hostOwnsMemberV8) {
                withInfo.kind = WithObjKind::Unknown;
                withInfo.className.clear();
                withInfo.ctrlOrigName.clear();
                tempType = "void*";
            }

            // 检查成员是否为类实例变量 (me.member As SomeClass)
            if (!hostOwnsMemberV8
                && knownClassVars_.find(memberLower) != knownClassVars_.end()) {
                withInfo.kind = WithObjKind::ClassInstance;
                // Fix 011r-1: 获取成员的类名, 设置tempType
                auto itClassVar = knownClassVars_.find(memberLower);
                if (itClassVar != knownClassVars_.end()) {
                    withInfo.className = cIdent(itClassVar->second);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                }
            } else if (!hostOwnsMemberV8 && knownObjectVars_.count(memberLower)) {
                withInfo.kind = WithObjKind::COMObject;
            } else if (!hostOwnsMemberV8 && knownUdtVars_.count(memberLower)) {
                // UDT成员: 使用struct类型 (如 With ofn → vb6_type_OPENFILENAME)
                auto itUdt = knownUdtVars_.find(memberLower);
                if (itUdt != knownUdtVars_.end()) {
                    tempType = itUdt->second;
                    // Fix 037: 注册 With 临时变量到 knownUdtVars_
                    knownUdtVars_[tempVar] = itUdt->second;
                    knownLocalVars_.insert(tempVar);
                }
            } else if (withInfo.kind == WithObjKind::Unknown) {
                // Fix 090s: kind 已被上面 hostCls90s 字段表解析 (COMObject/ClassInstance)
                // 时不再走 memSym 兜底 — 否则 With Http.RequestDataQuery (RequestDataQuery
                // As New Dictionary = COM void* 字段, A1 已置 COMObject) 被
                // lookup("RequestDataQuery") 捡到 Dictionary 符号 → 覆盖成 ClassInstance
                // + vb6_cls_Dictionary* → .Item(k)=v 生成结构体字段调用 C2039.
                // 尝试从符号表推断类型
                Symbol* memSym = symTab_.lookupModule(memExpr.memberName);
                if (!memSym) memSym = symTab_.lookup(memExpr.memberName);
                if (memSym) {
                    if (memSym->type == Vb6Type::UserDefinedType) {
                        // 查找UDT类型的C标识符
                        // TODO: Symbol没有存储typeRefName, 需要其他方式
                    } else if (memSym->type == Vb6Type::Object) {
                        withInfo.kind = WithObjKind::ClassInstance;
                        // Fix 011r-1: 若Symbol有variableTypeName, 用之; 否则className未知
                        // <vbeclipse>: 但 variableTypeName 里记的**可能是 COM/RTL 建模的类型**
                        // (stdole.StdFont 最典型) —— 那种没有类模块去发 prop_let_/成员定义,
                        // 按类实例发码就是"调一个不存在的函数" ⇒ LNK2019 (实测 Charts 2020
                        // `Property Set Font`: vb6_StdFont_prop_let_* 8 个全无定义, 每个
                        // .ctl 各 9 个未解析符号)。只有**工程类**才配当这个类名; 否则
                        // className 留空、tempType 保持 void*, 下游按"类名未知"走
                        // vb6_ComSetProp 晚绑定 (与 dev 同一形态)。
                        if (!memSym->variableTypeName.empty()
                            && isProjectClassName(memSym->variableTypeName)) {
                            withInfo.className = cIdent(memSym->variableTypeName);
                            tempType = "vb6_cls_" + withInfo.className + "*";
                        }
                    }
                }
                // czUI fix: 宿主伪对象的属性 (UserControl.Parent / Extender.X 等)
                // 是容器窗体对象 — 运行时只有 HWND, 没有项目类。落到下面的
                // ClassInstance 兜底会让 .Left 等成员撞上 VB 内置函数符号
                // (Left$) 被解析成 vb6_<类>_Left(withObj) → LNK2019
                // (czUI.ctl ToggleFullScreen 实测)。转 COMObject 晚绑定,
                // .Left/.Top/.Width/.Height 走 vb6_ComGetIntProp。
                if (withInfo.kind == WithObjKind::Unknown && memExpr.object &&
                    memExpr.object->kind == ASTNodeKind::IdentifierExpr) {
                    auto& objId133w = static_cast<IdentifierExpr&>(*memExpr.object);
                    std::string objLower133w = Symbol::toLower(objId133w.name);
                    // 账 #278 §B120: 这一问由那张表答。
                    if (hostPseudoIsObject(objLower133w)) {
                        withInfo.kind = WithObjKind::COMObject;
                    }
                }
                // 无法确定类型时默认为类实例 (void*不支持.member访问)
                if (withInfo.kind == WithObjKind::Unknown && tempType == "void*") {
                    withInfo.kind = WithObjKind::ClassInstance;
                }
            }
            // Fix <vbeclipse>: MAE 目标是「宿主类的属性 Get」而非数据字段时, 上面
            // classVoidFieldMap_/classTypedFieldMap_ 都查不到 → kind 落到**空
            // className** 的 ClassInstance。ucPerspective.ctl `With Folder.Views`
            // (Folder 是 ByRef Folder 类形参, Views 是 Folder 类的 Property Get
            // As List) 即此形: 块内 .IsEmpty 被 cgen_expr_with.cpp 的 className
            // 为空兜底 (symTab_.lookupModule 全局捡同名成员) 套上**当前模块**前缀
            // → vb6_ucPerspective_IsEmpty (LNK2019); .Count/.Item 只是碰巧唯一命中
            // List 类才显得正常。
            // 与 inferClassTypeOfExpr 的 MemberAccessExpr 分支对齐, 用
            // getClassMethodReturnType 取属性返回类。该函数仅对真实项目 Class
            // 返回类名, String/Long 等标量属性返回 "" (Fix 085b 语义不变)。
            //
            // 触发条件是 **className 为空** 而非 kind==Unknown: 上面的
            // symTab_.lookupModule(memberName) 兜底在 memSym->type==Object 而
            // variableTypeName 为空时, 会把 kind 置成 ClassInstance 却留下空
            // className — 只判 Unknown 抓不到。
            // (l_Folder.Views 等能工作是因 knownClassVars_ 里恰好有别的过程登记过
            //  名为 "views" 的 List 变量, 属巧合, 不可依赖。)
            const bool needHostCls113 =
                (withInfo.kind == WithObjKind::ClassInstance && withInfo.className.empty())
                || (withInfo.kind == WithObjKind::Unknown);
            if (needHostCls113) {
                // Fix <vbeclipse>: `<host>.<PropertyGet>` 且推断不出宿主类时, 用该
                // PropertyGet 的返回类型当 With 块类 (见 getClassMethodReturnType 中
                // 同名 Fix 的说明: 跨模块 PropertyGet 的 type 常记 Variant, 靠
                // variableTypeName 才能取到返回类). 治 `With Folder.Views` 推不出
                // List → 块内 .IsEmpty 落到模块级兜底 → vb6_ucPerspective_IsEmpty.
                std::string retClsProp = hostCls90s.empty()
                    ? std::string()
                    : getClassMethodReturnType(hostCls90s, memberLower);
                // <vbeclipse>: 但**只有工程类**才配当 ClassInstance —— 它的 prop_let_/
                // prop_set_ 由类模块自己发定义。COM/RTL 建模的类型 (stdole.StdFont 最典型:
                // RTL 里只有 `typedef vb6_ComIface_Font vb6_cls_StdFont;`) 没有那份定义,
                // 按类实例发码就是"调一个不存在的函数" ⇒ LNK2019 (实测 Charts 2020 的
                // ucChartArea/ucChartBar/ucPieChart/ucTreeMaps 的 `Property Set Font`:
                // 8 个 vb6_StdFont_prop_let_* 全无定义, 每个 .ctl 各 9 个未解析符号)。
                // 不满足就维持原来的 kind (COMObject 那条路发 vb6_ComSetProp, 与 dev 相同)。
                if (!retClsProp.empty() && isProjectClassName(retClsProp)) {
                    withInfo.kind = WithObjKind::ClassInstance;
                    withInfo.className = cIdent(retClsProp);
                    tempType = "vb6_cls_" + withInfo.className + "*";
                    withInfo.ctrlOrigName = withInfo.className;
                } else if (hostOwnsMemberV8) {
                    // Fix <vbeclipse> rev8: 成员确属宿主类, 但返回类型**不是工程类**
                    // —— 最典型就是 `Property Get View() As Object` (View.cls:66)。
                    // getClassMethodReturnType 对 As Object 返回空 (rev7 收紧后的
                    // 正确行为), 若放任 kind 留 Unknown, 下面的 `tempType=="void*"`
                    // 兜底会把它按 ClassInstance + 空 className 处理, 块内 .hWnd
                    // 走 `tempVar->hWnd` (void* 取成员) → C2223。
                    // As Object 的语义就是 IDispatch → 必须转 COMObject 晚绑定,
                    // 块内 .hWnd/.Caption 由 vb6_ComGetProp 运行时问窗体。
                    withInfo.kind = WithObjKind::COMObject;
                    withInfo.className.clear();
                    tempType = "void*";
                }
            }
            }  /* end else: non-native-collection MemberAccessExpr */
        }

        // --- Fix 010n: IndexOrCallExpr (With arr(idx) / With func()) ---
        if (node.object->kind == ASTNodeKind::IndexOrCallExpr && withInfo.kind == WithObjKind::Unknown) {
            // 数组元素或函数返回值 — 通常是类实例或VARIANT
            // 数组元素访问如 m_uWindowState(0) → VARIANT UDT
            auto& callExpr = static_cast<IndexOrCallExpr&>(*node.object);
            if (callExpr.callee && callExpr.callee->kind == ASTNodeKind::IdentifierExpr) {
auto& idExpr = static_cast<IdentifierExpr&>(*callExpr.callee);
            std::string arrLower = idExpr.name;
            std::transform(arrLower.begin(), arrLower.end(), arrLower.begin(), ::tolower);
            // Fix <c3-menu3d>: 控件数组元素作 With 目标 — `With ImgMenu(ImgNum)` 在 VB6
            // 绑定**控件对象** (PictureBox 数组元素), 不是其默认属性 Picture; With 表达式
            // 从不自动解引用默认属性. 此前这里 kind 落 COMObject (行尾 fallback) + Fix 110b
            // 把对象表达式压成 vb6_GetControlPicture(...) → 块内 .Picture/.AutoRedraw/
            // .Visible/.TabStop 全被 vb6_ComSetProp 打到临时图片对象, 控件自身从未被设置
            // (Menu3D 环形图标空白而 ImgMenu 控件已被 RuotaMenu 移到环位). 与普通控件
            // 同口径: FormControl + HWND 型 With 临时, 触发下方 suppressDefaultProp_ 抑制
            // 默认属性解析.
            if (knownControlArrays_.count(arrLower)) {
                auto itWithCtrl = knownFormControls_.find(arrLower);
                if (itWithCtrl != knownFormControls_.end()
                    && itWithCtrl->second != FrmControlType::Menu) {
                    withInfo.kind = WithObjKind::FormControl;
                    withInfo.ctrlType = itWithCtrl->second;
                    withInfo.ctrlOrigName = arrLower;
                    tempType = "HWND";
                }
            }
            // Fix 055: 优先检查UDT数组元素类型
                auto itUdtArr = arrayUdtElemTypes_.find(arrLower);
                if (itUdtArr != arrayUdtElemTypes_.end()) {
                    tempType = itUdtArr->second;  // e.g. "vb6_type_RECT"
                    // 注册到knownUdtVars_, 让后续字段访问正确
                    knownUdtVars_[tempVar] = itUdtArr->second;
                    knownLocalVars_.insert(tempVar);
                } else {
                    // 检查是否为已知数组 → 元素类型
                    auto itArr = arrayElemTypes_.find(arrLower);
                    if (itArr != arrayElemTypes_.end()) {
                        if (itArr->second == Vb6Type::UserDefinedType) {
                            tempType = "vb6_VARIANT";  // UDT数组元素存储为VARIANT (fallback, should be caught above)
                        } else if (itArr->second == Vb6Type::Variant || itArr->second == Vb6Type::Object) {
                            tempType = "vb6_VARIANT";
                        }
                    }
                }
            }
            // Fix 160w: Function 返回 UDT 的 With 目标 (Common.bas `With
            // GetAppVersionInfo()`, Function As VS_FIXEDFILEINFO). callee 符号是
            // Function 且返回 UserDefinedType → tempType = vb6_type_<UDT名>, kind 保持
            // Unknown 走 struct 字段访问. 否则 void* fallback 发射
            // `(void*)vb6_Common_GetAppVersionInfo()` → C2440 (struct→void*).
            if (withInfo.kind == WithObjKind::Unknown && tempType == "void*"
                && callExpr.callee && callExpr.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& fnId160w = static_cast<IdentifierExpr&>(*callExpr.callee);
                Symbol* fnSym160w = symTab_.lookupModule(fnId160w.name);
                if (!fnSym160w) fnSym160w = symTab_.lookup(fnId160w.name);
                if (fnSym160w && fnSym160w->kind == SymbolKind::Function
                    && fnSym160w->type == Vb6Type::UserDefinedType
                    && !fnSym160w->variableTypeName.empty()) {
                    tempType = "vb6_type_" + cIdent(fnSym160w->variableTypeName);
                    knownUdtVars_[tempVar] = tempType;
                    knownLocalVars_.insert(tempVar);
                }
            }
            // 函数返回值且仍为void* → 默认按 COM 后期绑定分发
            if (withInfo.kind == WithObjKind::Unknown && tempType == "void*") {
                // Fix 090y: void* With 目标 (COM 方法返回对象, 如 cIni.Section As
                // Dictionary) → COMObject (后期绑定 dispatch). 此前 ClassInstance
                // (className 空) → WithMemberExpr 成员解析落入全局符号表撞名
                // (cTimers.Item) → 左值错误 C2106. UDT 目标 tempType=vb6_type_*
                // 不受影响; Variant-对象目标运行时 dispatch 也更贴合 COM 语义.
                withInfo.kind = WithObjKind::COMObject;
            }
        }

        // --- 最终回退: void* 不支持 .member 访问 → COM 后期绑定分发 ---
        // Fix 090y: (同上方 Fix, 独立于 isClassModule_ 字段检测的最终兜底)
        // UDT struct (vb6_type_*) 目标 tempType 非 void* → 不受影响.
        if (withInfo.kind == WithObjKind::Unknown && tempType == "void*") {
            withInfo.kind = WithObjKind::COMObject;
        }
        // Fix 054: tempType 已解析为 UDT struct (vb6_type_*) → 保持 Unknown, 用 struct.field 访问
        if (withInfo.kind == WithObjKind::ClassInstance && tempType.rfind("vb6_type_", 0) == 0) {
            withInfo.kind = WithObjKind::Unknown;
        }
    }

    // Fix 092o: 本帧 withInfo 延后到目标表达式生成之后再入栈 — 若提前入栈, 嵌套
    // With 的目标表达式 (.ReturnJson()) 会以内层 className (cJson) 解析外层成员
    // (实为 cHttpClient 的 ReturnJson) → 解析失败退化为数据字段访问 (cAliyunCaptcha
    // 222: `_vb6_with_3->ReturnJson()` C2039 + 实参丢失). 见下方 emitExpr 之后的入栈.

    // Fix 010l: BuiltinObject 不需要临时变量 — 属性读写直接映射为RTL函数调用
    if (withInfo.kind == WithObjKind::BuiltinObject) {
        withObjectInfoStack_.push_back(withInfo);  // Fix 092o: BuiltinObject 无目标表达式, 直接入栈
        // 推入占位符以保持 withObjectVars_ 与 withObjectInfoStack_ 同步
        withObjectVars_.push_back(withInfo.ctrlOrigName);
        c_.emitLine("{");
        c_.indent();
        emitStmtList(node.body);
        c_.dedent();
        c_.emitLine("}");
        withObjectVars_.pop_back();
        withObjectInfoStack_.pop_back();
        return;
    }

    // 账 §56.59: 跨窗体 / Me 窗体的控件数组元素作 With 目标 —— 与同一模块的控件数组
    // （上面的 FormControl 支）同口径：交出控件本身，不折默认成员。
    bool withCtrlArrX = false;
    if (node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& wcX = static_cast<IndexOrCallExpr&>(*node.object);
        if (wcX.callee && wcX.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& wmX = static_cast<MemberAccessExpr&>(*wcX.callee);
            const std::string wfX = wmX.object ? formNameOfRefExpr(*wmX.object) : std::string();
            if (!wfX.empty()) {
                withCtrlArrX = ctrlArrayElemDefaultProp(wfX, wmX.memberName).folds;
            }
        }
    }

    /* 账 #305 第65刀: 跨窗体裸控件作 With 目标 (`With frmMain.txtTime`) 同样交控件本身。 */
    bool withExtCtrlX = false;
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& wmXe = static_cast<MemberAccessExpr&>(*node.object);
        if (wmXe.object) {
            const std::string wfXe = formNameOfRefExpr(*wmXe.object);
            if (!wfXe.empty() && findExternalFormControl(wfXe, wmXe.memberName) != nullptr)
                withExtCtrlX = true;
        }
    }
    // P17.1: 抑制With对象表达式的默认属性解析
    bool prevSuppress = suppressDefaultProp_;
    if (withInfo.kind == WithObjKind::FormControl || withInfo.kind == WithObjKind::WithEventsCtrl
        || withCtrlArrX || withExtCtrlX) {
        suppressDefaultProp_ = true;
    }

    emitExpr(*node.object);

    suppressDefaultProp_ = prevSuppress;

    // §11.282 (第三百刀): 上面那条入口闸只登记「这一帧的主体是 Object 槽」，真正报 91 的是
    // 体内 `comObjExpr_ = tempVar;` 那两站（读的那一句）—— 入口报会把目标写坏。
    // （这一段是本刀第一版的入口闸，已废：保留说明供后来者别再往入口放。）

    // 账 #299 (§B130) 第二十五刀: 这一路以前**从不消费**那枚 COM 标记。
    // `With SB1.Panels` 的 emitExpr 把接收者留在宿主槽上、把成员名挂在标记里，于是两件事同时发生:
    //   ① 体内每一档成员按"不是集合"去问 (实测 `.Count` 交 0)；
    //   ② 那枚标记漏进体内**第一条语句**，把 `c = .Count` 发成
    //      `vb6_ComSetProp(<宿主>, L"Panels", …)` —— 一次读变成往控件写属性 (不响、不崩)。
    // 消费口径与 Set 那一路同一个出口 (memberCollectionObjectExpr 一处答"这枚成员集合怎么立"),
    // 答不出就一字不变 —— 本刀不顺手改别的 With 形 (#260 那一族的剩余形状另说)。
    if (isComMarker_) {
        std::string collW = memberCollectionObjectExpr(comObjExpr_, comMemberName_);
        if (!collW.empty()) {
            lastExpr_ = collW;
            isComMarker_ = false;
            comObjExpr_.clear();
            comMemberName_.clear();
        }
    }

    // 账 #305 第三百三十七刀: With 目标链的**尾层成员**兜底解。
    // `With ControlFile.CommandBar.Controls` —— emitExpr 只解到第一层
    // (GetObjectProp(ControlFile, CommandBar)), 尾层 "Controls" 挂在 marker 里
    // (generic_access 的链协议: 解一层留一员)。上面 #299 那格只认已知集合,
    // 其余 (Codejock 的 CommandBarControls 等) 全漏 => With 体整个骑在错误对象上
    // (菜单建不出来, .Add 全部 0x80020006), 尾层标记还漏进体内首条语句
    // (Set ControlNew = .Add(...) 被发成 SetRef(<With 目标>, L"Controls", ...))。
    // 这里把尚挂着的尾层成员解成对象值再继续。
    if (std::getenv("C3_DBG_ST")) {
        std::cerr << "[ST-WITH] marker=" << isComMarker_ << " obj=" << comObjExpr_ << " mem=" << comMemberName_ << " le=" << lastExpr_.substr(0,60) << std::endl;
    }
    if (isComMarker_ && !comMemberName_.empty()) {
        resolveComValue("Object");
        isComMarker_ = false;
        comObjExpr_.clear();
        comMemberName_.clear();
    }

    // 账 #305 第三百六刀: 窗体那一格的 New 入口 (判定见上方 NewExpr 段)。
    // emitExpr(NewExpr) 对窗体名只会发 vb6_NewObject(L"<窗体>"), 这里换成窗体
    // 默认实例访问器 —— 首次引用即隐式 Load, 正是 VB6 `New <窗体>` 的语义。
    if (withInfo.kind == WithObjKind::COMObject
        && withInfo.ctrlType == FrmControlType::Form
        && node.object->kind == ASTNodeKind::NewExpr) {
        lastExpr_ = "vb6_form_hwnd_" + withInfo.ctrlOrigName + "()";
    }

    // Fix <vbeclipse>: 工程内 UserControl 实例作 With 目标时, 目标表达式要取**宿主窗口
    // 反查到的实例指针** (vb6_UC_InstanceOf(hwnd)), 而不是裸 HWND 槽 —— 否则 tempType
    // vb6_cls_<UC>* 被灌入一个 HWND, 体内成员调用等于拿 HWND 当结构体解引用.
    // (与 cgen_expr_member_form_builtin.inc:264 的 thisArg 同构.)
    if (withInfo.kind == WithObjKind::ClassInstance
        && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& idW = static_cast<IdentifierExpr&>(*node.object);
        auto itUCw2 = knownUserControlCtrlVars_.find(Symbol::toLower(idW.name));
        if (itUCw2 != knownUserControlCtrlVars_.end()) {
            // emitExpr 对 FormControl 标识符不发 HWND 槽 (那由 FormControl 专用发射分支
            // 用 ctrlOrigName 拼), 这里必须显式取 hwnd 实参再反查实例.
            lastExpr_ = "(vb6_cls_" + cIdent(itUCw2->second) + "*)vb6_UC_InstanceOf("
                      + makeCtrlHwndArg(Symbol::toLower(idW.name), withInfo.ctrlType) + ")";
        } else if (isPropertyPageDesigner_ && !withInfo.designerCtrlName.empty()) {
            // ucSlider (Proyecto1.vbp): `.pag` 上的工程内 UC —— emitExpr(IdentifierExpr) 发的是
            // `me->ucSlider1` (设计期子控件字段), 但类实例 With 要的是实例指针; .pag 的槽就是
            // `vb6_hwnd_<控件名>` (见 designer 框架 vb6_UC_DesignSlotOf), 直接按类指针落地.
            lastExpr_ = "(vb6_cls_" + withInfo.className + "*)vb6_hwnd_" + withInfo.designerCtrlName;
        }
    }

    // Fix 110c: With <UDT 数组元素 / UDT 嵌套字段> — 形如 m_Serie(i).Rects(j)、
    // m_Item(i).LegendRect 等. 这类目标在 C 里是**结构体值**, 若 tempType 仍是
    // void*, 下方会发射 `(void*)<结构体>` → C2440 ("无法从 vb6_type_RectL 转换
    // 为 void *"), 或对 void* 目标做 ->members 访问 → C2224/C2039.
    // 用已有的 UDT 类型推断 (走 arrayUdtElemTypes_ + udtMembers 成员表) 得到
    // 精确的 vb6_type_X, 让 With 体按 struct 字段访问 (_vb6_with_N->Left).
    if (tempType == "void*") {
        std::string withUdt = inferUdtTypeOfExpr(*node.object);
        if (!withUdt.empty() && withUdt.rfind("vb6_type_", 0) == 0) {
            tempType = withUdt;
            withInfo.kind = WithObjKind::Unknown;  // Fix 054: UDT struct → 字段访问
            knownUdtVars_[tempVar] = withUdt;
            knownLocalVars_.insert(tempVar);
        }
    }

    // Fix 092o: 目标表达式已生成完毕 (期间保持外层栈顶), 现在把本帧 withInfo 入栈 —
    // body 内的 .成员 解析与下方的 Menu 判定都依赖它.
    //
    // 第398格: `With <对象>.<外部 COM 类 As New 字段>` —— 字段成员的**接收者读点**。
    // 工程类字段的 As New 已由第392/396格的 lazyAsNew 三元覆盖 (读点自带构造),
    // 外部 COM 字段不在 classNewFieldMap_ 里 ⇒ 这里发的是裸取值:
    //   void* _vb6_with_N = (void*)h->Dic   /* Dic As New Dictionary */
    // 拿到 NULL, 体内每一档属性都落 not found / 424。VB6 的 As New 在**每个读点**
    // 惰性构造, 所以这一站补一次守卫; 建对象表达式仍交 comNewObjectExpr (CLSID/ProgID 三档)。
    // 含 `?` 的读点 = 工程类那条三元, 已经是自己的构造, 不重复补。
    if (withInfo.kind == WithObjKind::COMObject && tempType == "void*"
        && node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& memComNew = static_cast<MemberAccessExpr&>(*node.object);
        const std::string hostComNew = memComNew.object
            ? inferClassTypeOfExpr(*memComNew.object) : std::string();
        const std::string comType = hostComNew.empty() ? std::string()
            : classComNewFieldTarget(hostComNew, memComNew.memberName);
        if (!comType.empty() && lastExpr_.find('?') == std::string::npos) {
            std::string lv = lastExpr_;
            const size_t cmt = lv.find("  /*");
            if (cmt != std::string::npos) lv = lv.substr(0, cmt);
            while (!lv.empty() && (lv.back() == ' ' || lv.back() == '\t')) lv.pop_back();
            if (lv.rfind("(void*)", 0) == 0) lv = lv.substr(7);
            const Symbol* comSymComNew = symTab_.lookupModule(comType);
            if (!comSymComNew) comSymComNew = lookupModuleDotted(comType);
            if (comSymComNew && !lv.empty()) {
                c_.emitLine("if (!" + lv + ") " + lv + " = " + comNewObjectExpr(comSymComNew)
                    + ";  /* 第398格: With 接收者 As New 外部 COM 字段的惰性构造 */");
            }
        }
    }
    withObjectInfoStack_.push_back(withInfo);

    if (!withObjectInfoStack_.empty() && withObjectInfoStack_.back().kind == WithObjKind::FormControl && withObjectInfoStack_.back().ctrlType == FrmControlType::Menu) {  // P20-36
        c_.emitLine("int " + tempVar + " = 0;  /* Menu: no HWND, props use (hmenu,menuId) */");
    } else {
        // Fix 160w: 宿主伪对象 `With UserControl` / `With PropertyPage` —— 裸名在 C 里
        // 没有声明 (C2065, VBFlexGrid.c:1552), 这两档的答复是「当前文档的宿主句柄」。
        // 账 #278 §B115: **那句拼法不再在这里现抄**。原来两枚字面量是手抄的，`.ctl` 那枚恰好
        // 抄对 (vb6_UserControl_hWnd)，`.pag` 那枚抄成 `vb6_PropertyPage_hwnd`(小写 h)。
        // 后果不是编不过 —— RTL 把**两种拼写都声明并定义了** (vb6rtl_com.c:1072/1073 各一行,
        // vb6rtl_userctl.h:181/182 各一条 extern)，实测同一份产物里一个事实两个答复：
        //   With PropertyPage     ->  void* _vb6_with_0 = (void*)vb6_PropertyPage_hwnd
        //   n = PropertyPage.hWnd ->  n = vb6_PropertyPage_hWnd
        // 今天两枚都还是 NULL (§B118: .pag 的宿主全局全仓 0 个写者) ⇒ 差别的现价是 0；
        // 但一旦有人给 hWnd 那枚接上写者，With 块读的还是没人写的那一枚 ⇒ 静默错宿主。
        // 装配本来就有唯一出口 (hostPseudoRtlSymbol 读 kHostPseudoRows 的 obj + rtl 两列，与
        // 裸名/赋值那两条路同一个函数，账 #278 §B120) ⇒ 一张表答两头，第八刀扣着的 .pag 自身
        // 对象名放行才有地方放。
        if (tempType == "void*" && node.object->kind == ASTNodeKind::IdentifierExpr) {
            auto& hid160w = static_cast<IdentifierExpr&>(*node.object);
            const std::string hpObj160w = Symbol::toLower(hid160w.name);
            if (hpObj160w == "usercontrol" || hpObj160w == "propertypage") {
                lastExpr_ = hostPseudoRtlSymbol(hid160w.name, "hwnd");
                // 账 #257 第十九层: 记下"这一帧的 With 对象是宿主伪对象", 体内 `.成员`
                // 才能按内建成员解析 (而不是按 COM 派发命中控件自己的同名公开属性)。
                if (!withObjectInfoStack_.empty()) {
                    withObjectInfoStack_.back().hostPseudoObj = hid160w.name;
                }
            }
        }
        // Fix 038: C2440 修复 — UDT 同类型转换和 UDT/VARIANT → void* 转换
        bool isUdtTempType = (tempType.rfind("vb6_type_", 0) == 0);
        // P3 缺口① (§D 已修复条): `With <Variant 数组本体>` —— VB6 在**成员访问**处给
        // 424 Object required (READINGS P1 表 T8; T5 证明 With 入口本身不报)。C3 的 With
        // 体必然含成员访问, 所以在取 With 引用这一句报错 (位置比 VB6 早一句, 错误号/描述
        // 一致; 空体 With 的差异只在"多报一次", 存量语料里没有空体 With)。
        // 只认**静态可证**的数组本体 (Array/Split/Filter/`Variant()` 符号);
        // 普通 Variant 变量走下面那个运行期判据。
        bool withSubjArrP3 = false;
        if (node.object) {
            bool isArrP3 = false;
            if (isDefinitelyVariantExpr(*node.object, &isArrP3) && isArrP3) withSubjArrP3 = true;
        }
        if (withSubjArrP3) {
            c_.emitLine("vb6_RaiseError(424, vb6_BSTR_FromStr(L\"Object required\"))  /* P3: With <Variant array> = VB6 424 */;");
            c_.emitLine(tempType + " " + tempVar + " = (void*)0  /* With object ref (VB6 424) */;");
        } else if (!viewIface177.empty()) {
            // 视图是一枚**借来的值** ⇒ 临时量就是同型值拷贝: 不取址、不强转、不退旧
            // (退旧那半句与第一百七十二刀站B 一字口径 —— With 没接管所有权)。
            // 从前这一格发的是 `void* _vb6_with_N = (void*)视图` = cl **C2440**（探针实测），
            // 一发把整块 With 打死，体内每一档成员 consequently 全落 COM 兜底。
            c_.emitLine(tempType + " " + tempVar + " = " + lastExpr_ +
                        "  /* With object ref (视图值拷贝) */;");
        } else if (isUdtTempType) {
            // Fix 081j: UDT With块使用指针引用，而非值拷贝
            // VB6中 With uPoints(lIdx) 内 .X = ... 直接修改数组元素
            // C中需要用指针: vb6_type_RECT* _vb6_with = &VB6_SA_AT(...)
            // Fix 160w: 目标是 Function 返回 UDT (With GetAppVersionInfo()) —
            // 返回值是右值, &(fn()) → C2102 非法取址, 且 (void*) 强转 → C2440.
            // 用复合字面量承载拷贝再取址 (VB6 在 With <udtFunc> 的临时副本上读写).
            // §56.38 F2: 「这个 UDT 表达式是**调用返回值**(右值)」—— 裸函数 `Fn()`、
            // `obj.Method()`、以及 VB6 允许不写括号的 `obj.Method` / `Mod.Fn` 都算。
            // 数组元素 `arr(i)` / UDT 字段链仍是左值, 不能进这条 (否则多铸一份拷贝,
            // With 体写不到原槽)。
            bool isFnRet160w = false;
            {
                const ASTNode* obj160w = node.object.get();
                auto memberIsUdtCall = [&](const MemberAccessExpr& m) -> bool {
                    if (!m.object) return false;
                    const std::string cls160w = inferClassTypeOfExpr(*m.object);
                    return !cls160w.empty()
                        && !udtReturnOfClassMember(cls160w, m.memberName).empty();
                };
                if (obj160w && obj160w->kind == ASTNodeKind::IndexOrCallExpr) {
                    auto& ioc160w = static_cast<const IndexOrCallExpr&>(*obj160w);
                    if (ioc160w.callee && ioc160w.callee->kind == ASTNodeKind::IdentifierExpr) {
                        auto& fid160w = static_cast<const IdentifierExpr&>(*ioc160w.callee);
                        Symbol* fn160w = symTab_.lookupModule(fid160w.name);
                        if (!fn160w) fn160w = symTab_.lookup(fid160w.name);
                        isFnRet160w = (fn160w && (fn160w->kind == SymbolKind::Function
                                                  || fn160w->kind == SymbolKind::PropertyGet));
                    } else if (ioc160w.callee
                               && ioc160w.callee->kind == ASTNodeKind::MemberAccessExpr) {
                        isFnRet160w = memberIsUdtCall(
                            static_cast<const MemberAccessExpr&>(*ioc160w.callee));
                    }
                } else if (obj160w && obj160w->kind == ASTNodeKind::MemberAccessExpr) {
                    isFnRet160w = memberIsUdtCall(
                        static_cast<const MemberAccessExpr&>(*obj160w));
                }
            }
            if (isFnRet160w) {
                // Fix 160w Final: `(T){fn()}` 是**位置初始化** (fn() 结果赋给首成员
                // T.dwSignature), 不是整体拷贝 — MSVC 报 C2440 "无法从 vb6_type_X
                // 转换到 int32_t" (Common.c 617/630/643). 改用 pending 临时承载拷贝
                // 再取址 (与 arg_emit Fix 090q/160-H 同款: 声明先于引用落地).
                std::string fnRetTmp160w = "_vb6_withret" + std::to_string(tempCounter_++);
                c_.addPending(tempType + " " + fnRetTmp160w + " = " + lastExpr_ + ";");
                c_.emitLine(tempType + "* " + tempVar + " = &" + fnRetTmp160w + "  /* With obj ref (fn ret copy) */;");
            } else {
                c_.emitLine(tempType + "* " + tempVar + " = &(" + lastExpr_ + ")  /* With object ref (ptr) */;");
            }
        } else if (tempType == "void*") {
            // Fix 160w: 宿主伪结构体全局 (UserControl.Extender / UserControl.Ambient)
            // 在 vb6rtl_userctl.h 是 struct 值; (void*)(struct) → C2440 (VBFlexGrid.c
            // 1521 "无法从 vb6_UserControl_Extender_Type 转换到 void *"). 取地址即可,
            // With 体内 .成员 由 WithMemberExpr 按 COM dispatch 解析.
            if (lastExpr_ == "vb6_UserControl_Extender" || lastExpr_ == "vb6_UserControl_Ambient") {
                c_.emitLine(tempType + " " + tempVar + " = &(" + lastExpr_ + ")  /* With object ref (host struct) */;");
            } else {
            // 检查表达式是否为 UDT 或 VARIANT — 这些类型不能直接 cast 到 void*
            std::string udtCType = inferUdtTypeOfExpr(*node.object);
            if (!udtCType.empty()) {
                // UDT → void*: 取地址获取指针
                c_.emitLine(tempType + " " + tempVar + " = &(" + lastExpr_ + ")  /* With object ref */;");
            } else if (isDefinitelyVariantExpr(*node.object) && inferClassTypeOfExpr(*node.object).empty()) {
                // VARIANT → void*: 用 VariantToObjectVal 提取对象指针
                // Fix 084e: 若表达式实际是类对象 (如 Cookies("name") 返回
                // vb6_cls_cHttpServerCookieAttr* 但被误判为 Variant), 则
                // VariantToObjectVal(对象指针) 触发 C2440, 走下方 (void*) 直转.
                // Fix 090e: 符号表把项目类默认成员属性 (Property Get Cookie()
                // As cHttpServerCookieAttr) 的返回类型误注册为 Variant 时,
                // 生成的 C 表达式是 vb6_cHttpServerCookies_prop_get_Cookie(...)
                // (返回 vb6_cls_cHttpServerCookieAttr*), 并非 vb6_VARIANT 值;
                // 对类指针调 VariantToObjectVal → C2440 (cHttpServerCookies
                // ExpireCookie: With Cookie(Key)). 仅当 C 级确认实参是
                // vb6_VARIANT (cExprIsVariant / 已知 Variant 变量/字段) 时
                // 走 VariantToObjectVal, 否则按对象指针 (void*) 直转.
                bool withIsVariantVal090e = isVariantSlot(lastExpr_, nullptr);  // P1.3: ast 不可得 (文本来自 lastExpr_)
                if (!withIsVariantVal090e) {
                    std::string lower090e = lastExpr_;
                    std::transform(lower090e.begin(), lower090e.end(),
                                   lower090e.begin(), ::tolower);
                    if (knownVariantVars_.count(lower090e)) {
                        withIsVariantVal090e = true;
                    } else if (lower090e.compare(0, 4, "me->") == 0) {
                        std::string mem090e = lower090e.substr(4);
                        if (classVariantMembers_.count(mem090e)) {
                            withIsVariantVal090e = true;
                        }
                    }
                }
                if (withIsVariantVal090e) {
                    // P3 缺口①: 运行期判据 —— 整只 VARIANT 里是 SafeArray ⇒ 424; 其余原样转调
                    // (读形参的既有行为一字不动; 见 vb6_VariantToObjectValChecked)。
                    c_.emitLine(tempType + " " + tempVar + " = vb6_VariantToObjectValChecked(" + lastExpr_ + ")  /* With object ref */;");
                } else {
                    // 账 #255: 上面那两条只管「表达式是 VARIANT **值**」；COM 调用交回的
                    // 是 VARIANT*，(void*) 硬转会把结构体地址当对象用 ⇒ With 体内每一档属性
                    // 都落 `not found`。解封口径与 Set 那一路共用同一个出口。
                    c_.emitLine(tempType + " " + tempVar + " = (" + tempType + ")"
                                + comObjectRefFromCallExpr(lastExpr_) + "  /* With object ref */;");
                }
            } else {
                // Fix 092j: inferClassTypeOfExpr 非空 (按 VB 声明推断出项目类) 但
                // C 级表达式实际是 Variant 值 (COM 链结果) → 不能 (void*) 硬转:
                //   cLang 144: With me->LangInfo.Item("LangList").Item(Idx+1)
                //     → (void*)vb6_VariantFromComResult(vb6_ComCall(...)) C2440
                //       "无法从 vb6_VARIANT 转换为 void *";
                // 仅当 C 级确认是 vb6_VARIANT 时改用 VariantToObjectVal 提取.
                // vbeclipse: 本分支原先只认 cExprIsVariant 的**字符串前缀**, 裸名
                // Variant 局部 (如 ucPerspective.ctl Refresh 的
                // `Dim l_ucFolder As Variant` + `With l_ucFolder`) 一律落 573 直转
                // → C2440 ×8 (ucPerspective.c 1953/1983/2036/2054/2078/2096/2126/2146
                // `void* _vb6_with_N = (void*)l_ucFolder`). isDefinitelyVariantExpr
                // 入口处也可能被 lookupModule 的同名符号误导 (Fix 049b 同款陷阱),
                // 故与上方 090e 同口径: knownVariantVars_ 裸名 + me-> classVariantMembers_。
                bool withIsVariantVal092j = isVariantSlot(lastExpr_, nullptr);  // P1.3: ast 不可得 (文本来自 lastExpr_)
                if (!withIsVariantVal092j) {
                    std::string lower092j = lastExpr_;
                    std::transform(lower092j.begin(), lower092j.end(),
                                   lower092j.begin(), ::tolower);
                    if (knownVariantVars_.count(lower092j)) {
                        withIsVariantVal092j = true;
                    } else if (lower092j.compare(0, 4, "me->") == 0) {
                        std::string mem092j = lower092j.substr(4);
                        if (classVariantMembers_.count(mem092j)) {
                            withIsVariantVal092j = true;
                        }
                    }
                }
                if (withIsVariantVal092j) {
                    // P3 缺口①: 运行期判据 —— 整只 VARIANT 里是 SafeArray ⇒ 424; 其余原样转调
                    // (读形参的既有行为一字不动; 见 vb6_VariantToObjectValChecked)。
                    c_.emitLine(tempType + " " + tempVar + " = vb6_VariantToObjectValChecked(" + lastExpr_ + ")  /* With object ref */;");
                } else {
                    // 账 #255: 同 090e 那一档 —— COM 调用交回的是 VARIANT*，裸转把结构体地址当对象。
                    c_.emitLine(tempType + " " + tempVar + " = (" + tempType + ")"
                                + comObjectRefFromCallExpr(lastExpr_) + "  /* With object ref */;");
                }
            }
            }  /* Fix 160w: 宿主结构体 else 闭合 (tempType == "void*" 分支) */
        } else {
            // 账 #255: `With 集合(1)` (VB 侧类型不是 Variant、也不是项目类, 例：As Collection
            // 的默认成员) 以前一路走这里裸转 —— 而 COM 调用交回的是 VARIANT*，于是 With 体内
            // 每一档属性都落 `vb6_ComSetProp: property "…" not found`，写在虚空里 (Charts 的
            // ClsResizer 实测 14 枚控件 × 4 档全丢)。解封口径与 Set 那一路共用同一个出口。
            c_.emitLine(tempType + " " + tempVar + " = (" + tempType + ")"
                        + comObjectRefFromCallExpr(lastExpr_) + "  /* With object ref */;");
        }
    }

    // §11.282 (第三百刀): `With <静态 Object 槽>` —— 体内每一次晚绑定**读**的接收者
    // 都要先过「已设」闸（Nothing ⇒ 91）。真机 P338 M08：`With nObj: n = .Count` ⇒ n=7 + 91。
    // 闸**不能在 With 入口**发：入口那句不在体内语句的错误快照内，实测目标被写成 0（真机留 7）。
    // 注意：withInfo 在 839 行已**拷贝**入栈，这里必须改栈顶那一帧（改局部副本没用）。
    if (tempType == "void*" && node.object
        && isObjectValueSlot(node.object.get(), std::string())
        && !withObjectInfoStack_.empty()) {
        withObjectInfoStack_.back().objSlotSubject = true;
    }

    withObjectVars_.push_back(tempVar);

    // 账 #305 新账 #471 站D′: 临时量自己也登记进那张名册 —— 体内成员的两位主人
    // (表达式路 P6.4 / 语句路站D) 认的是**名字**, 不登记就问不出「这一格是视图」。
    // 出块必须撤销 (tempVar 的号在下一枚过程里会复用 = 假命中), 与下方
    // listViewSlotVars_ 那一档同款口径。
    bool viewSlotRegistered177 = false;
    if (!viewIface177.empty()) {
        // 账 #305 (R4 收口): 两档各登自己那张名册 —— 体内那两位主人问的就是各自的名字表;
        // 把新式视图登进 legacy 那张会让它们按 `.vtbl`/`.obj` 发码 (cl C2039)。
        viewSlotRegistered177 = viewIvrefR4
            ? knownIvrefVars_.insert(std::make_pair(Symbol::toLower(tempVar), viewIface177)).second
            : knownIfaceVars_.insert(std::make_pair(Symbol::toLower(tempVar), viewIface177)).second;
    }

    // Fix 161f-extlist: With 目标是 ListView 槽 (形参/局部) 时, 把 _vb6_with_N 本身
    // 也登记为 ListView 槽 —— 体 `.ListItems` / `.ColumnHeaders` 生成的 comObjExpr_
    // 就是这个 tempVar, 登记后 listViewHwndExprOf 才能把它解析成 HWND。
    // 弹出时 (下方 pop_back) 必须撤销登记, 否则同名 tempVar 在后续函数复用 → 假命中。
    bool lvSlotRegistered161f = false;
    if (withInfo.ctrlType == FrmControlType::ListView
        && withInfo.kind == WithObjKind::COMObject) {
        std::string tvLower161f = Symbol::toLower(tempVar);
        lvSlotRegistered161f = listViewSlotVars_.insert(tvLower161f).second;
    }

    // 账 #305 §11.115 (第一百三十三刀): With 自己造的那一枚载体, `End With` 要放手。
    //
    // 修前实测 (`tests/b133_with_carrier_scope`, 探针 `.temp/k133/p`):
    //   With New Collection            -> void* _vb6_with_0 = (void*)vb6_NewObject(L"Collection")
    //   With CreateObject("…")       -> void* _vb6_with_1 = (void*)vb6_CreateObject(_own_1)
    // 两句都是**所有权交过来**的形状 (与腿④ §11.114 那三条赋值路同一个口径), 而块尾一句不发:
    // 载体连同体内的元素一起活到进程结束 (读数 A2/B2/C2/Z 全 0)。
    //
    // 闸只认「发码里那句初始化器就是两座工厂之一」—— 不是按 AST 猜:
    //   · `With <借用>` (`gColl` / 字段 / 形参 / `me.X`) 发的是裸取值, 不匹配 ⇒ 不放手;
    //   · `With New <窗体>` 已被上面那站改写成 `vb6_form_hwnd_X()` (全局默认实例), 不匹配;
    //   · UDT / 宿主伪结构体 / VARIANT 那几档 tempType 不是 void*, 本身就被这里挡在外面。
    // 借用型载体若也发这一句, 就是拿别人的引用去退一枚 —— 夹具 C 路就是这条反面证人。
    bool withOwnedCarrier133 = false;
    if (tempType == "void*" && !lastExpr_.empty()) {
        static const char* kOwn133[] = {
            "(void*)vb6_NewObject(", "(void*)vb6_CreateObject(",
            "vb6_NewObject(",       "vb6_CreateObject("
        };
        for (const char* p133 : kOwn133) {
            if (lastExpr_.rfind(p133, 0) == 0) { withOwnedCarrier133 = true; break; }
        }
    }
    // 第一百三十四刀 §11.116: 这一帧往信息栈上也盖一枚印 —— 体内 `Exit Sub/Function/Property`
    // 那几条 goto 口要照着它先放手 (载体是块内局部, goto 一出块就没人再问)。
    if (withOwnedCarrier133 && !withObjectInfoStack_.empty()) {
        withObjectInfoStack_.back().ownsCarrier = true;
    }

    // 第一百四十五刀 §11.126: `With <晚绑定对象>.<属性>` —— 初始化器发的是
    //   void* _vb6_with_N = (void*)vb6_ComGetObjectProp(o, L"Prop")
    // 所有权口径由 RTL 钉住: `vb6_ComGetObjectProp` 取走 `pv->pdispVal` 之后只
    // `vb6_ComVarFree(pv)` —— 那个函数明写「仅释放结构体, 对象引用已转移给调用方」。
    // 也就是说 Invoke 给属性返回值加的那一枚引用**归调用方**, With 临时量就是它的主人;
    // 修前块尾 / Exit / GoTo / 落点四口一句都不发 (引用活到进程结束)。
    //
    // 第一百四十四刀先把账量清楚了 (`tests/b144_late_with_prop`, 探针 `.temp/k144`):
    // 那条读数在 COM 桥里多交两枚 (适配器 `vb6_VariantObject` 叠一层 + 服务端 `tmpRet`
    // 打包后不清), 所以单接这一口读数不变。本刀把桥对平 (§11.126 一/二), 一次读数
    // 恰好交出 1 枚 —— 这一口才有可判红的读数 (夹具 A2/C1/D1/E1 = 1/2/3/4)。
    // 借用型 (`With gColl` / 字段 / 裸变量) 的初始化器不是这个前缀, 天然落在门外。
    bool withComProp145 = false;
    if (tempType == "void*" && lastExpr_.rfind("vb6_ComGetObjectProp(", 0) == 0) {
        withComProp145 = true;
    }
    if (withComProp145 && !withObjectInfoStack_.empty()) {
        withObjectInfoStack_.back().ownsCarrier = true;
    }

    // 第一百三十五刀 §11.117: `With New <工程类>` —— 初始化器发的是 `vb6_cls_X_New()`,
    // 所有权同样交到 With 临时量手上; 它用的是类自己的 `vb6_cls_X_Release` 那一档 (不是
    // vb6_ReleaseObject: 裸工程实例在 Fix 191 那道判据里只清槽)。
    // 认法: tempType 是 `vb6_cls_X*` 且初始化器里含 `vb6_cls_X_New()` —— 同一类名两头对上。
    std::string withClassCarrier135;
    bool withPropGet143 = false;  // 第一百四十三刀 §11.124: 载体来自 `With <对象>.<Property Get>`
    if (tempType.rfind("vb6_cls_", 0) == 0 && tempType.size() > 9 && tempType.back() == '*') {
        const std::string clsBody135 = tempType.substr(8, tempType.size() - 9);
        if (!clsBody135.empty()) {
            // 第一百四十三刀 §11.124: `With <对象>.<Property Get>` —— 属性取回来的是一枚
            // **加了引用**的实例 (VB6 里 `Set x = obj.Prop` 也是这个口径), With 临时量就是
            // 它的主人。认法还是看发码: `(vb6_cls_X*)vb6_<...>_prop_get_<...>(...)`。
            // 对象**字段**那一形发的是裸取值 (`gBox->Bare`), 不带 cast 也没有 `_prop_get_`,
            // 天然落在门外 —— 拿别人的字段去退就是错退 (夹具 B 路是反面证人)。
            const bool isNew135 =
                lastExpr_.find("vb6_cls_" + clsBody135 + "_New()") != std::string::npos
                // 第398格: 借来的载体不许放手。396 把 As New **字段**的右值读点发成
                //   (vb6_cls_X*)(h->F ? h->F : (h->F = (void*)vb6_cls_X_New()))
                // 这一形里同样含 `vb6_cls_X_New()`，旧判据 find() 一命中就当成
                // "With New <工程类> 自己造的载体"，块尾 `vb6_cls_X_Release` 退掉的是
                // **字段主人**那一枚 —— 字段指针留成悬空。夹具 b638 实测：
                // `With h.Inner` 块尾放手后，紧随的 `With .Inner` 读到已释放内存
                // （[N] 应 66，实测 93）。条件式 `?` 就是"借用"的记号：
                // With New 的发码是 `(vb6_cls_X*)(vb6_cls_X_New())`，没有 `?`。
                && lastExpr_.find('?') == std::string::npos;
            const bool isPropGet143 =
                lastExpr_.find("_prop_get_") != std::string::npos &&
                lastExpr_.find('(') != std::string::npos &&
                (lastExpr_.rfind("(vb6_cls_" + clsBody135 + "*)", 0) == 0 ||
                 lastExpr_.rfind("vb6_", 0) == 0);
            if (isNew135 || isPropGet143) {
                withClassCarrier135 = clsBody135;
                withPropGet143 = isPropGet143;
            }
        }
    }
    if (!withClassCarrier135.empty() && !withObjectInfoStack_.empty()) {
        withObjectInfoStack_.back().carrierClass = withClassCarrier135;
    }

    // 第一百三十六刀 §11.118: `With <工程函数>()` —— 被调方的返回槽被腿④ 排除在出口
    // 放手之外 (`currentReturnVar_`), 所以那一枚引用是**交回给调用方**的, With 临时量就是它的主人。
    // 闸三问 (任何一问答否就不发, 退错一枚比漏更坏):
    //  (1) tempType 是 void* (晚绑定那一档);
    //  (2) 被调方是**工程内** Function 且 returnType == Object (Property Get 发的是 `(…)(gBox)`
    //      那一形, 被第 (3) 问的 `()` 尾巴挡在外面 —— 本刀不碰);
    //  (3) 发码就是 `(void*)vb6_<Mod>_<Name>()` 那一形 (没有经 Variant 解封 / COM 派发包装)。
    bool withFnRetCarrier136 = false;
    if (tempType == "void*" && node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& call136 = static_cast<IndexOrCallExpr&>(*node.object);
        if (call136.callee && call136.callee->kind == ASTNodeKind::IdentifierExpr
            && call136.positional.empty() && call136.named.empty()) {
            const std::string& callee136 = static_cast<IdentifierExpr&>(*call136.callee).name;
            auto* sym136 = lookupModuleDotted(callee136);
            if (sym136 && sym136->kind == SymbolKind::Function
                && sym136->type == Vb6Type::Object
                && lastExpr_.rfind("vb6_", 0) == 0
                && lastExpr_.size() > 5
                && lastExpr_.compare(lastExpr_.size() - 2, 2, "()") == 0
                && lastExpr_.find('(') == lastExpr_.size() - 2) {
                withFnRetCarrier136 = true;
            }
        }
    }
    if (withFnRetCarrier136 && !withObjectInfoStack_.empty()) {
        withObjectInfoStack_.back().ownsCarrier = true;
    }

    // 账 #305 §11.119 (第一百三十九刀): 把这一帧的载体登进本过程的活载体名册。
    // 三档都登 (133 的两座工厂 / 136 的工程函数 / 135 的工程类):
    //   * `void*` 两档 —— 落点用 `vb6_ReleaseObject`, `_vb6_ownRel[k]` 留 0;
    //   * 工程类那档 (第一百四十二刀) —— 落点分不出类名, 所以登记时把类自己的
    //     `vb6_cls_X_Release` 地址一并存进 `_vb6_ownRel[k]` (签名恰好是
    //     `unsigned long (void*)`, 不需要薄）。槽号只增不复用, 所以不会串到别的档。
    // 借用型不登记: 槽里留 0, 落点放手时天然跳过。
    int ownerSlot136 = -1;
    const bool anyOwn142 =
        withOwnedCarrier133 || withFnRetCarrier136 || withComProp145
        || !withClassCarrier135.empty();
    if (anyOwn142 && hoistOwnActive_ && hoistOwnNext_ < hoistOwnN_) {
        ownerSlot136 = hoistOwnNext_++;
        c_.emitLine("_vb6_own[" + std::to_string(ownerSlot136) + "] = (void**)&" + tempVar +
                    ";  /* 账 #305 §11.119: 登进活载体名册 */");
        if (!withClassCarrier135.empty()) {
            c_.emitLine("_vb6_ownRel[" + std::to_string(ownerSlot136) + "] = vb6_cls_" +
                        cIdent(withClassCarrier135) +
                        "_Release;  /* §11.119 四.4: 落点按类自己的 Release 放手 */");
        }
        if (!withObjectInfoStack_.empty()) {
            withObjectInfoStack_.back().ownerSlot = ownerSlot136;
        }
    }

    c_.emitLine("{");
    c_.indent();
    emitStmtList(node.body);
    c_.dedent();
    c_.emitLine("}");

    // 账 #305 §11.119 八.3 (第一百四十刀): 块尾补一个 resume 点 —— 但它必须落在**放手之前**。
    //
    // 体内**最后一条**语句报错、handler `Resume Next` 时, "下一条语句"就是块外那一句;
    // 若把补点放在放手之后, 落点会**跳过**块尾这几句 (夹具 b140 修前 `L2-terms=0`)。
    // 补在放手之前、编号接后即天然对上: 体内语句的 `resume_next_point` 正好是下一号,
    // 于是 `Resume Next` 落到这一号 —— 先跑完放手再落到块外那一句。
    // 只有真的发过放手的那几档才需要补 (借用型无清理可跳)。
    if (inProtectedBlock_ &&
        (withOwnedCarrier133 || withFnRetCarrier136 || withComProp145
         || !withClassCarrier135.empty())) {
        int ptTail140 = resumePointCounter_++;
        // 与 cgen_stmt.cpp 同口径: 标签在前, 推进在后 —— 跳进来时不能跳过推进。
        c_.emitLine("vb6_resume_" + std::to_string(ptTail140) +
                    ":;  /* §11.119 八.3: 块尾补点 (Resume Next 从体内末句回来时先跑完放手) */");
        c_.emitLine("vb6_err_resume_point = " + std::to_string(ptTail140) + ";");
        c_.emitLine("vb6_err_resume_next_point = " + std::to_string(ptTail140 + 1) + ";");
        dispatchPoints_.push_back(ptTail140);
    }
    // 块尾放手 (VB6 的 With 临时量活到 End With)。`vb6_ReleaseObject` 自己把槽置空,
    // 所以体内若又把它交给了别人 (Set x = <外层同名槽>) 也不会二次退。
    if (withComProp145) {
        // 第一百四十五刀 §11.126: 与 §11.115 / §11.118 同一句放手, 注释另起一档。
        c_.emitLine("vb6_ReleaseObject((void**)&" + tempVar +
                    ");  /* 账 #305 §11.126: With <晚绑定对象>.<属性> 交回的载体, 块尾放手 */");
    } else if (withOwnedCarrier133) {
        c_.emitLine("vb6_ReleaseObject((void**)&" + tempVar +
                    ");  /* 账 #305 §11.115: With 自己造的那一枚载体, 块尾放手 */");
    } else if (withFnRetCarrier136) {
        // 两档的放手一句相同, 注释分开写 —— 已登记行的字节不为本刀多动一行 (§11.117 四 的口径)。
        c_.emitLine("vb6_ReleaseObject((void**)&" + tempVar +
                    ");  /* 账 #305 §11.118: 工程函数交回的那一枚载体, 块尾放手 */");
    } else if (!withClassCarrier135.empty()) {
        if (withPropGet143) {
            // 第一百四十三刀 §11.124: 属性取回来那枚 —— 注释另起一档, 已登记行的字节不动。
            c_.emitLine("if (" + tempVar + ") vb6_cls_" + cIdent(withClassCarrier135) + "_Release(" +
                        tempVar +
                        ");  /* 账 #305 §11.124: With <对象>.<Property Get> 交回的载体, 块尾放手 */");
        } else {
            c_.emitLine("if (" + tempVar + ") vb6_cls_" + cIdent(withClassCarrier135) + "_Release(" +
                        tempVar +
                        ");  /* 账 #305 §11.117: With New <工程类> 的载体, 块尾放手 */");
        }
    }
    // §11.119: 块尾这一发之后把名册槽位清 0 —— 否则这个栈槽被后续块复用时, 落点会拿一个
    // 悬空地址去 Release (双向都没了)。
    if (ownerSlot136 >= 0) {
        c_.emitLine("_vb6_own[" + std::to_string(ownerSlot136) + "] = 0;  /* §11.119: 出块注销 */");
    }

    withObjectVars_.pop_back();
    withObjectInfoStack_.pop_back();
    if (lvSlotRegistered161f) listViewSlotVars_.erase(Symbol::toLower(tempVar));
    if (viewSlotRegistered177) {
        if (viewIvrefR4) knownIvrefVars_.erase(Symbol::toLower(tempVar));
        else knownIfaceVars_.erase(Symbol::toLower(tempVar));  // 站D′
    }
}


} // namespace vb6c3
