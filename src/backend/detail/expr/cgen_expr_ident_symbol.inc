// cgen_expr_ident_symbol.inc - visit(IdentifierExpr&) 函数体片段：符号解析（参数/局部变量/窗体属性/枚举/COM全局/变量常量）
// 由 src/backend/expr/cgen_expr_ident.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 234~420 行，逐行未改。

    // 账 #305 第四百八刀 (簇D2-Line/PaintPicture): UserControl 自身代码里的**裸画布动词**
    // (`Line (x1,y1)-(x2,y2)` / `PaintPicture pic, x, y ...` —— McListBox.ctl:2893/3012/3378,
    // McImageList.ctl:539/557)。VB6 里这等于 `Me.Line` 画在控件自窗上。Form 那一侧由
    // cgen_expr_member_form_builtin.inc 的 `selfFormObj373 && isFormModule_` 块 (打 COM 标记,
    // 再由 withm 绘图段折成 vb6_Form_Line / com_bind 折成 vb6_FormPaintPictureAt) 接住; 但 **UC 是
    // isDesignerModule_**, 那道闸把画布动词挡在外面 → 裸 `Line(...)` 掉到本函数末尾"裸标识符"兜底,
    // 发成 C 里不存在的 `Line(args)` → LNK2019 (_Line/_PaintPicture)。
    // 这里给**设计器模块的裸画布动词**补同一枚标记, 接收者 = `vb6_UserControl_hWnd`
    // (UC 自身窗口 HWND, 该模块的 .c 里已是现成全局, 见 McListBox.c:667/1112/1558), 交给
    // 下面 (1) withm 绘图段 (line/pset/circle/point/cls) 与 (2) com_bind 的 PaintPicture 臂
    // 用**既有、已测**的 12 参 / argc-argv 展开去发, 不另立一份形状。
    // 只认画布动词, 且排除局部变量与工程内同名过程/属性 (那是用户的, 不能劫持)。
    if (isDesignerModule_ && asCallCallee_ && !foundSym
        && !knownLocalVars_.count(lower) && !knownFormControls_.count(lower)) {
        const bool ucCanvasVerb258 =
            lower == "line" || lower == "pset" || lower == "circle"
            || lower == "point" || lower == "paintpicture";
        // 注: cls 不在此列 —— UC 的裸 Cls 由 host-pseudo 路径接走 (ident_builtin:327
        // hostPseudoMethodRtlName → vb6_UserControl_Cls())，无需 COM 标记。
        if (ucCanvasVerb258) {
            comObjExpr_ = "vb6_UserControl_hWnd";
            comMemberName_ = node.name;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            lastExpr_ = comObjExpr_;
            return;
        }
    }

    // Fix 056: Form 内置属性隐式访问 (WindowState/ScaleWidth/ScaleHeight)
    // VB6: 在 Form 模块内, 裸属性名等同于 Me.属性名
    if (isFormModule_ && !knownFormName_.empty()) {
        std::string formHwnd;
        auto itOrig = knownFormControlOriginalNames_.find(knownFormName_);
        if (itOrig != knownFormControlOriginalNames_.end()) {
            formHwnd = "vb6_hwnd_" + cIdent(itOrig->second);
        } else {
            formHwnd = "vb6_hwnd_" + moduleName_;
        }
        std::string readFn = getControlPropReadFn(FrmControlType::Form, node.name);
        // 账 #68: VB6 里裸 `Left(s, n)` 是**内置函数**（窗体的 Left 属性必须写 Me.Left）。
        // 这条分支对"与窗体属性同名的裸标识符"一律按属性读，而 Left 恰好两头都占 ⇒
        // `Left(x, 1)` 发成 vb6_GetControlLeft(hwnd) 再被调用方拼上实参：编得过、运行期
        // 读的是窗体坐标（C29-1b 那轮还踩成 0xC0000005）。**函数调用上下文里让内置函数赢**：
        // 符号表把 VB6 内置函数登记成 isBuiltin 的 Function（实测 Left ⇒ kind=Function
        // builtin=1），所以这是一条"问表"的规则，不是硬编码名单。值上下文（`x = Left`）
        // 照旧是窗体属性。
        bool builtinCallWins68 = false;
        if (asCallCallee_ && !readFn.empty()) {
            Symbol* bs68 = symTab_.lookup(node.name);
            if (!bs68) bs68 = symTab_.lookupModule(node.name);
            builtinCallWins68 = (bs68 && bs68->isBuiltin
                                 && bs68->kind == SymbolKind::Function)
                                 // b989: statement builtins without a semantic Function symbol
                                 // (Width: `Call Width(1, 80)` in a Form) win here too.
                              || (builtinFuncs.count(lower) != 0);
        }
        if (!readFn.empty() && !builtinCallWins68) {
            lastExpr_ = readFn + "(" + formHwnd + ")";
            return;
        }
        // 账 #305 第三百三十刀: MDIForm 的裸 ActiveForm (GUISample frmMain
        // `ActiveForm Is Nothing` / `TypeName(ActiveForm)` / `ActiveForm.rtfText.SelRTF`,
        // 隐式 Me.ActiveForm = MDI 活动子窗体)。Form 伪属性表里没有 activeform ——
        // 它是 MDIForm 的对象型内建属性, 不能发 vb6_GetControlXxx。与 form_builtin
        // 的 Me 分支同格发 COM 成员读 (vb6_ComGetObjectProp), 链式成员 (.rtfText.SelRTF)
        // 由 generic_access 的接收者白名单 (vb6_ComGetObjectProp( 前缀) 续链;
        // `Is Nothing` 的 == NULL 比较与 Me.ActiveForm 那条已验证路一致。
        // MDIForm 身份闸 (currentFormIsMDI_) + 局部变量遮蔽闸。
        if (readFn.empty() && currentFormIsMDI_ && lower == "activeform"
            && !knownLocalVars_.count(lower)) {
            lastExpr_ = "vb6_ComGetObjectProp(" + formHwnd + ", L\"ActiveForm\")";
            return;
        }
        // 裸 Icon / MouseIcon 读（隐式 Me.Icon）：对象型窗体属性，读表无标量表项，
        // 与 Me.Icon 的 COM 成员读同一出口（写侧见 cgen_assign_prop_write 同名分支）。
        if (readFn.empty() && (lower == "icon" || lower == "mouseicon")
            && !knownLocalVars_.count(lower)) {
            lastExpr_ = "vb6_ComGetObjectProp(" + formHwnd + ", L\"" + node.name + "\")";
            return;
        }
    }

    // 账 #305 第379刀: 类模块/UserControl/Form 里裸 `ActiveControl` —— VB6 隐式
    // `Me.ActiveControl` = 当前持焦点的子控件。与上方 MDIForm 裸 ActiveForm 同一族
    // "隐式自属性"，但它既不是声明变量 (foundSym 空)、也不走 UserControl.<成员> 那条
    // hostPseudo (裸名没有对象限定)，此前落到未声明标识符兜底发全裸 `ActiveControl`
    // → C2065 (CheckBoxCombo demo `If Not cmbComboCheckBox Is ActiveControl Then` ×3)。
    // 折叠到既有焦点控件访问器 vb6_Screen_ActiveControl() (返回 void* = HWND)，与限定
    // 成员档 cgen_expr_member_form_builtin "activecontrol" 同一权威来源；此处留指针型
    // (HWND) 而非 int 转型版，因为该形在 `Is`→`==` 里与控件句柄作指针比较。仅当未声明
    // 且非局部变量遮蔽时折叠，避免误伤同名局部/参数。
    if (!foundSym && (isClassModule_ || isFormModule_) && lower == "activecontrol"
        && !knownLocalVars_.count(lower)) {
        lastExpr_ = "vb6_Screen_ActiveControl()";
        return;
    }

    // Fix <vbeclipse> rev27: `Dim X As New <窗体名>` 的自动实例化守卫由
    // cgen_localdecl.cpp 在**声明处**发出 (VB6 语义 = 声明即构造)。这里**不要**再发 ——
    // 窗体变量在符号表里是普通 Variable, 引用多走 MemberAccess 路径, 在此发守卫
    // 既不可靠 (实测一条都没落到生成 C 里) 又会在纯标识符引用时重复发。
    // 兜底: 声明处那条要求 `storageClass.empty()` (静态局部不实例化), 若变量来自
    // Static/Const 等其他声明形态则此处不处理, 保持改动前行为。

    // Fix 086: 跨模块窗体默认实例引用 (cLogs 里 Unload FLogs / FLogs.Show).
    // 窗体名作为值 → 该窗体HWND访问器 vb6_form_hwnd_<Form>().
    // 成员访问 (.Visible/.Show) 由 MemberAccessExpr 的窗体模块分支处理.
    if (knownFormModuleNames_.count(lower) && lower != knownFormName_) {
        lastExpr_ = "vb6_form_hwnd_" + cIdent(node.name) + "()  /* form default instance */";
        return;
    }

    // b988: bare VBA.Calendar property read (the manual's `Calendar = vbCalHijri`
    // form). A user local/module variable named Calendar still wins via foundSym.
    if (foundSym && foundSym->isBuiltin && foundSym->kind == SymbolKind::Variable
        && lower == "calendar" && !knownLocalVars_.count(lower)) {
        lastExpr_ = "vb6_VBA_Calendar";
        return;
    }

    // 枚举成员引用
    if (foundSym && foundSym->kind == SymbolKind::EnumMember) {
        if (foundSym->hasConstValue) {
            lastExpr_ = intConstLiteral(foundSym->constIntValue);
        } else {
            lastExpr_ = cName;
        }
        return;
    }

    // P24-04: ComGlobalNs — VB_GlobalNameSpace promoted函数 (如VBMAN)
    // 当VBMAN作为独立标识符出现时 (不在MemberAccessExpr.object位置),
    // 生成sGlobal单例创建 + promoted方法调用
    if (foundSym && foundSym->kind == SymbolKind::ComGlobalNs) {
        std::string progIdWide = "L\"" + foundSym->comProgId + "\"";
        std::string methodName = foundSym->comGlobalNsMethodName;
        lastExpr_ = "vb6_ComCallObject(vb6_CreateObject(" + progIdWide + "), L\"" + methodName + "\", NULL, 0)";
        return;
    }

    // typelib appobject 全局单例 (Codejock *GlobalSettings 家族): 裸类名作值
    // (`Set x = CommandBarsGlobalSettings`) → 进程级单例访问器。成员访问不走
    // 这里 (由 form_builtin 的成员分支先行接管)。
    if (foundSym && foundSym->kind == SymbolKind::ComClass && foundSym->comIsAppObject
        && !knownObjectVars_.count(lower) && !knownTypedComVars_.count(lower)) {
        lastExpr_ = std::string("vb6_ComGlobalInstance(L\"") + foundSym->comProgId + "\")";
        return;
    }

    // 用户变量/常量 (非参数、非函数)
    if (foundSym && (foundSym->kind == SymbolKind::Variable
                  || foundSym->kind == SymbolKind::Constant)) {
        // 账 §56.52 补漏 (第377格): 跨模块 Public 变量/常量发的是**裸名**, 它的声明
        // 只在本模块 .h 里 include 了定义方 .h 时才可见。原先只有过程引用经 cProcName
        // 登记外部模块, 变量引用一个都不登记 ⇒ include 瘦身按 usedExternalModules_
        // 裁时把定义方头裁掉, 裸名立刻 C2065 (VBMAN: cHttpServer.cls 的
        // `ToolsUtf8.Decode(...)`, Tools.h 被裁, 200 条 C2065)。
        // 这里在**发码那一刻**登记归属模块, 与 cProcName 同一口径。
        if (foundSym->isExternal && !foundSym->sourceModule.empty()) {
            noteExternalModule(foundSym->sourceModule);
        }
        // Fix 017: 数值常量 (内置 vbMethod=2/vbDirectory=16, 或用户 Public Const,
        // 或跨模块注入的 EnumMember-as-Constant) 直接输出数值, 避免发出裸标识符
        // (C 代码中无对应 #define → C2065).
        // Fix 081d: 仅对整型/浮点/布尔常量内联数值; 字符串常量(hasConstValue=true
        // 但 constType==String) 必须走正常标识符路径, 引用 #define 宏名, 否则
        // constIntValue==0 被错误输出为 "0".
        // Fix 161f: 未写 As Type 的 Const 在符号表里 constType=Variant (且实测
        // hasConstValue=0), 走不到下面的 constType 分支; 但它的值已在
        // visit(ConstDecl) 折叠成功 (C 侧 emit 成 `#define NAME (4127)`), 登记在
        // moduleIntConstValues_. 若发裸宏名, 下游按符号表判型会得到 Variant →
        // 实参被包成 vb6_VariantToLong(LVM_GETHEADER) → C2440 "无法从 int 转换为
        // vb6_VARIANT" (extlist MListView SendMessage 实测)。故**先查这张表**,
        // 按已折叠整数值内联, 与 `As Long` Const 同口径。字符串 Const 不会进这张
        // 表 (tryEvalConstInt 对字符串失败), 故无 081d 误伤。
        {
            auto itCV161f = moduleIntConstValues_.find(lower);
            if (itCV161f != moduleIntConstValues_.end()) {
                lastExpr_ = intConstLiteral(itCV161f->second);
                return;
            }
        }
        if (foundSym->kind == SymbolKind::Constant && foundSym->hasConstValue) {
            if (foundSym->constType == Vb6Type::Long || foundSym->constType == Vb6Type::Integer
                || foundSym->constType == Vb6Type::Boolean || foundSym->constType == Vb6Type::Byte
                || foundSym->constType == Vb6Type::Error) {
                lastExpr_ = intConstLiteral(foundSym->constIntValue);
                return;
            } else if (foundSym->constType == Vb6Type::Single || foundSym->constType == Vb6Type::Double) {
                lastExpr_ = std::to_string(foundSym->constFloatValue);
                return;
            }
            // 字符串常量和其他类型: 不内联, 让代码继续走标识符路径引用 #define 宏
        }
        // 跨模块标准模块 Public 变量/字符串常量: 定义方头文件里是裸名 (e.g. Module1.h
        // `extern int16_t AA;`), C 标识符大小写敏感。VB6 源码常以任意大小写引用
        // (`If aa = True`), 旧路径落到末尾 cIdent(node.name) 发小写 `aa` → C2065。
        // 这里按符号声明名规范化大小写; 仅放行标准模块 — 类成员由后续 110u 拦截。
        if (foundSym->isExternal && !foundSym->sourceModule.empty()) {
            Symbol* srcModSymCanon = symTab_.lookupModule(foundSym->sourceModule);
            if (!(srcModSymCanon && srcModSymCanon->kind == SymbolKind::Class)) {
            // Keep flowing through the normal variable path so As New guards and
            // class-member handling still run; only canonicalize the C identifier.
            cName = cIdent(foundSym->name);
            }
        }
        // P11.7: 如果是内置Object类型变量(=窗体控件), 优先走默认属性读取
        if (foundSym->isBuiltin && foundSym->type == Vb6Type::Object) {
            // P17.1: With块内抑制默认属性解析, 返回HWND引用
            // 账 #258 (§B87): 拼法问唯一出口 ctrlObjectRefExpr —— 原先这里手拼
            // "vb6_hwnd_" + 名，对 WithEvents 控件变量 (C 侧是持有 HWND 的变量本身) 与
            // ListView 槽变量 / ImageList (vb6_com_<名>) 那几档会发出 C 里不存在的名字；
            // Set 的右值现在也走这道闸，那一形的暴露面就是这几档。
            // 账 #256: 「折不折、折成哪一枚默认属性、折出来是什么型」与晚绑定实参的打包档
            // 共用同一条出口 ctrlDefaultPropOf —— 发码与装箱不再各抄一遍判定（改前两处
            // 各写一份，打包那份只听 inferExprType ⇒ 对控件名答 Object ⇒ BSTR 被按
            // IDispatch 装箱）。发出来的 C 与改前逐字相同。
            CtrlDefaultProp fold256 = ctrlDefaultPropOf(lower);
            if (!suppressDefaultProp_ && fold256.folds) {
                if (fold256.isWithEvents) {
                    auto itOrig = knownWithEventsCtrlOrigNames_.find(lower);
                    std::string weVarName = (itOrig != knownWithEventsCtrlOrigNames_.end()) ? itOrig->second : cName;
                    lastExpr_ = fold256.readFn + "(" + weVarName + ")  /* WithEvents ctrl default prop: ." + std::string(fold256.prop) + " */";
                } else {
                    // 读数发码收在 ctrlDefaultReadExpr（控件数组元素那一档共用同一出口）。
                    lastExpr_ = ctrlDefaultReadExpr(lower, makeCtrlHwndArg(lower, fold256.ctrlType));
                }
                return;
            }
            // 对象位（With 块 / 实参抑制）与「没有可折默认属性的设计期控件」共用这一条出口：
            // VB6 在后一种情形交的是**控件对象本身**；此前落到 Variable 分支发原名，生成 C
            // 里就是裸 `ListView1`（vbman-demo Csv\csv1 的 `ShowTo ListView1` ⇒ C2065）。
            // 只认真控件名，App 之类内建 Object 不在此列。ctrlObjectRefExpr 的调用点计数
            // 被哨兵钉为本文件恰好 1 次，故两形合成一处。
            if (suppressDefaultProp_
                || ((knownFormControls_.count(lower) || knownWithEventsCtrlVars_.count(lower))
                    && !knownControlArrays_.count(lower))) {
                lastExpr_ = ctrlObjectRefExpr(lower, cName);
                return;
            }
        }        // 类模块变量通过me->访问
        // Fix 010o: 但如果该名称是局部变量(Dim/For循环变量)或外部模块变量, 不加me->前缀
        if (isClassModule_ && currentProc_ && foundSym->kind == SymbolKind::Variable
            && !knownLocalVars_.count(lower)
            && !foundSym->isExternal) {
            Symbol* paramSym = symTab_.lookupLocal(node.name);
            if (!paramSym || paramSym->kind != SymbolKind::Parameter) {
                lastExpr_ = "me->" + cName;
                // P14.3.1: Dim As New自动实例化 (类模块成员)
                auto itNewM = knownNewVars_.find(lower);
                if (itNewM != knownNewVars_.end()) {
                    {
                std::string newExpr;
                auto itCom = knownTypedComVars_.find(lower);
                // C30-10 第三十刀: 外部 ProgID 档（未解析的 `Dim x As New VBScript.RegExp`）——
                // 它没有 vb6_cls_ 工厂，也没有 typelib 符号，只能按 ProgID 建（这就是 VB6 的 New <ProgID>）。
                auto itPid30 = knownNewProgIdVars_.find(lower);
                if (itPid30 != knownNewProgIdVars_.end()) {
                    newExpr = "(void*)vb6_NewObject(L\"" + itPid30->second + "\")";
                } else if (itCom != knownTypedComVars_.end()) {
                    // C30-9: 三档分流（工程类实现 > coclass CLSID > ProgID），见 comNewObjectExpr。
                    newExpr = comNewObjectExpr(itCom->second);
                } else {
                    newExpr = "vb6_cls_" + itNewM->second + "_New()";
                }
                c_.emitLine("if (!me->" + cName + ") me->" + cName + " = " + newExpr + ";  /* Dim As New auto-instantiate */");
            }
                }
                return;
            }
        }
        // P14.3.1: Dim As New自动实例化守卫
        // (注: `Dim X As New <窗体>` 的守卫在本文件更前面统一发出 —— 那些局部变量
        //  是普通 Variable, 会先被下面的 Variable 分支 return 掉。)
        auto itNew = knownNewVars_.find(lower);
        if (itNew != knownNewVars_.end()) {
            {
            std::string newExpr;
            auto itCom = knownTypedComVars_.find(lower);
            // C30-10 第三十刀: 外部 ProgID 档（未解析的 `Dim x As New VBScript.RegExp`）——
            // 它没有 vb6_cls_ 工厂，也没有 typelib 符号，只能按 ProgID 建（这就是 VB6 的 New <ProgID>）。
            auto itPid30 = knownNewProgIdVars_.find(lower);
            if (itPid30 != knownNewProgIdVars_.end()) {
                newExpr = "(void*)vb6_NewObject(L\"" + itPid30->second + "\")";
            } else if (itCom != knownTypedComVars_.end()) {
                // C30-9: 三档分流（工程类实现 > coclass CLSID > ProgID），见 comNewObjectExpr。
                newExpr = comNewObjectExpr(itCom->second);
                // Fix 090v-com: 类型化COM接口指针 (vb6_ComIface_X*) 转型:
                // 旧写法把尾部 * 剥掉再转 ⇒ `(vb6_ComIface__Connection)(void*)…` 把**指针
                // 硬转成结构体值**，MSVC C2440。实测 (C30-9 探针 loginprobe)：模块级
                // `Public conn As New ADODB.Connection` 在本模块内被使用时 3 处全报
                // (Module1.c 15/19/47)。C 里 void* → T* 本就是隐式转换（同文件局部变量
                // `rs` 一直这么发），故指针档不转型；非指针的按值档保留原行为。
                if (knownTypedComVarCType_.count(lower)) {
                    const std::string& _t = knownTypedComVarCType_[lower];
                    if (!_t.empty() && _t.back() != '*' && _t.find("vb6_ComIface_") != std::string::npos)
                        newExpr = "(" + _t + ")" + newExpr;
                }
            } else {
                newExpr = "vb6_cls_" + itNew->second + "_New()";
            }
            // Fix 086: Variant局部变量持有对象时, 守卫用 VariantToObjectVal 判空,
            // 赋值用 _Generic vb6_VariantFromValue 包装 (避免 !VARIANT 与 C2440)
            if (knownVariantVars_.count(lower)) {
                c_.emitLine("if (vb6_VariantToObjectVal(" + cName + ") == NULL) " + cName
                            + " = vb6_VariantFromValue(" + newExpr + ");  /* Dim As New auto-instantiate (Variant) */");
            } else {
                c_.emitLine("if (!" + cName + ") " + cName + " = " + newExpr + ";  /* Dim As New auto-instantiate */");
            }
        }
        }
        lastExpr_ = cName;
        return;
    }

    // M22-Issue5: foundSym为null但可能是cgen过程级跟踪的Dim As New变量
    // 符号表在语义分析后current_指向模块scope, 过程级局部变量查找失败
    // 此时knownNewVars_/knownClassVars_仍然有效(cgen过程中维护)
    if (!foundSym) {
        auto itNew = knownNewVars_.find(lower);
        if (itNew != knownNewVars_.end()) {
            // 第377格: foundSym 为空但它是跨模块 `Public ... As New` 变量 ——
            // 发的是裸名, 定义方的 .h 必须进本 TU。登记归属模块给 include 瘦身。
            {
                auto itOwn = moduleNewVarOwners_.find(lower);
                if (itOwn != moduleNewVarOwners_.end()) noteExternalModule(itOwn->second);
            }
            {
            std::string newExpr;
            auto itCom = knownTypedComVars_.find(lower);
            // C30-10 第三十刀: 外部 ProgID 档（未解析的 `Dim x As New VBScript.RegExp`）——
            // 它没有 vb6_cls_ 工厂，也没有 typelib 符号，只能按 ProgID 建（这就是 VB6 的 New <ProgID>）。
            auto itPid30 = knownNewProgIdVars_.find(lower);
            if (itPid30 != knownNewProgIdVars_.end()) {
                newExpr = "(void*)vb6_NewObject(L\"" + itPid30->second + "\")";
            } else if (itCom != knownTypedComVars_.end()) {
                // C30-9: 三档分流（工程类实现 > coclass CLSID > ProgID），见 comNewObjectExpr。
                newExpr = comNewObjectExpr(itCom->second);
                // Fix 090v-com: 类型化COM接口指针 (vb6_ComIface_X*) 转型:
                // 旧写法把尾部 * 剥掉再转 ⇒ `(vb6_ComIface__Connection)(void*)…` 把**指针
                // 硬转成结构体值**，MSVC C2440。实测 (C30-9 探针 loginprobe)：模块级
                // `Public conn As New ADODB.Connection` 在本模块内被使用时 3 处全报
                // (Module1.c 15/19/47)。C 里 void* → T* 本就是隐式转换（同文件局部变量
                // `rs` 一直这么发），故指针档不转型；非指针的按值档保留原行为。
                if (knownTypedComVarCType_.count(lower)) {
                    const std::string& _t = knownTypedComVarCType_[lower];
                    if (!_t.empty() && _t.back() != '*' && _t.find("vb6_ComIface_") != std::string::npos)
                        newExpr = "(" + _t + ")" + newExpr;
                }
            } else {
                newExpr = "vb6_cls_" + itNew->second + "_New()";
            }
            // Fix 086: Variant局部变量持有对象时, 守卫用 VariantToObjectVal 判空,
            // 赋值用 _Generic vb6_VariantFromValue 包装 (避免 !VARIANT 与 C2440)
            if (knownVariantVars_.count(lower)) {
                c_.emitLine("if (vb6_VariantToObjectVal(" + cName + ") == NULL) " + cName
                            + " = vb6_VariantFromValue(" + newExpr + ");  /* Dim As New auto-instantiate (Variant) */");
            } else {
                c_.emitLine("if (!" + cName + ") " + cName + " = " + newExpr + ";  /* Dim As New auto-instantiate */");
            }
        }
            lastExpr_ = cName;
            return;
        }
        if (knownClassVars_.find(lower) != knownClassVars_.end()) {
            lastExpr_ = cName;
            return;
        }
    }
