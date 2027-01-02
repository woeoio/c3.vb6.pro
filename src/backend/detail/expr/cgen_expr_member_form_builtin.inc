// cgen_expr_member_form_builtin.inc - 函数体片段：Form 的 Me.member 与 IdentifierExpr 首段（App / 窗体默认实例 / 系统对象 / 控件属性）
// 由 src/backend/expr/cgen_expr_member.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 132~362 行，逐行未改。

    // ============================================================
    // P20-44: OLE 拖放的 **DataObject 形参**成员 —— `Data.GetText` / `Data.Files`。
    // 处理器形参在 C 里是 `void** Data` (声明类型 DataObject), **不能掉 COM 派发**
    // (本机 hwnd 不是 IDispatch)。DataObject 指针 = *Data, 所以 RTL 调用首参是
    // `(void*)(*Data)`。
    // ============================================================
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& objIdDD = static_cast<IdentifierExpr&>(*node.object);
        std::string objLowerDD = Symbol::toLower(objIdDD.name);
        auto* symDD = symTab_.lookup(objLowerDD);
        if (symDD && !symDD->variableTypeName.empty()
            && Symbol::toLower(symDD->variableTypeName) == "dataobject") {
            std::string memDD = Symbol::toLower(node.memberName);
            std::string ddArg = "(void*)(*" + objIdDD.name + ")";
            if (memDD == "gettext")      { lastExpr_ = "vb6_oleDD_GetText(" + ddArg + ")"; return; }
            if (memDD == "getfilecount") { lastExpr_ = "vb6_oleDD_GetFileCount(" + ddArg + ")"; return; }
            // Files: 返回文件清单的"伪集合"。Count 走上面那条不行 (Files 本身不是
            // DataObject), 所以单独认 `Data.Files.Count` / `Data.Files(i)`。
            if (memDD == "files") {
                // 记一个 marker: 让外层 .Count / (i) 能接着处理
                lastExpr_ = "vb6_oleDD_GetFileCount(" + ddArg + ")  /* DataObject.Files.Count */";
                return;
            }
        }
    }

    // ============================================================
    // 本窗体限定控件的方法/成员：`Me.Combo1.AddItem` / `Me.txtXM.SetFocus` /
    // `Me.Toolbar1.Buttons(1).Enabled = ...`。外层 node.object 是 MemberAccess(Me|<本窗体名>, 控件)；
    // 若不在前面 P7.6d 的属性读表里（方法或未登记成员），必须把接收者还原成设计期控件名
    // 交标记，让下游 IndexOrCall/语句码头/集合识别器发原生控件调用。否则内层落入
    // "未知 Form 成员 → COM dispatch"，生成 vb6_ComGetObjectProp(窗体 HWND, "Combo1")，
    // 运行期宿主窗体不暴露子控件 ⇒ 438（EPMsystem frmLogin Form_Load 实测）。
    if (isFormModule_ && node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& qCtrlObj = static_cast<MemberAccessExpr&>(*node.object);
        if (qCtrlObj.object && qCtrlObj.object->kind != ASTNodeKind::IndexOrCallExpr) {
            bool qBaseThisForm = (qCtrlObj.object->kind == ASTNodeKind::MeExpr);
            if (qCtrlObj.object->kind == ASTNodeKind::IdentifierExpr) {
                std::string qBaseLower = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*qCtrlObj.object).name);
                qBaseThisForm = (qBaseLower == "me" || qBaseLower == "usercontrol"
                    || qBaseLower == Symbol::toLower(moduleName_)
                    || (!knownFormName_.empty() && qBaseLower == Symbol::toLower(knownFormName_)));
            }
            if (qBaseThisForm) {
                std::string qCtrlLower = Symbol::toLower(qCtrlObj.memberName);
                auto itQCtrl = knownFormControls_.find(qCtrlLower);
                if (itQCtrl != knownFormControls_.end()
                    && !knownControlArrays_.count(qCtrlLower)) {
                    // 控件属性读优先（与裸控件、P7.6d 同一张表）。
                    std::string qCtrlRead = getControlPropReadFn(itQCtrl->second, node.memberName);
                    if (!qCtrlRead.empty()) {
                        lastExpr_ = qCtrlRead + "("
                                  + makeCtrlHwndArg(qCtrlLower, itQCtrl->second)
                                  + ")  /* qualified ctrl prop read */";
                        return;
                    }
                    // 方法 / 集合成员：交原生控件标记。哪些消费侧按 knownFormControls_
                    // 查裸小写名（ListBox/ComboBox 方法、CommonDialog/Winsock/RichTextBox/
                    // WebBrowser/Adodc/DataGrid/MshFlexGrid 专用码头发码），哪些走
                    // vb6_hwnd_X 表达式（集合识别器 / formCtrlSlot），与裸控件分支保持同口径。
                    FrmControlType qCtrlType = itQCtrl->second;
                    bool qBareNameMarker = false;
                    switch (qCtrlType) {
                    case FrmControlType::ListBox:
                    case FrmControlType::ComboBox:
                    case FrmControlType::WebBrowser:
                    case FrmControlType::Adodc:
                    case FrmControlType::DataGrid:
                    case FrmControlType::MshFlexGrid:
                    case FrmControlType::CommonDialog:
                    case FrmControlType::Winsock:
                    case FrmControlType::RichTextBox:
                        qBareNameMarker = true;
                        break;
                    default:
                        break;
                    }
                    std::string qMemLower = Symbol::toLower(node.memberName);
                    std::string qMarkerExpr = qBareNameMarker
                        ? qCtrlLower
                        : makeCtrlHwndArg(qCtrlLower, qCtrlType);
                    comObjExpr_ = qMarkerExpr;
                    comMemberName_ = qBareNameMarker ? qMemLower : node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = qMarkerExpr;
                    return;
                }
            }
        }
    }

    // Fix 023e: Form-module Me.member access — handle Form-specific properties
    // (Height/Width/hwnd/Left/Top/Caption/Visible/Enabled/...) via vb6_GetControlXxx
    // helpers and route unknown members (ScaleHeight/ScaleWidth/Move/Refresh/Show/Cls/...)
    // through COM dispatch on the form HWND (treated as void* IDispatch*).
    // 背景: MeExpr 在 isFormModule_ 时被 visit(MeExpr) 解析为 vb6_hwnd_<FormName>,
    // 这是一个 void* 窗口句柄. Me.Height / Me.ScaleWidth / Me.Move(...) 等成员访问在
    // 下方 IdentifierExpr 分支中无法匹配 (因为 node.object->kind == MeExpr 而非
    // IdentifierExpr), 一直漏到 fallback 处直接 emit "vb6_hwnd_<FormName>.Member"
    // 形成 C2224 (void* 上的 .member 访问). 此处统一处理:
    //   1. 已知 Form 控件属性 (Height/Width/hwnd/Caption/Visible/Enabled/Font*/...)
    //      走 getControlPropReadFn 返回的 vb6_GetControlXxx(vb6_hwnd_<FormName>).
    //   2. 画布家族 (Print / Cls / PSet / Line / Circle / Point) **不走 COM** —— 下面打
    //      标记之后由 cgen_expr_call_callee_withm.inc 的两条码头按 controlCanvasMethod
    //      那张表翻成 RTL 调用 (账 #232②: 这两形以前就落进第 3 档，编得过、一笔不画).
    //   3. 其余未知的 Form 成员 (ScaleHeight/ScaleWidth/Move/Refresh/Show/...)
    //      走 COM dispatch (vb6_ComCall/ComGet*Prop)。
    // 注: form HWND 不是真正的 IDispatch*, 第 3 档是编译 stub (使 MSVC 接受代码); 真正的
    // 运行时正确性需要为 Form 实现专门的 IDispatch 或在 RTL 中添加专用 Form-属性
    // 辅助函数 (vb6_GetFormScaleWidth / vb6_MoveForm 等) — 留待后续 fix.
    // 第三百七十三刀: `Form1.P1 (...)` —— 窗体自己的名字就是本窗体默认实例，
    // 与 `Me.P1` 同一个语义（VB6 里 `Form1.X` 与 `Me.X` 等价）。这里只把判据放宽，
    // 下面整段（控件槽 / 自有 Sub·Function / 窗口属性 / COM 兜底）原样共用。
    bool selfFormObj373 = node.object && node.object->kind == ASTNodeKind::MeExpr;
    if (!selfFormObj373 && node.object
        && node.object->kind == ASTNodeKind::IdentifierExpr
        && !isClassModule_) {
        auto& sfId373 = static_cast<IdentifierExpr&>(*node.object);
        selfFormObj373 = Symbol::toLower(sfId373.name) == Symbol::toLower(moduleName_)
                      || (!knownFormName_.empty()
                          && Symbol::toLower(sfId373.name) == Symbol::toLower(knownFormName_));
    }
    if (selfFormObj373 && isFormModule_ && !knownFormName_.empty()) {
        // 构造 form 的 HWND C 表达式: vb6_hwnd_<FormName> (保持原始大小写)
        std::string formHwnd;
        auto itOrig = knownFormControlOriginalNames_.find(knownFormName_);
        if (itOrig != knownFormControlOriginalNames_.end()) {
            formHwnd = "vb6_hwnd_" + cIdent(itOrig->second);
        } else {
            formHwnd = "vb6_hwnd_" + moduleName_;
        }
        // 优先用 Form 控件属性读函数解析已知属性
        std::string readFn = getControlPropReadFn(FrmControlType::Form, node.memberName);
        if (!readFn.empty()) {
            lastExpr_ = readFn + "(" + formHwnd + ")  /* Form." + node.memberName + " via Me */";
            return;
        }
        // Me.<本窗体控件>: 控件槽 (vb6_hwnd_X / vb6_com_X) 就在本模块
        // 的 C 文件里, 而下面那条"未知 Form 成员 → COM dispatch"会把控件名当成
        // 宿主属性去问窗体 HWND (C3_HOST_MEMBER_MISS → NULL)。VB6 里
        // `DockingPaneManager.SetCommandBars Me.CommandBars` 传的是控件对象本身。
        // 控件数组 (`Me.Text1`) 在 VB6 里本就不合法, 且没有单一 vb6_hwnd_ 槽,
        // 留给原来的 COM 分支。
        {
            const std::string ctrlLowerMe = Symbol::toLower(node.memberName);
            auto itCtrlMe = knownFormControls_.find(ctrlLowerMe);
            if (itCtrlMe != knownFormControls_.end()
                && !knownControlArrays_.count(ctrlLowerMe)
                // **只答「整枚当值/当对象」那一形**。`Me.<控件>.<成员>` 里内层这一问
                // 也在场 (generic_access 把它当接收者求值, inMemberObjectEmit_ 为真),
                // 而外层要的是「控件属性」——发裸槽会让外层拼成
                // `vb6_hwnd_cboLabelsPositions.ListIndex = 0` (对 void* 取成员, C2224,
                // Charts 2020/ucPieChart Form1:247 实测)。那一形留给原来的路。
                && !inMemberObjectEmit_) {
                // 值上下文里裸 `Me.<控件>` 与同窗体裸 `<控件>`、外部窗体 `frm.<控件>`
                // 同口径：取控件默认属性（`Format(Me.txtJSSJ, ...)` → Text）。
                // 成员接收者/左值/对象实参/With/Set 右值由各自的抑制闸挡住。
                if (!suppressDefaultProp_ && !memberLvalue_ && !suppressVirtDispatch_) {
                    const char* defPropMe = getDefaultPropertyName(itCtrlMe->second);
                    std::string defReadMe = defPropMe
                        ? getControlPropReadFn(itCtrlMe->second, defPropMe) : std::string();
                    if (!defReadMe.empty()) {
                        lastExpr_ = defReadMe + "(" + makeCtrlHwndArg(ctrlLowerMe, itCtrlMe->second)
                                  + ")  /* default prop: ." + std::string(defPropMe) + " */";
                        return;
                    }
                }
                lastExpr_ = makeCtrlHwndArg(ctrlLowerMe, itCtrlMe->second);
                return;
            }
            // ImageList 无窗口, 它的槽本来就是对象指针 `vb6_com_X` (现在实现为
            // 真 IDispatch)。链中接收者 `frmPopup.ImageList1.ListImages(...)`
            // 不能落进"未知 Form 成员 → 宿主属性"那条兜底 (那会把 "ImageList1"
            // 当窗体的宿主属性去问 HWND, 拿回 NULL); 这里按「对象值已就绪」
            // 立空成员名标记, 让外层直接对 ImageList 对象续链 ListImages。
            if (itCtrlMe != knownFormControls_.end()
                && !knownControlArrays_.count(ctrlLowerMe)
                && inMemberObjectEmit_
                && itCtrlMe->second == FrmControlType::ImageList) {
                std::string ilSlotMe = makeCtrlHwndArg(ctrlLowerMe, itCtrlMe->second);
                comObjExpr_ = ilSlotMe;
                comMemberName_.clear();
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                pendingChainObj_.clear();
                lastExpr_ = ilSlotMe;
                return;
            }
        }
        // C2065 族①: `Me.<本窗体过程>` —— 窗体的自有 Sub/Function 用 Me 显式限定
        // (`Me.ApplySepiaEffect params, True, pdFxPreview`, PhotoDemon 十余个效果窗体)。
        // 语义就是本模块内的普通调用, 与裸名调用同一枚名字出口 (cProcName); 落进下面
        // 「未知 Form 成员 → COM dispatch」那条宿主属性 stub 会先按属性去问 HWND, 再按
        // 晚绑定打包实参 ⇒ 设计期控件名 (pdFxPreview/sltQuality) 被裸发成 C 标识符,
        // C2065。判据只问模块作用域符号表 (本模块、非注入), 不靠名字清单。
        {
            Symbol* meProc = symTab_.lookupModule(node.memberName);
            if (meProc && !meProc->isExternal
                && (meProc->sourceModule.empty()
                    || Symbol::toLower(meProc->sourceModule) == Symbol::toLower(moduleName_))
                && (meProc->kind == SymbolKind::Sub || meProc->kind == SymbolKind::Function)) {
                lastExpr_ = cProcName(node.memberName, meProc->access);
                // 值上下文里 `x = Me.Fn` 是"无括号调用" (与 cgen_expr_ident_builtin.inc
                // 同一条规则): callee 上下文由调用方追加实参表, 此处不重复。
                if (!asCallCallee_ && meProc->kind == SymbolKind::Function) {
                    bool hasRequired = false;
                    for (const auto& p : meProc->P().params) {
                        if (!p.isOptional && !p.isParamArray) { hasRequired = true; break; }
                    }
                    if (!hasRequired) lastExpr_ += "()";
                }
                return;
            }
        }
        // Form 的绘图状态属性 (CurrentX / CurrentY / DrawWidth) **不在这里答** ——
        // 上面那句 getControlPropReadFn(Form, 名) 就是唯一入口, 读写两侧成对登记在
        // cgen_util_ctrl.cpp 的那两张表里 (账 #233)。这里曾经另摆过四条硬编码:
        // 它只覆盖读侧, 于是赋值语句找不到写侧出口, 发成
        // `vb6_Form_DrawGetWidth(vb6_hwnd_X) = 3;` —— C2106, 两架构都编不过。
        // 未知 Form 成员 → COM dispatch (作为编译 stub; 运行时不可靠)
        comObjExpr_ = formHwnd;
        comMemberName_ = node.memberName;
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = formHwnd;  // void* 表达式 (form HWND)
        return;
    }

    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& objIdent = static_cast<IdentifierExpr&>(*node.object);
        std::string objLower = objIdent.name;
        std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
        std::string memLower = node.memberName;
        std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);

        if (objLower == "debug" && memLower == "print") {
            lastExpr_ = "vb6_DebugPrint";
            return;
        }
        if (objLower == "debug" && memLower == "assert") {
            lastExpr_ = "vb6_DebugAssert";
            return;
        }
        // P14.3.4: App全局对象属性
        if (objLower == "app") {
            if (memLower == "path") { lastExpr_ = "vb6_App_Path()"; return; }
            if (memLower == "exename") { lastExpr_ = "vb6_App_EXEName()"; return; }
            if (memLower == "helpfile") { lastExpr_ = "vb6_App_HelpFile()"; return; }  // Fix 090ac: 此前落到 (void*)0.HelpFile → 语法错
            if (memLower == "hinstance") { lastExpr_ = "vb6_App_hInstance()"; return; }
            if (memLower == "hinstancehnd") { lastExpr_ = "vb6_App_hInstance()"; return; }  // VB6别名
            if (memLower == "previnstance") { lastExpr_ = "vb6_App_PrevInstance()"; return; }  // Fix 158k: 此前落到 (void*)0.PrevInstance → C2059
            // 账 #305 第320刀 (账 #592): App.Title 是 .vbp 的 Title（VB6 里运行期还可写），
            // 不是 EXE 名。真值住在 RTL 那一格 `vb6_SetAppTitle`（入口点按本工程标题播种）。
            if (memLower == "title") { lastExpr_ = "vb6_App_Title()"; return; }
            // 第387格: 版本三档以前硬编码 `0` —— 真机读的是 .vbp 的 MajorVer/MinorVer/RevisionVer
            // (VB6Mini 实测 MajorVer=1/MinorVer=2/RevisionVer=3 ⇒ 1.2.3)。改问运行期那一格（入口点播种）。
            if (memLower == "major") { lastExpr_ = "vb6_App_Major()"; return; }
            if (memLower == "minor") { lastExpr_ = "vb6_App_Minor()"; return; }
            if (memLower == "revision") { lastExpr_ = "vb6_App_Revision()"; return; }
            // 第387格: App 的信息串族 —— 以前没有任何出口, 落到 `(void*)0.CompanyName`
            // = C2059「数字上的错误后缀」(VBMAN 的 Common 里只有 Version/Path，但同族语料会踩)。
            if (memLower == "logpath") { lastExpr_ = "vb6_App_LogPath()"; return; }
            if (memLower == "companyname") { lastExpr_ = "vb6_App_CompanyName()"; return; }
            if (memLower == "productname") { lastExpr_ = "vb6_App_ProductName()"; return; }
            if (memLower == "filedescription") { lastExpr_ = "vb6_App_FileDescription()"; return; }
            if (memLower == "legalcopyright") { lastExpr_ = "vb6_App_LegalCopyright()"; return; }
            if (memLower == "legaltrademarks") { lastExpr_ = "vb6_App_LegalTrademarks()"; return; }
            if (memLower == "comments") { lastExpr_ = "vb6_App_Comments()"; return; }
            // 其余 App 属性 (VB6Mini 实测类型/默认值/可写性见 vb6rtl_system.c)
            if (memLower == "startmode") { lastExpr_ = "vb6_App_StartMode()"; return; }
            if (memLower == "taskvisible") { lastExpr_ = "vb6_App_TaskVisible()"; return; }
            if (memLower == "oleserverbusytimeout") { lastExpr_ = "vb6_App_OleServerBusyTimeout()"; return; }
            if (memLower == "oleserverbusymsgtitle") { lastExpr_ = "vb6_App_OleServerBusyMsgTitle()"; return; }
            if (memLower == "oleserverbusymsgtext") { lastExpr_ = "vb6_App_OleServerBusyMsgText()"; return; }
            if (memLower == "oleserverbusyraiseerror") { lastExpr_ = "vb6_App_OleServerBusyRaiseError()"; return; }
            if (memLower == "olerequestpendingtimeout") { lastExpr_ = "vb6_App_OleRequestPendingTimeout()"; return; }
            if (memLower == "olerequestpendingmsgtitle") { lastExpr_ = "vb6_App_OleRequestPendingMsgTitle()"; return; }
            if (memLower == "olerequestpendingmsgtext") { lastExpr_ = "vb6_App_OleRequestPendingMsgText()"; return; }
            if (memLower == "nonmodalallowed") { lastExpr_ = "vb6_App_NonModalAllowed()"; return; }
            if (memLower == "unattendedapp") { lastExpr_ = "vb6_App_UnattendedApp()"; return; }
            if (memLower == "retainedproject") { lastExpr_ = "vb6_App_RetainedProject()"; return; }
            // Fix 056b: App.ThreadID - 当前线程ID (windows.h 已包含)
            if (memLower == "threadid") { lastExpr_ = "(int32_t)GetCurrentThreadId()"; return; }
            // 第?格: App.LogMode 默认 1 (vbLogOff), 调用 StartLogging 后由 RTL 状态回答。
            if (memLower == "logmode") { lastExpr_ = "vb6_App_LogMode()"; return; }
            if (memLower == "logevent") {
                lastExpr_ = asCallCallee_ ? "vb6_App_LogEvent" : "vb6_App_LogEvent(NULL, 4)";
                return;
            }
            if (memLower == "startlogging") {
                lastExpr_ = asCallCallee_ ? "vb6_App_StartLogging" : "vb6_App_StartLogging(NULL, 3)";
                return;
            }
        }

        // VBA.DateTime 隐藏模块 (VB6 内置): `DateTime.Now` / `DateTime.DateSerial` 等。
        // DateTime 是 VBA 库的隐藏全局模块, 成员即内置日期函数; Codejock 样例
        // (Outlook2013 frmMain) 这么写, 此前发成 vb6_DateTime_Now 平铺名 (C2065 ×4)。
        // 成员须是内置函数才接管 —— 用户若有同名对象/变量, 让位 (上面的 known* 已挡;
        // 这里再核一次成员是不是内置)。
        if (objLower == "datetime") {
            Symbol* dtSym = symTab_.lookup(node.memberName);
            if (!dtSym) dtSym = symTab_.lookupModule(node.memberName);
            if (dtSym && dtSym->isBuiltin && dtSym->kind == SymbolKind::Function) {
                std::string dtFn = dtSym->name;
                if (!dtFn.empty() && dtFn.back() == '$') dtFn.pop_back();
                std::string dtCallee = "vb6_" + cIdent(dtFn);
                // 调用形态交裸名 (实参由外层 IndexOrCallExpr 追加);
                // 值形态 (`DateTime.Now` 无括号引用) 按无参调用发。
                lastExpr_ = asCallCallee_ ? dtCallee : (dtCallee + "()");
                return;
            }
        }

        // 账 #305 第三百三十刀 (续): MDIForm 模块里裸 ActiveForm 作**接收者**
        // (`ActiveForm.rtfText.SelLength` / `.SelRTF = v`, frmMain:494/574-577)。
        // 此前落到 m22 的"模块名限定符"支发 vb6_ActiveForm_rtfText 平铺名 (C2065/
        // C2224)。与裸值形态 (ident_symbol 第三百三十刀) 同一接收者: 先解出
        // ActiveForm 对象 (vb6_ComGetObjectProp), 成员按 COM 晚绑定续链 ——
        // generic_access 白名单 (vb6_ComGetObjectProp( 前缀) 接管再外层。
        if (currentFormIsMDI_ && objLower == "activeform"
            && !knownObjectVars_.count(objLower) && !knownTypedComVars_.count(objLower)
            && !knownLocalVars_.count(objLower)) {
            std::string afHwnd330 = "vb6_hwnd_" + moduleName_;
            auto afOrig330 = knownFormControlOriginalNames_.find(knownFormName_);
            if (afOrig330 != knownFormControlOriginalNames_.end())
                afHwnd330 = "vb6_hwnd_" + cIdent(afOrig330->second);
            comObjExpr_ = "vb6_ComGetObjectProp(" + afHwnd330 + ", L\"ActiveForm\")";
            comMemberName_ = node.memberName;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            lastExpr_ = comObjExpr_;
            return;
        }

        // typelib appobject 全局单例 (Codejock *GlobalSettings 家族): TYPEFLAG_FAPPOBJECT
        // 的 coclass 裸类名即进程级单例对象, 成员沿 IDispatch 晚绑定链走。
        // 此前这里不认, 落到 M22 模块限定符发成 vb6_X_GlobalSettings_Member 平铺名
        // (无人声明 ⇒ C2065; Outlook2013 实测 144 处)。运行期 vb6_ComGlobalInstance
        // 首次 CoCreate 后缓存同一实例 —— GlobalSettings.Icons 累积的位图在多次
        // 访问间保持, 与 VB6 全局对象语义一致。
        if (!knownObjectVars_.count(objLower) && !knownTypedComVars_.count(objLower)
            && !knownClassVars_.count(objLower) && !knownUdtVars_.count(objLower)) {
            Symbol* aoSym = symTab_.lookup(objIdent.name);
            if (aoSym && aoSym->kind == SymbolKind::ComClass && aoSym->comIsAppObject) {
                std::string inst = std::string("vb6_ComGlobalInstance(L\"") + aoSym->comProgId + "\")";
                comObjExpr_ = inst;
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = inst;
                return;
            }
        }

        // Fix 086: 跨模块窗体默认实例属性读取 (FLogs.Visible →
        // vb6_GetControlVisible(vb6_form_hwnd_FLogs())). 窗体名在
        // knownFormModuleNames_ (driver预扫描) 中且非当前窗体时生效.
        // 账 #305 第三百三十一刀: 接收者还可以是 **As <窗体类型> 的变量**
        // (`Public fMainForm As frmMain` + `fMainForm.ActiveForm` / 
        // `fMainForm.CommandBars.VisualTheme`, GUISample Module1/frmClassView/
        // frmSolutionView 实测)。C3 单实例模型下该变量就是窗体默认实例 ——
        // 查 knownFormTypeVars_ (变量名 → 窗体名) 后与本支同路。
        std::string objFormName331 = objIdent.name;
        if (!knownFormModuleNames_.count(objLower)) {
            auto itFtv331 = knownFormTypeVars_.find(objLower);
            if (itFtv331 != knownFormTypeVars_.end())
                objFormName331 = itFtv331->second;
        }
        const std::string objFormLower331 = Symbol::toLower(objFormName331);
        // 本窗体排除只针对**窗体名自身** (frmMain.frm 里裸 frmMain → 走本模块控件槽);
        // 经 knownFormTypeVars_ 别名改写来的接收者 (fMainForm As frmMain 在 frmMain.c
        // 里) 即便指向本窗体也要放行 —— 变量走默认实例访问器, 与 Me 槽同值。
        const bool objIsFormTypeVar331 = (objFormName331 != objIdent.name);
        if (knownFormModuleNames_.count(objFormLower331)
            && (!isFormModule_ || objFormLower331 != knownFormName_ || objIsFormTypeVar331)) {
            std::string extFormHwnd = "vb6_form_hwnd_" + cIdent(objFormName331) + "()";
            // Fix 093a: 窗体默认实例方法 Show — VB6 的 `Frm.Show` 是窗体内置方法,
            // 窗体外的调用此前落到通用的类成员/全局符号解析, 误命中同名用户函数
            // (cLogs: `FLogs.Show` → vb6_FLogs_Show(<cTimeUse.Show 的默认实参>,0)
            // → LNK2019). 转发到窗体自带的 vb6_form_show_<Form>(NULL).
            if (memLower == "show") {
                // 转发到窗体自带的 vb6_form_show_<Form>(hMDIClient, modal).
                // 注意: 此处只交付 callee 对象段 (NULL), 窗口模式实参 (vbModal等)
                // 由上层 com_bind 拆分追加; 不可带尾注释, 否则 callee 不以 ')' 结尾,
                // com_bind 的拆包判定 (callee.back()==')') 会失效并生成
                // "vb6_form_show_x(NULL)(vbModal)" 造成 C2064/C2065.
                lastExpr_ = "vb6_form_show_" + cIdent(objFormName331) + "(NULL)";
                return;
            }
            if (memLower == "refresh") {
                lastExpr_ = "vb6_ControlRefresh(" + extFormHwnd + ")  /* external form refresh */";
                return;
            }
            // CS Internet Tools FrmMain: `FrmSettings.Hide` (previously emitted a bare
            // `Hide()` call -> LNK2019 _Hide).  Same COM Hide as Me.Hide.
            if (memLower == "hide") {
                lastExpr_ = "vb6_ComCall(" + extFormHwnd + ", L\"Hide\", NULL, 0)";
                return;
            }
            // CS Internet Tools FrmNetStat: `FrmNetStat1.SetFocus` — forward to the form
            // window (previously fell through to bare `SetFocus()` Windows API call).
            if (memLower == "setfocus") {
                int argcZ = 0;
                std::string zfn = controlZeroArgMethod(FrmControlType::Form, "setfocus", &argcZ);
                if (!zfn.empty()) {
                    lastExpr_ = zfn + "(" + extFormHwnd + ")  /* external form setfocus */";
                    return;
                }
            }
            std::string extReadFn = getControlPropReadFn(FrmControlType::Form, node.memberName);
            if (!extReadFn.empty()) {
                lastExpr_ = extReadFn + "(" + extFormHwnd + ")  /* external form prop */";
                return;
            }
            // 窗体的对象型标准属性 Icon / MouseIcon: 读走 COM GetProp, 写走
            // COM SetProp/SetRef → 宿主模型 (vb6_FormSetIconProp / MouseIcon)。
            // 不能落回普通标识符/成员兜底 (否则 `Set frmX.Icon = ctl.Icon` 曾被
            // 属性写分支按全局名字误配到别的类的 prop_set_Icon)。
            if (memLower == "icon" || memLower == "mouseicon") {
                comObjExpr_ = extFormHwnd;
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = extFormHwnd;
                return;
            }
            // 第三百五十八刀: `Form1.Font` —— 窗体外的窗体字体。VB6 里 Form 的 Font 是
            // StdFont 对象; 控件那一侧早已发 vb6_ComGetObjectProp(hwnd, L"Font") 拿到
            // 字体代理 (链上的 .Size/.Name 由 ComGetProp 的字体臂应答), 但窗体这张白名单
            // 里没有 Font —— 发码退化成裸 `Font.Size` (实测 M1.c: `vb6_CStr(... Font.Size)`
            // → C2065 "Font": 未声明的标识符, 工程直接编不过)。并进同一条对象出口即可。
            if (memLower == "font") {
                lastExpr_ = "vb6_ComGetObjectProp(" + extFormHwnd + ", L\"Font\")  /* external form font */";
                return;
            }
            // 账 #305 第三百三十一刀: MDIForm 的 ActiveForm (活动子窗体, 对象型内建
            // 属性) —— 与 Me.ActiveForm 同格发 COM 成员读; generic_access 白名单
            // (vb6_ComGetObjectProp( 前缀) 接管 .RefreshColors 等续链。
            // (GUISample frmMain:766 fMainForm.ActiveForm.RefreshColors)
            if (memLower == "activeform"
                && !findExternalFormControl(objFormName331, node.memberName)) {
                lastExpr_ = "vb6_ComGetObjectProp(" + extFormHwnd + ", L\"ActiveForm\")";
                return;
            }
            // Fix <vbeclipse>: 外部窗体的**控件成员** (`frmViewViews.tvwViews`) →
            // 控件句柄访问器 `vb6_form_ctrl_<Form>_<Ctrl>()` (控件 HWND 是另某 .c
            // 里的 static, 直接发裸名必 C2065)。TreeView 控件再登记进
            // externalTreeViewAccs_, 让后续 `.Nodes` 链 (cgen_util_com) 认领。
            // 不打 COM 标记: 该访问器返回的是 HWND 不是 IDispatch; 后续成员链由
            // cgen_expr_member_generic_access 的 `vb6_form_ctrl_` 前缀识别接管。
            {
                const FrmControl* extCtrl = findExternalFormControl(objFormName331, node.memberName);
                if (std::getenv("C3_DBG_ST")) {
                    std::cerr << "[ST-EXTCTRL] form=" << objFormName331
                              << " ctrl=" << node.memberName
                              << " hit=" << (extCtrl ? "yes" : "no")
                              << " df=" << (designerFiles_ ? "set" : "null") << std::endl;
                }
                if (extCtrl) {
                    // Use the designer's original control name: VB6 is case-insensitive,
                    // so `FrmPortScanner.txtip` must map to accessor `..._txtIP` emitted
                    // from the .frm (`txtIP`); cIdent(node.memberName) kept the call site case.
                    std::string acc = "vb6_form_ctrl_" + cIdent(objFormName331)
                                    + "_" + cIdent(extCtrl->controlName) + "()";
                    if (extCtrl->controlType == FrmControlType::TreeView)
                        externalTreeViewAccs_[acc] = acc;
                    /* 账 #305 第65刀: 跨窗体裸控件作**值**时按 VB6 取默认属性 ——
                     * `Val(frmMain.txtTime)` (AnimationForm frmTest) 此前交出裸 HWND
                     * (`vb6_Val(vb6_form_ctrl_frmMain_txtTime())`), 与同模块 `Val(txtTime)`
                     * 的 `vb6_Val(vb6_GetControlText(vb6_hwnd_txtTime))` 不一致。
                     * 只在值上下文折 (成员接收者 / 左值目标 / 对象实参 / With 目标 / Set
                     * 右值都由各自的抑制闸挡住, 那些形仍交控件本身)。 */
                    if (!inMemberObjectEmit_ && !suppressDefaultProp_ && !memberLvalue_
                        && !suppressVirtDispatch_) {
                        const char* defProp = getDefaultPropertyName(extCtrl->controlType);
                        std::string defRead = defProp
                            ? getControlPropReadFn(extCtrl->controlType, defProp) : std::string();
                        if (!defRead.empty()) {
                            lastExpr_ = defRead + "(" + acc + ")  /* default prop: ."
                                      + std::string(defProp) + " */";
                            return;
                        }
                    }
                    lastExpr_ = acc;
                    return;
                }
            }
            // 跨模块窗体默认实例的 **Public 函数** (`frmMain.RibbonBar.FindTab(...)`
            // 的值/接收者形态, frmShortcutBar:83; 语句调用形态
            // `frmPaneMail.SetFlatStyle FlatStyle` 的 callee 也在这里接管,
            // frmMain:293)。此前值形态落通用兜底发裸成员名 (C2065), 语句形态发
            // `vb6_form_hwnd_X().Proc` (C2106 函数调用做左值/非法成员)。
            // 按符号表查「名字 = 成员名 且 sourceModule = 该窗体」的 Function/Sub。
            {
                Symbol* xfSym = nullptr;
                if (symTab_.moduleScope()) {
                    // 先问**模块限定二级键** `<form>_<proc>` (driver_crossmod 为窗体
                    // Public 过程注入) —— 多窗体同名过程时裸键先到先得, 只有它认得
                    // 限定符指的那家 (名字+形参表)。
                    xfSym = symTab_.moduleScope()->lookupLocal(
                        objFormLower331 + "_" + Symbol::toLower(node.memberName));
                    if (xfSym && !(xfSym->isExternal
                                   && (xfSym->kind == SymbolKind::Sub
                                       || xfSym->kind == SymbolKind::Function))) {
                        xfSym = nullptr;  // 键被别的占用 → 回扫描
                    }
                }
                if (!xfSym && symTab_.moduleScope()) {
                    const std::string wantXf = Symbol::toLower(node.memberName);
                    for (const auto& [kxf, sxf] : symTab_.moduleScope()->symbols()) {
                        if (!sxf || !sxf->isExternal) continue;
                        if (sxf->lowerName != wantXf && Symbol::toLower(sxf->name) != wantXf) continue;
                        if (Symbol::toLower(sxf->sourceModule) != objFormLower331) continue;
                        if (sxf->kind == SymbolKind::Sub || sxf->kind == SymbolKind::Function) {
                            xfSym = sxf.get();
                            break;
                        }
                    }
                }
                if (xfSym) {
                    std::string xfCall = cProcName(xfSym->name, xfSym->access,
                                                   xfSym->sourceModule);
                    // 形态分流:
                    //   Sub (语句调用)                → 裸名, 实参/"()" 由外层追加
                    //   Function 带参 (语句调用)       → 裸名, 实参由外层追加
                    //   Function 无参 (语句/链中接收者) → 带 "()" 收尾 —— 裸名会被
                    //     链式机制再拼 ".成员" (frmMain.RibbonBar.FindTab ⇒
                    //     vb6_frmMain_RibbonBar.FindTab C2065); 带 "()" 后外层按
                    //     COM 接收者续链。Sub 不能带 "()" —— 会被包成
                    //     vb6_ComCall(void 调用) (C2095, 实测)。
                    bool xfZeroParams = xfSym->P().params.empty();
                    if (asCallCallee_ && (xfSym->kind == SymbolKind::Sub || !xfZeroParams)) {
                        lastExpr_ = xfCall;
                        return;
                    }
                    if (xfSym->kind == SymbolKind::Function) {
                        // 链中接收者 (inMemberObjectEmit_) 必须立标记 (成员名留空 =
                        // 对象值已就绪), 否则外层落 `call().成员` 结构体文本
                        // (C2224, pageBackstageInfo:374 frmMain.RibbonBar.SystemButton)。
                        if (inMemberObjectEmit_) {
                            comObjExpr_ = xfCall + "()";
                            comMemberName_.clear();
                            isComMarker_ = true;
                            isEarlyBoundCom_ = false;
                            earlyBoundSym_ = nullptr;
                        }
                        lastExpr_ = xfCall + "()";
                        return;
                    }
                    // PropertyGet 值形态: 先调用, 成员按 COM 晚绑定续链。
                    std::string xfRecv = "()";
                    comObjExpr_ = xfCall + xfRecv;
                    comMemberName_ = inMemberObjectEmit_ ? std::string() : node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = xfCall + xfRecv;
                    return;
                }
                // 自类型函数的跨模块形态: `frmMain.RibbonBar` — 成员与 typelib 类
                // 同名 (函数与类型同键, defineExternal 注入时被 ComClass 占位丢弃,
                // 上面的扫描查不到)。VB6 里限定形式 `frmX.<TypeName>` 只可能是该
                // 窗体的同名函数 (类型名在限定位置无意义)。
                if (!xfSym) {
                    Symbol* stClsXf = symTab_.lookup(node.memberName);
                    if (stClsXf && stClsXf->kind == SymbolKind::ComClass
                        && Symbol::toLower(stClsXf->name) == Symbol::toLower(node.memberName)
                        && !findExternalFormControl(objFormName331, node.memberName)) {
                        if (std::getenv("C3_DBG_ST")) {
                            std::cerr << "[ST-XF] base=" << objFormName331
                                      << " mid=" << node.memberName
                                      << " flag=" << inMemberObjectEmit_ << std::endl;
                        }
                        std::string xfCall2 = cProcName(node.memberName, AccessLevel::Public,
                                                        objFormName331);
                        // 自类型函数按无参处理 (RibbonBar() 形): 链中收尾带 "()"
                        // (理由同上 —— 裸名会被链式机制再拼 ".成员")。
                        comObjExpr_ = xfCall2 + "()";
                        comMemberName_ = inMemberObjectEmit_ ? std::string() : node.memberName;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = xfCall2 + "()";
                        return;
                    }
                }
                // 跨模块窗体 **Public 变量** (`frmEditEvent.AllDayOverride = 0`,
                // frmMain:1240): 窗体模块变量在 C 侧发裸名 (Public 非 static +
                // .h extern, frmEditEvent.c:28 / frmEditEvent.h:57), 消费方经
                // #include 直接用裸名。此前落通用兜底发 hwnd.AllDayOverride
                // 文本 (C2224)。
                {
                    Symbol* xfVar = symTab_.lookupModule(node.memberName);
                    if (xfVar && xfVar->kind == SymbolKind::Variable && xfVar->isExternal
                        && Symbol::toLower(xfVar->sourceModule) == objFormLower331) {
                        lastExpr_ = cIdent(xfVar->name);
                        // Public **对象**变量 (As CalendarEvent/As Object 等) 的成员访问:
                        // 裸名是 IDispatch 槽 (vb6_ComIface_X*/void*), 成员按 COM 晚绑定
                        // 续链 —— 否则落结构体文本 (C2037, frmProperties:241
                        //   frmEditRecurrence.m_pMasterEvent.RecurrenceState)。
                        // 标量 Public 变量 (String/Long/...) 不立标记。
                        const std::string vtnXf = xfVar->variableTypeName;
                        static const char* kScalarXf[] = {"string", "long", "integer",
                            "boolean", "double", "single", "currency", "date", "byte", nullptr};
                        bool scalarXf = false;
                        for (auto sc = kScalarXf; *sc; ++sc)
                            if (Symbol::toLower(vtnXf) == *sc) { scalarXf = true; break; }
                        if (!scalarXf && !vtnXf.empty()) {
                            comObjExpr_ = lastExpr_;
                            comMemberName_ = node.memberName;
                            isComMarker_ = true;
                            isEarlyBoundCom_ = false;
                            earlyBoundSym_ = nullptr;
                        }
                        return;
                    }
                }
            }
        }

        // P18-C: Clipboard 对象 (docs/vb6_ctlprops.md: Clear/GetData/GetFormat/GetText/SetData/SetText)
        if (objLower == "clipboard") {
            if (memLower == "settext") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_SetText" : "vb6_Clipboard_SetText(NULL, 1)";
                return;
            }
            if (memLower == "gettext") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_GetText" : "vb6_Clipboard_GetText(1)";
                return;
            }
            if (memLower == "getdata") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_GetData" : "vb6_Clipboard_GetData(2)";
                return;
            }
            if (memLower == "clear") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_Clear" : "vb6_Clipboard_Clear()";
                return;
            }
            if (memLower == "getformat") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_GetFormat" : "vb6_Clipboard_GetFormat(0)";
                return;
            }
            if (memLower == "setdata") {
                lastExpr_ = asCallCallee_ ? "vb6_Clipboard_SetData" : "vb6_Clipboard_SetData(NULL, 0)";
                return;
            }
        }

        // P18-C: Screen 对象
        if (objLower == "screen") {
            if (memLower == "width") { lastExpr_ = "vb6_Screen_Width()"; return; }
            if (memLower == "height") { lastExpr_ = "vb6_Screen_Height()"; return; }
            if (memLower == "mousex") { lastExpr_ = "vb6_Screen_MouseX()"; return; }
            if (memLower == "mousey") { lastExpr_ = "vb6_Screen_MouseY()"; return; }
            if (memLower == "twipsperpixelx") { lastExpr_ = "vb6_Screen_TwipsPerPixelX()"; return; }
            if (memLower == "twipsperpixely") { lastExpr_ = "vb6_Screen_TwipsPerPixelY()"; return; }
            /* b990: HWND 指针宽 (x64 64 位), 与裸 `ActiveControl` 折法
               (cgen_expr_ident_symbol.inc 直发 vb6_Screen_ActiveControl()) 同口径;
               以前 (int32_t)(intptr_t) 在 x64 把句柄截成低 32 位。 */
            if (memLower == "activecontrol") { lastExpr_ = "(intptr_t)vb6_Screen_ActiveControl()"; return; }
            if (memLower == "activeform") { lastExpr_ = "(intptr_t)vb6_Screen_ActiveForm()"; return; }
            // Fix 161f: Screen.MousePointer 读 (CWaitCursor 等类里用;
            // 早先落进类成员 fallback → me->Screen → C2039)。
            if (memLower == "mousepointer") { lastExpr_ = "vb6_Screen_MousePointer()"; return; }
            // Fix <vbeclipse>: Screen.MouseIcon (读/写) — RTL 全局槽 (IPicture 指针)。
            // 写侧 cgen_util_comwrite 同名分支消费 "vb6_Screen_MouseIcon" 文本。
            if (memLower == "mouseicon") { lastExpr_ = "vb6_Screen_MouseIcon"; return; }
        }

        // P18-C: Printer 对象
        if (objLower == "printer") {
            if (memLower == "print") { lastExpr_ = "vb6_Printer_Print"; return; }
            if (memLower == "enddoc") {
                // 账 #232①-c: 名字问画布表（Printer.Cls 与 Printer.EndDoc 是同一条出口，表里两行都指向它）
                const std::string edFn = canvasDrawEntry("enddoc", CR_CANVAS_PRINTER);
                if (!edFn.empty()) { lastExpr_ = edFn; return; }
            }
            if (memLower == "newpage") { lastExpr_ = "vb6_Printer_NewPage"; return; }
            if (memLower == "width") { lastExpr_ = "vb6_Printer_Width()"; return; }
            if (memLower == "height") { lastExpr_ = "vb6_Printer_Height()"; return; }
            if (memLower == "currentx") { lastExpr_ = "vb6_Printer_CurrentX()"; return; }
            if (memLower == "currenty") { lastExpr_ = "vb6_Printer_CurrentY()"; return; }
            // Task #39: Printer.hDC — ChooseFont/PrintDlg 的 hDC 字段来源
            // (cDlg.cls ShowFont: tChooseFont.hDC = Printer.hDC)
            if (memLower == "hdc") { lastExpr_ = "(void*)vb6_Printer_hDC()"; return; }
            // 2026-10-06: Printer 绘图方法 (PSet/Line/Circle/Point/Cls) + 绘图状态。
            //   此前这些落进下方通用 COM 绑定 ⇒ Printer 不是真 IDispatch, 运行期
            //   静默 no-op, `Printer.Line ...` 在报表里画不出线。
            //   方法**不在这里**翻译 —— 走 comObjExpr_ 标记, 由
            //   cgen_expr_call_callee_withm.inc 的绘图段统一发射 (与 Form 同款,
            //   实参个数/可选形参的判定逻辑只写一份)。
            if (memLower == "pset" || memLower == "line" || memLower == "circle"
                || memLower == "point" || memLower == "cls") {
                comObjExpr_ = "Printer";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = "Printer";
                return;
            }
            // 绘图状态读 (CurrentX/CurrentY 上面已给, 这里补 ForeColor/DrawWidth)
            if (memLower == "forecolor") { lastExpr_ = "vb6_Printer_DrawGetForeColor()"; return; }
            if (memLower == "drawwidth") { lastExpr_ = "vb6_Printer_DrawGetWidth()"; return; }
            // C2224: 四个**数据属性**。RTL 的 Printer 不是真 IDispatch,
            // vb6_Printer_Object() 是 DC 指针 (void*) —— 落到下面的通用 COM 绑定
            // 就是 `vb6_Printer_Object().DeviceName`, 在 void* 上取字段 = C2224
            // (Printing.bas / File_PrintXP.frm 实测 5+1 条)。换成具名存取器。
            if (memLower == "devicename") { lastExpr_ = "vb6_Printer_DeviceName()"; return; }
            if (memLower == "port") { lastExpr_ = "vb6_Printer_Port()"; return; }
            if (memLower == "copies") { lastExpr_ = "vb6_Printer_Copies()"; return; }
            if (memLower == "printquality") { lastExpr_ = "vb6_Printer_PrintQuality()"; return; }
            // File_PrintXP.frm:422/423 `Me.ScaleX(Printer.Width, Printer.ScaleMode, vbInches)`
            // —— 源量纲。同一族 (void* 上取字段 = C2224), 走具名读出口。
            if (memLower == "scalemode") { lastExpr_ = "vb6_Printer_ScaleMode()"; return; }
            // b996: _Printer remaining read-only properties + Scale coordinate system
            // + Font* / drawing / setup properties (previously fell through to
            // `vb6_Printer_Object().<member>` = C2224).
            if (memLower == "page") { lastExpr_ = "vb6_Printer_Page()"; return; }
            if (memLower == "fontcount") { lastExpr_ = "vb6_Printer_FontCount()"; return; }
            if (memLower == "fonts") { lastExpr_ = "vb6_Printer_Fonts"; return; }
            if (memLower == "twipsperpixelx") { lastExpr_ = "vb6_Printer_TwipsPerPixelX()"; return; }
            if (memLower == "twipsperpixely") { lastExpr_ = "vb6_Printer_TwipsPerPixelY()"; return; }
            if (memLower == "drivername") { lastExpr_ = "vb6_Printer_DriverName()"; return; }
            if (memLower == "fontname") { lastExpr_ = "vb6_Printer_FontName()"; return; }
            if (memLower == "fontsize") { lastExpr_ = "vb6_Printer_FontSize()"; return; }
            if (memLower == "fontbold") { lastExpr_ = "vb6_Printer_FontBold()"; return; }
            if (memLower == "fontitalic") { lastExpr_ = "vb6_Printer_FontItalic()"; return; }
            if (memLower == "fontstrikethru") { lastExpr_ = "vb6_Printer_FontStrikethru()"; return; }
            if (memLower == "fontunderline") { lastExpr_ = "vb6_Printer_FontUnderline()"; return; }
            if (memLower == "fonttransparent") { lastExpr_ = "vb6_Printer_FontTransparent()"; return; }
            if (memLower == "font") { lastExpr_ = "vb6_Printer_FontObj()"; return; }
            if (memLower == "scaleleft") { lastExpr_ = "vb6_Printer_ScaleLeft()"; return; }
            if (memLower == "scaletop") { lastExpr_ = "vb6_Printer_ScaleTop()"; return; }
            if (memLower == "scalewidth") { lastExpr_ = "vb6_Printer_ScaleWidth()"; return; }
            if (memLower == "scaleheight") { lastExpr_ = "vb6_Printer_ScaleHeight()"; return; }
            if (memLower == "drawstyle") { lastExpr_ = "vb6_Printer_DrawGetStyle()"; return; }
            if (memLower == "fillstyle") { lastExpr_ = "vb6_Printer_DrawGetFillStyle()"; return; }
            if (memLower == "fillcolor") { lastExpr_ = "vb6_Printer_DrawGetFillColor()"; return; }
            if (memLower == "drawmode") { lastExpr_ = "vb6_Printer_DrawGetMode()"; return; }
            if (memLower == "orientation") { lastExpr_ = "vb6_Printer_Orientation()"; return; }
            if (memLower == "papersize") { lastExpr_ = "vb6_Printer_PaperSize()"; return; }
            if (memLower == "zoom") { lastExpr_ = "vb6_Printer_Zoom()"; return; }
            if (memLower == "paperbin") { lastExpr_ = "vb6_Printer_PaperBin()"; return; }
            if (memLower == "colormode") { lastExpr_ = "vb6_Printer_ColorMode()"; return; }
            if (memLower == "duplex") { lastExpr_ = "vb6_Printer_Duplex()"; return; }
            if (memLower == "trackdefault") { lastExpr_ = "vb6_Printer_TrackDefault()"; return; }
            if (memLower == "righttoleft") { lastExpr_ = "vb6_Printer_RightToLeft()"; return; }
            // b996: Scale (x1,y1)-(x2,y2) / Scale reset — canvas DRAW path (own RTL
            // entry vb6_Printer_Scale), same marker shape as PSet/Line/PaintPicture.
            if (memLower == "scale") {
                comObjExpr_ = "Printer";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = "Printer";
                return;
            }
            // b995: _Printer remaining optional members (static Printer.<member>).
            // Previously fell through to `vb6_Printer_Object().TextWidth(...)` (C2224).
            if (memLower == "killdoc") { lastExpr_ = "vb6_Printer_KillDoc"; return; }
            if (memLower == "textwidth") { lastExpr_ = "vb6_Printer_TextWidth"; return; }
            if (memLower == "textheight") { lastExpr_ = "vb6_Printer_TextHeight"; return; }
            if (memLower == "scalex") { lastExpr_ = "vb6_Printer_ScaleX"; return; }
            if (memLower == "scaley") { lastExpr_ = "vb6_Printer_ScaleY"; return; }
            if (memLower == "paintpicture") {
                comObjExpr_ = "Printer";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = "Printer";
                return;
            }
        }

        // C2224: Printers 集合的 Count。元素 Printers(i) 由 callee_ident 发
        // vb6_Printers_Item(i) —— 返回 vb6_PrinterInfo **结构体值**, 其成员
        // .DeviceName/.Port/.Copies/.PrintQuality 就是普通字段读, 不再进这里的表。
        if (objLower == "printers") {
            if (memLower == "count") { lastExpr_ = "vb6_Printers_Count()"; return; }
        }

        // P18-C: Forms 集合
        if (objLower == "forms") {
            if (memLower == "count") { lastExpr_ = "vb6_Forms_Count()"; return; }
            if (memLower == "item") { lastExpr_ = "(int32_t)(intptr_t)vb6_Forms_Item"; return; }
        }

        // b990: bare `Licenses` object (VBGlobal.Licenses / VB.Licenses). RTL gives a
        // late-bound IDispatch singleton; handle its members through the same COM
        // marker path as an Object variable (Count / Item / Add / Remove / Clear).
        if (objLower == "licenses" && !knownLocalVars_.count(objLower)
            && !knownVariantVars_.count(objLower) && !knownObjectVars_.count(objLower)) {
            emitExpr(*node.object);
            comObjExpr_ = std::move(lastExpr_);
            comMemberName_ = node.memberName;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            return;
        }

        // Fix 161: Console 对象 (对齐 twinBASIC) —— 控制台 I/O 的现代口径。
        //   Console.WriteLine([text]) / Console.Write(text)  输出 (走 vb6_ConWriteOutW,
        //    控制台 WriteConsoleW / 管道按代码页, 中文不乱)
        //   Console.ReadLine() As String   读一行
        //   Console.ReadKey()  As String   读一个键 (取行首字符)
        //   Console.Read()     As String   同 ReadKey (twinBASIC 无换行等待的简化口径)
        // stdin 侧由 vb6_ConReadLine 按 GetConsoleMode 分流 (控制台 ReadConsoleW /
        // 管道 ReadFile+代码页), 修掉此前裸 fgetws 把管道字节当 UTF-16 的必然乱码。
        if (objLower == "console") {
            if (memLower == "writeline")  { lastExpr_ = "vb6_Console_WriteLine"; return; }
            if (memLower == "write")      { lastExpr_ = "vb6_Console_Write"; return; }
            if (memLower == "readline")   { lastExpr_ = "vb6_Console_ReadLine()"; return; }
            if (memLower == "readkey")    { lastExpr_ = "vb6_Console_ReadKey()"; return; }
            if (memLower == "read")       { lastExpr_ = "vb6_Console_ReadKey()"; return; }
        }

        // P7.5+P7.6: 窗体控件属性读取
        // 情况1: ctrl.Property (非数组) → vb6_GetControlXxx(vb6_hwnd_ctrl)
        // 情况2: ctrlArr(idx).Property (数组) → vb6_GetControlXxx(vb6_CtrlArr_GetAt(&vb6_arr_ctrl, idx))
        {
            // P16: WithEvents控件属性读取 (优先于标准控件, 因为变量名可能同名)
            // 账 #305 第378刀 (A): 对象绑定档 (类模块 Controls.Add) 跳过句柄读, 落 knownObjectVars_ 泛型 COM 读。
            auto itWECtrl = knownWithEventsCtrlVars_.find(objLower);
            if (itWECtrl != knownWithEventsCtrlVars_.end() && !witheventsCtrlObjVars_.count(objLower)) {
                std::string readFn = getControlPropReadFn(itWECtrl->second, node.memberName);
                if (!readFn.empty()) {
                    auto itOrig = knownWithEventsCtrlOrigNames_.find(objLower);
                    std::string weVarName = (itOrig != knownWithEventsCtrlOrigNames_.end()) ? itOrig->second : objLower;
                    lastExpr_ = readFn + "(" + weVarName + ")  /* WithEvents ctrl */";
                    return;
                }
            }
            // Fix 161f-extlist: `lv.hWnd` / `lv.View` —— lv 是**形参/局部持有的
            // ListView** (`Sub RefillList(lv As ListView)`)。C 侧槽变量本身就是 HWND,
            // 与设计期控件名 (knownFormControls_ + vb6_hwnd_<名>) 拼法不同:
            // 这里直接用裸槽名当 hwnd 实参, 不发 vb6_hwnd_ 前缀。
            // 不认这条就落 COM 晚绑定 `vb6_ComGetProp((*lv), L"hWnd")` —— 拿
            // vb6_ComIface_IListView* 当 IDispatch 用 (extlist CStopWatch/LVSortK 实测:
            // hWnd 读到 Empty ⇒ 后续 SendMessage 全打 0)。
            if (listViewSlotVars_.count(objLower)
                && !knownFormControls_.count(objLower)) {
                std::string readFnLv = getControlPropReadFn(FrmControlType::ListView, node.memberName);
                if (!readFnLv.empty()) {
                    // 形参/局部 `lv As ListView` 在 C 侧是 `vb6_ComIface_IListView**`
                    // (调用点传的是 `&vb6_hwnd_ListView1` —— **槽地址**, 不是 HWND)。
                    // 早先直接交 `(void*)lv` 会让 vb6_GetControlHwnd 拿到槽地址、
                    // IsWindow/OcxHost 双失败 → 回 NULL, SendMessage(NULL,…) 静默无效
                    // (LVStyles 的 FullRowSelect/GridLines 勾选全部不生效就是这个)。
                    // 解引用一次拿到的才是槽里的那个句柄/控件对象。
                    lastExpr_ = readFnLv + "((void*)(*(void**)" + objLower + "))  /* ListView slot param */";
                    return;
                }
            }
            // P7.5: 非数组控件属性读取
            auto itCtrl = knownFormControls_.find(objLower);
            if (itCtrl != knownFormControls_.end()) {
                // Fix 112: 工程内 UserControl 子控件 → 类成员直接调用.
                // `ucChartBar1.AddSerie(Value)` 此前落 COM 晚绑定
                // `vb6_ComCall(vb6_hwnd_ucChartBar1, L"AddSerie", ...)`, 而 HWND 不是
                // IDispatch. 这里按 .ctl 模块解析成员, this 取宿主窗口的实例.
                auto itUC = knownUserControlCtrlVars_.find(objLower);
                if (itUC != knownUserControlCtrlVars_.end()) {
                    // 账 #191: 这段整体抽到 CCodeGen::emitUcInstanceMemberExpr —— 控件数组的元素
                    // (`ucChartBar1(i).AddSerie ...`) 要走同一个出口，不能各抄一份。
                    if (emitUcInstanceMemberExpr(itUC->second, node.memberName,
                                                makeCtrlHwndArg(objLower, itCtrl->second))) {
                        return;
                    }
                }
                // 账 #189: 数组整体成员先判 (Count 以前不在这里 ⇒ 掉进 COM 兜底拿
                // vb6_hwnd_<数组名>，C2065)。这三条**永远不是**控件属性, 所以放在 readFn 之前。
                if (knownControlArrays_.count(objLower)) {
                    std::string metaExpr = ctrlArrayMetaMemberExpr(objIdent.name, memLower);
                    if (!metaExpr.empty()) {
                        lastExpr_ = metaExpr;
                        return;
                    }
                }
                std::string readFn = getControlPropReadFn(itCtrl->second, node.memberName);
                if (!readFn.empty()) {
                    lastExpr_ = readFn + "(" + makeCtrlHwndArg(objLower, itCtrl->second) + ")  /* ctrl prop read */";
                    return;
                }
                                // P7.9: WebBrowser method access (Navigate/GoBack/GoForward/Refresh)
                if (itCtrl->second == FrmControlType::WebBrowser) {
                    std::string memLower = node.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "navigate" || memLower == "goback" || memLower == "goforward" || memLower == "refresh") {
                        // Set marker for IndexOrCallExpr to handle
                        comObjExpr_ = objLower;  // Store lowercase control name
                        comMemberName_ = memLower;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = objLower;  // Placeholder expression
                        return;
                    }
                }
                // P13.3: ListBox/ComboBox method access (AddItem/RemoveItem/Clear/List)
                // C29-1b: 文件系统三控件本质就是这两类窗口 (Drive=组合框、Dir/File=列表框),
                // 可索引属性 `Dir1.List(i)` 与 `File1.Clear` 之类走完全相同的一条路。
                if (itCtrl->second == FrmControlType::ListBox || itCtrl->second == FrmControlType::ComboBox
                    || itCtrl->second == FrmControlType::DirListBox
                    || itCtrl->second == FrmControlType::FileListBox
                    || itCtrl->second == FrmControlType::DriveListBox) {
                    std::string memLower = node.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "additem" || memLower == "removeitem" || memLower == "clear" || memLower == "list") {
                        comObjExpr_ = objLower;
                        comMemberName_ = memLower;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = objLower;
                        return;
                    }
                }
                // D6 / C29-9: CommonDialog 的六个 Show* —— 打标给
                // cgen_expr_call_callee_withm.inc 消费（形状同 PictureBox.Print/Cls 那一刀：
                // comObjExpr_ 存**小写控件名**，消费侧查 knownFormControls_ 拿类型后发
                // vb6_CdShow*(hwnd)）。不这么做就会落到下面 Fix 023e/089d 那条通用兜底，
                // 编成运行期 no-op 的 vb6_ComCall(hwnd, L"ShowOpen") —— 正是本批要拆的东西。
                if (itCtrl->second == FrmControlType::CommonDialog) {
                    std::string memLower = node.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "showopen" || memLower == "showsave" || memLower == "showcolor"
                        || memLower == "showfont" || memLower == "showprinter" || memLower == "showabout") {
                        comObjExpr_ = objLower;
                        comMemberName_ = memLower;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = objLower;
                        return;
                    }
                }
                // C29-RT-c: RichTextBox 的 LoadFile / SaveFile / Find —— 打标给
                // cgen_expr_call_callee_withm.inc 消费（形状同 CommonDialog.Show* 那一刀：
                // comObjExpr_ 存**小写控件名**，消费侧查 knownFormControls_ 拿类型后发 vb6_RTB_*）。
                // 少了这一刀就落到下面的通用兜底 ⇒ vb6_ComCall(vb6_hwnd_rt1, L"Find", ...) 一声不响。
                // C29-WS-a/b: Winsock 的方法（Bind / SendData / GetData / PeekData / Close
                // + TCP 那三条 Listen / Accept / Connect）同一族打标。WS-a 那格刻意不发 TCP
                // 三条 —— 那时它们是空函数，发出去就是本线反复踩的"编得过、运行期一声不响"。
                if (itCtrl->second == FrmControlType::Winsock) {
                    std::string wsMemLower = node.memberName;
                    std::transform(wsMemLower.begin(), wsMemLower.end(), wsMemLower.begin(), ::tolower);
                    if (wsMemLower == "bind" || wsMemLower == "senddata"
                        || wsMemLower == "getdata" || wsMemLower == "peekdata"
                        || wsMemLower == "close" || wsMemLower == "listen"
                        || wsMemLower == "connect" || wsMemLower == "accept") {
                        comObjExpr_ = objLower;
                        comMemberName_ = wsMemLower;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = objLower;
                        return;
                    }
                }
                if (itCtrl->second == FrmControlType::RichTextBox) {
                    std::string memLower = node.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    if (memLower == "loadfile" || memLower == "savefile" || memLower == "find"
                        || memLower == "simnotify") {
                        comObjExpr_ = objLower;
                        comMemberName_ = memLower;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = objLower;
                        return;
                    }
                }
                // Fix 185 / 账 #232②: 画布家族（Print / Cls / Line）是**绘制**方法, 不是 COM 成员。
                // 必须落在下面 Fix 023e/089d 兜底**之前**: 兜底把 comObjExpr_ 设成
                // HWND 表达式(:296), 调用侧的裸名码头就拿不到控件类型了 —— 今天
                // "Picture2.Print \"Drag/drop me\"" 编成
                // vb6_ComCall(vb6_hwnd_Picture2, L"Print", …), 而控件 HWND 不是真的
                // IDispatch*, 运行期静默 no-op, 那个框一直是空白。
                // 账 #221 起名字出自 controlCanvasMethod 这一张表（cls / print / line 三档），
                // 这里不再各自列名字 —— 表加一档，两条码头与这一处打标记同步长。
                if (itCtrl->second == FrmControlType::PictureBox
                    && !controlCanvasMethod(itCtrl->second, memLower).empty()) {
                    comObjExpr_ = objLower;  // 小写控件名, 与 WebBrowser/ListBox 块同构
                    comMemberName_ = memLower;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = objLower;
                    return;
                }
                // ActiveX控件 (ImageList等): 属性访问走COM后期绑定
                // 合并(P20-40 + C29-9): **无窗口控件只剩 ImageList / Toolbar**。
                // StatusBar (msctls_status32) 与 CommonDialog (VB6_COMMONDIALOG 属性宿主)
                // 都是真窗口 ⇒ 走下面通用控件分支拿 vb6_hwnd_X; 归到 vb6_com_X 家族会生成
                // vb6_ComGetObjectProp(vb6_com_X, …) 而那个变量并不存在 (C2065)。
                // C29-5a: Toolbar 摘出 —— 它有真窗口了，属性读写走 cgen_util_ctrl 那张表，
                // 未登记的成员才落到下面那条通用 HWND 分支。
                if (itCtrl->second == FrmControlType::ImageList) {
                    std::string memLower = node.memberName;
                    std::transform(memLower.begin(), memLower.end(), memLower.begin(), ::tolower);
                    std::string ctrlOrigName = knownFormControlOriginalNames_.count(objLower) ?
                        knownFormControlOriginalNames_[objLower] : objIdent.name;
                    comObjExpr_ = "vb6_com_" + cIdent(ctrlOrigName);
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = comObjExpr_;  // IDispatch* expression
                    return;
                }
                // Fix 023e/089d: 控件 readFn 为空 (未知属性/方法如 Form.ScaleWidth,
                // Move/Refresh/Align等) 走 COM dispatch on control HWND, 避免落入
                // warn-and-fall-through 后由通用 fallback 先做默认属性展开再拼
                // ".Member" → C2224 (vb6_GetControlText(...) .Move / .Align).
                // Fix 089d 将 Form 分支扩展为所有非 Menu 控件 (FLogs List1.Move、
                // FLayer LContent.Move、FToastDrawer Picture1.Align 等).
                // 注: 与上面 MeExpr 分支一致, 这是编译 stub; 控件 HWND 不是真正的
                // IDispatch*, 运行期语义由真实 VB6 runtime 提供.
                if (itCtrl->second != FrmControlType::Menu) {
                    std::string ctrlHwnd = makeCtrlHwndArg(objLower, itCtrl->second);
                    comObjExpr_ = ctrlHwnd;
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = ctrlHwnd;  // void* 表达式 (control HWND)
                    return;
                }
                diag_.warn(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                    std::string("P7.5: Unknown control property '") + objIdent.name + "." + node.memberName +
                    "' for control type, generating struct field access (may not compile)");
            }
        }
