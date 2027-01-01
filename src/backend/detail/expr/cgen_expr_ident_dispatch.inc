// cgen_expr_ident_dispatch.inc - visit(IdentifierExpr&) 函数体片段：标识符分派与 VB6 内建常量
// 由 src/backend/expr/cgen_expr_ident.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 13~233 行，逐行未改。

    // 查找符号确定类型
    std::string cName = cIdent(node.name);

    // 内置对象特殊处理
    std::string lower = node.name;
    std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);

    if (lower == "me") {
        // Same logic as MeExpr: form→hwnd, class→me, else→error
        if (isClassModule_) {
            lastExpr_ = "me";
        } else if (isFormModule_ && !knownFormName_.empty()) {
            auto it = knownFormControlOriginalNames_.find(knownFormName_);
            if (it != knownFormControlOriginalNames_.end()) {
                lastExpr_ = "vb6_hwnd_" + cIdent(it->second);
            } else {
                lastExpr_ = "vb6_hwnd_" + moduleName_;
            }
        } else {
            lastExpr_ = "vb6_Me";  // should not happen (semantic error caught)
        }
        return;
    }

    // Fix 010c: VB6全局Err对象 — 不能用me->ERR访问
    // Err是全局内置对象, 不是类成员
    if (lower == "err") {
        // Err 的默认属性是 Number: `Err = 0` / `If Err Then` 都应读写错误号,
        // 否则会编译成恒真的 `(void*)0 == 0`(实测 BalloonTooltips 的
        // ToolTipExists 因此恒返回 True, tooltip 永不创建)。
        lastExpr_ = "vb6_ErrNumber()";  // Err.Number; 属性访问仍由 MemberAccessExpr 处理
        return;
    }

    // Fix 086 / 第387格: VB6 全局 App 对象作为值 (`Set HostApp = App`)。
    // 以前这里发 `(void*)0` —— 变量拿到 Nothing，`HostApp.Major` 当场 91
    // (VBMAN 的 Common.Version 就死在那一句)。现在给 RTL 的单例 IDispatch;
    // 属性/方法访问仍由 MemberAccessExpr 的 App 分支静态折叠 (零回归)。
    if (lower == "app") {
        lastExpr_ = "vb6_App_Object()";
        return;
    }

    // Clipboard 全局对象的裸值 (`Set o = Clipboard`)：进程级单例 IDispatch，
    // 成员访问仍由 MemberAccessExpr 的 Clipboard 分支静态折叠。
    if (lower == "clipboard") {
        lastExpr_ = "vb6_Clipboard_Object()";
        return;
    }

    // Fix 161: 裸 Console 内置全局对象 (对齐 twinBASIC)。成员 (.WriteLine/
    // .Write/.ReadLine/.ReadKey/.Read) 由 MemberAccessExpr 的 Console 分支处理;
    // 裸名本身极少单独使用, 给个哨兵值避免落到未定义标识符。
    if (lower == "console") {
        lastExpr_ = "(void*)0";
        return;
    }

    // Task #39: 裸 Printer / Printers 内置全局对象。
    // cDlg.cls ShowFont: `If Not Printer Is Nothing Then ... tChooseFont.hDC =
    // Printer.hDC`; IsPrinter: `For Each iPrn In Printers` — 必须在符号解析
    // (ident_symbol 的 me-> 字段规则) 之前拦截, 否则类模块内裸名被当类字段
    // (me->Printer → C2039 "Printer 不是 vb6_cls_cDlg 成员") / 裸 Printers
    // → C2065。Printer → RTL DC 哨兵 (无打印机为 NULL, `Is Nothing` 判真);
    // Printers → 空 RTL Collection (vb6_ForEach_Init 原生支持)。
    // 成员访问 (.hDC/.Print 等) 由 MemberAccessExpr 的 Printer 分支处理。
    if (lower == "printer") {
        lastExpr_ = "vb6_Printer_Object()";
        return;
    }
    if (lower == "printers") {
        lastExpr_ = "vb6_Printers_Collection()";
        return;
    }
    // b990: bare Licenses object (VBGlobal.Licenses / VB.Licenses) -> RTL IDispatch
    // singleton (Count/Item/Add/Remove/Clear; LicenseInfo items carry ProgId/LicenseKey).
    if (lower == "licenses" && !knownLocalVars_.count("licenses")
        && !knownVariantVars_.count("licenses") && !knownObjectVars_.count("licenses")) {
        lastExpr_ = "vb6_Licenses_Object()";
        return;
    }

    // Fix <vbeclipse>: 裸 Screen 内置全局对象 — 类模块内 (ucPerspective.ctl
    // `Screen.MouseIcon = ...`) 不能被 me->Screen 类字段回退吃掉 (C2039)。
    // 成员访问 (.Width/.MouseIcon/...) 由 MemberAccessExpr 的 Screen 分支处理,
    // 这里只给全局哨兵; Screen.MouseIcon 等未登记成员给可写全局槽语义
    // (RTL vb6_Screen_* 全局, 未建模成员赋值无害)。
    if (lower == "screen") {
        lastExpr_ = "vb6_Screen_Object()";
        return;
    }

    // b984: 裸 `Forms` 值上下文（`If Forms = 1 Then` / `If Forms > 1 Then`）——
    // VB6 Forms 集合的默认成员是 Count；此前落到未定义标识符 `Forms` → C2065。
    // `Forms(i)` 调用由 call_callee_ident 的 Pattern M 先接走（asCallCallee_ 为真），
    // `Forms.Count` 由 member_form_builtin 的 Forms 分支接走；仅未被局部/变量遮蔽时接管。
    if (lower == "forms" && !asCallCallee_
        && !knownLocalVars_.count("forms") && !knownVariantVars_.count("forms")
        && !knownObjectVars_.count("forms") && !knownFormControls_.count("forms")) {
        lastExpr_ = "vb6_Forms_Count()";
        return;
    }

    // Fix <vbeclipse>: 裸 Parent 内建对象 (UserControl 的宿主, VB6 声明 As Object)。
    // 与 Screen/Printer/Err 同口径放在内建对象段 (必须在符号解析之前), 否则
    // ucButton.ctl:74 `Set ParentObject = Parent` 落到未解析兜底 → 裸 `Parent`
    // C2065。成员访问不在这里处理, 各走各自通道:
    //   带括号调用 Parent.EventRaise(a, b) → cgen_expr_call_callee_member.inc
    //     的后期绑定分支 (vb6_ComCall(vb6_UC_ParentObject(), ...));
    //   无括号语句 Parent.Refresh          → 同一分支的零实参形态;
    //   属性写 Parent.Active = True        → cgen_assign_host_pseudo.inc
    //     (vb6_ComSetProp(vb6_UC_ParentObject(), ...));
    //   .hWnd/.Icon.Handle/.Move 链         → cgen_base.cpp 的 fixupUserControlParentChain。
    if (lower == "parent" && isDesignerModule_ && !knownLocalVars_.count(lower)) {
        lastExpr_ = "vb6_UC_ParentObject()";
        return;
    }

    // M22: 检查是否是当前函数名 — VB6语义歧义
    // - 作为IndexOrCallExpr的callee(函数调用) → 返回函数过程名
    // - 作为普通表达式(返回值引用) → 返回返回值变量
    // P6.7: Property Get也使用返回值赋值语义
    //
    // Fix <VBFlexGridDemo/GA 36766856082>: 两边都剥类型后缀再比。
    // Task #40 (40960eb) 给 parseIdentifierOrCall 加了"使用点剥类型后缀"
    // (`Command$` → `Command`), 但过程**声明**侧走的是 parseProcedureDecl, 不在
    // parseVariableDecl 的剥后缀范围内 ⇒ `Public Function Command$()` 的符号名仍带 $。
    // 两侧不一致 ⇒ 本判定失配 (`command` vs `command$`) ⇒ 函数体内对自身函数名的
    // 引用掉过本分支, 落到末尾内置函数表命中 VB6 内置的 Command$ ⇒ 生成 vb6_Command():
    //   · `VarPtr(Command$)` → `&(void*){vb6_Command()}`          → C2102
    //   · `Command$ = LTrim$(Command$)` → `vb6_BSTR_AssignMove(&vb6_Command(), ...)`
    //   · vb6_ret_Command_ 声明了却从未被赋值 ⇒ Command$() 永远返回空 (静默语义错)
    // 剥后缀后两边同为 `command`, 回到"引用函数名=引用返回值槽"的 VB6 语义。
    auto stripSuffixForProcMatch = [](const std::string& s) -> std::string {
        if (!s.empty() && std::string("$&%!#@").find(s.back()) != std::string::npos) {
            return s.substr(0, s.size() - 1);
        }
        return s;
    };
    if (currentProc_ && stripSuffixForProcMatch(lower) == stripSuffixForProcMatch(Symbol::toLower(currentProc_->name))
        && (currentProc_->kind == SymbolKind::Function || currentProc_->kind == SymbolKind::PropertyGet)) {
        if (asCallCallee_) {
            // 在IndexOrCallExpr的callee上下文中, 返回函数名供调用
            lastExpr_ = cProcName(currentProc_->name, currentProc_->access, currentProc_->sourceModule);
        } else {
            // 在普通表达式上下文中, 返回返回值变量(VB6: 引用函数名=引用返回值)
            lastExpr_ = currentReturnVar_;
        }
        return;
    }

    // 内置常量/枚举映射
    if (lower == "vbokonly")       { lastExpr_ = "0"; return; }

    // C30-8: 裸 `Error` —— VB6 的 Error **函数**（无参时返回当前 Err 的描述）。
    // 真实例程实测（江西省医保药品查询系统，7 窗体，5 处）：
    //     MsgBox Error, 16, Err.Number
    // 过去落成 `vb6_MsgBox(Error, …)` → C2065「未声明的标识符」。
    // 注意 `Error 17`（Error **语句**，抛错）是另一种形态，不归本支管；
    // 这里只接表达式语境。`Error` 是 VB6 保留字，不会被用户用作变量名。
    //
    // ⚠ 位置有讲究：static 哨兵 check_builtin_global_objects.ps1 把「内置常量锚点
    // vbokonly **之前**」那段 `if (lower == "x")` 当作「内置全局对象」拦截表，
    // 要求每个名字都在语义层 addObj 里登记。`Error` 是函数、不是全局对象
    // (Err 那一族才是)，放锚点之前会被判成 S1「intercepts bare name error that
    // the semantics list addObj does not register」—— GA 实测红过。
    // 所以它排在常量段之后：既保住拦截，也不混进那张对象表。
    Symbol* errVarSym = nullptr;
    if (lower == "error") {
        errVarSym = symTab_.lookup(node.name);
        if (!errVarSym) errVarSym = symTab_.lookupModule(node.name);
    }
    if (lower == "error" && !knownLocalVars_.count(lower)
        && !knownLongVars_.count(lower) && !knownVariantVars_.count(lower)
        && !knownFormControls_.count(lower)
        && !(errVarSym && errVarSym->kind == SymbolKind::Variable)) {
        // ?11.223 (???????): ??? `Error(n)` ? **??**?????? Err.Description ??
        // ?????????`Error(11)` ?? `vb6_ErrDescription(11)`???????????????
        // callee ??????????????????????
        // CS Internet Tools: `Dim error As Long` / `error = GetAdaptersInfo(...)` —
        // a real local/module variable named error must win over Err.Description.
        lastExpr_ = asCallCallee_ ? "vb6_ErrorFunc()" : "vb6_ErrDescription()";
        return;
    }

    if (lower == "vbcancel")       { lastExpr_ = "2"; return; }
    if (lower == "vbabortretryignore") { lastExpr_ = "2"; return; }
    if (lower == "vbyesnocancel")  { lastExpr_ = "3"; return; }
    if (lower == "vbyesno")        { lastExpr_ = "4"; return; }
    if (lower == "vbretrycancel")  { lastExpr_ = "5"; return; }
    if (lower == "vbcritical")     { lastExpr_ = "16"; return; }
    if (lower == "vbquestion")     { lastExpr_ = "32"; return; }
    if (lower == "vbexclamation")  { lastExpr_ = "48"; return; }
    if (lower == "vbinformation")  { lastExpr_ = "64"; return; }
    if (lower == "vbcrlf")         { lastExpr_ = "vb6_BSTR_FromStr(L\"\\r\\n\")"; return; }
    if (lower == "vblf")           { lastExpr_ = "vb6_BSTR_FromStr(L\"\\n\")"; return; }
    if (lower == "vbcr")           { lastExpr_ = "vb6_BSTR_FromStr(L\"\\r\")"; return; }
    if (lower == "vbtab")          { lastExpr_ = "vb6_BSTR_FromStr(L\"\\t\")"; return; }
    // Fix 086: 补齐缺失的VB6内建常量 (ToolsJsonVba/cShadow/pvSubClass 等引用)
    if (lower == "vbback")         { lastExpr_ = "vb6_BSTR_FromStr(L\"\\b\")"; return; }
    if (lower == "vbformfeed")     { lastExpr_ = "vb6_BSTR_FromStr(L\"\\f\")"; return; }
    if (lower == "vbverticaltab")  { lastExpr_ = "vb6_BSTR_FromStr(L\"\\v\")"; return; }
    if (lower == "vbnewline")      { lastExpr_ = "vb6_BSTR_FromStr(L\"\\r\\n\")"; return; }
    // vbNullString 是**空指针** BSTR (不是零长 BSTR): StrPtr(vbNullString)=0,
    // 而 StrPtr("")!=0 —— 与 vb6rtl_compat.c 的 vb6_StrPtr 口径配套,
    // 也是 defaultValue(String) 改发 NULL 的同一刀 (BalloonTooltips 家族)。
    if (lower == "vbnullstring")   { lastExpr_ = "NULL"; return; }
    // vbempty is VarType constant 0, NOT vb6_VariantEmpty() — fixed in 010q
    if (lower == "vbnothing")      { lastExpr_ = "NULL"; return; }
    if (lower == "vbtrue")         { lastExpr_ = "(-1)"; return; }
    if (lower == "vbfalse")        { lastExpr_ = "0"; return; }
    // 账 #218 第三刀: 纯数值型的内在常量一律不在这里逐名折叠了 —— 名字与值都在
    // src/semantics/builtin/builtin_consts.inc 那张表里，由下面的符号表路径交出。
    // 上面剩下的两批各有理由：交出 BSTR/NULL 表达式的几只（本表只存整数），
    // 以及「表里已有、发码仍折叠」的存量（由 check_builtin_const_authority.ps1 按棘轮钉住）。
    // Fix 010q: VarType constants
    if (lower == "vbempty")        { lastExpr_ = "0"; return; }
    if (lower == "vbnull")         { lastExpr_ = "1"; return; }
    if (lower == "vbinteger")      { lastExpr_ = "2"; return; }
    if (lower == "vblong")         { lastExpr_ = "3"; return; }
    if (lower == "vbsingle")       { lastExpr_ = "4"; return; }
    if (lower == "vbdouble")       { lastExpr_ = "5"; return; }
    if (lower == "vbcurrency")     { lastExpr_ = "6"; return; }
    if (lower == "vbdate")         { lastExpr_ = "7"; return; }
    if (lower == "vbstring")       { lastExpr_ = "8"; return; }
    if (lower == "vbobject")       { lastExpr_ = "9"; return; }
    if (lower == "vberror")        { lastExpr_ = "10"; return; }
    if (lower == "vbboolean")      { lastExpr_ = "11"; return; }
    if (lower == "vbvariant")      { lastExpr_ = "12"; return; }
    if (lower == "vbdataobject")   { lastExpr_ = "13"; return; }
    if (lower == "vbdecimal")      { lastExpr_ = "14"; return; }
    if (lower == "vbbyte")         { lastExpr_ = "17"; return; }
    if (lower == "vbarray")        { lastExpr_ = "8192"; return; }
    if (lower == "vbuserdefinedtype") { lastExpr_ = "36"; return; }

    // Fix 010q: StrConv constants
    if (lower == "vbunicode")      { lastExpr_ = "64"; return; }
    if (lower == "vbfromunicode")  { lastExpr_ = "128"; return; }
    if (lower == "vbuppercase")    { lastExpr_ = "1"; return; }
    if (lower == "vblowercase")    { lastExpr_ = "2"; return; }
    if (lower == "vbpropercase")   { lastExpr_ = "3"; return; }
    if (lower == "vbwide")         { lastExpr_ = "4"; return; }
    if (lower == "vbnarrow")       { lastExpr_ = "8"; return; }
    if (lower == "vbkatakana")    { lastExpr_ = "16"; return; }
    if (lower == "vbhiragana")     { lastExpr_ = "32"; return; }

    // Fix 010q: CompareMethod constants
    if (lower == "vbbinarycompare")  { lastExpr_ = "0"; return; }
    if (lower == "vbtextcompare")    { lastExpr_ = "1"; return; }
    if (lower == "vbdatabasecompare") { lastExpr_ = "2"; return; }

    // Fix 010q: Misc VB6 constants
    if (lower == "vbobjecterror")  { lastExpr_ = "(-2147221504)"; return; }  // &H800A0000
    // Chr$(0) = **一枚 NUL 字符**的串 (Len=1), 不是空串 —— 老写法交 Empty 会把
    // `s & vbNullChar` 的终止符吃掉 (Builds/ListView 的 LVN_GETDISPINFO 回调靠它给
    // pszText 落 NUL; 少了就是「正确文字 + 后接乱码」)。走定长构造保住内嵌 NUL。
    if (lower == "vbnullchar")     { lastExpr_ = "vb6_BSTR_FromStrN(L\"\\000\", 1)"; return; }
    if (lower == "vbobject")       { lastExpr_ = "9"; return; }  // already above but dedup-safe
    if (lower == "vbfirstjan1")    { lastExpr_ = "1"; return; }
    if (lower == "vbfirstfourdays") { lastExpr_ = "2"; return; }
    if (lower == "vbfirstfullweek") { lastExpr_ = "3"; return; }
    if (lower == "vbusesystemdayofweek") { lastExpr_ = "0"; return; }
    if (lower == "vbsunday")       { lastExpr_ = "1"; return; }
    if (lower == "vbmonday")       { lastExpr_ = "2"; return; }
    if (lower == "vbtuesday")      { lastExpr_ = "3"; return; }
    if (lower == "vbwednesday")    { lastExpr_ = "4"; return; }
    if (lower == "vbthursday")     { lastExpr_ = "5"; return; }
    if (lower == "vbfriday")       { lastExpr_ = "6"; return; }
    if (lower == "vbsaturday")     { lastExpr_ = "7"; return; }
    if (lower == "vbusesystemdayofweek") { lastExpr_ = "0"; return; }

    // 先查符号表: 如果有用户定义的同名符号(变量/过程/常量等), 优先使用
    // 这避免了用户变量名与内置函数名冲突的问题 (如 Dim v As Long vs Val()函数)
    // 同时使用currentProc_->params来判断ByRef参数(比符号表查找更可靠)
    Symbol* foundSym = symTab_.lookup(node.name);
    Symbol* modSym = symTab_.lookupModule(node.name);

    // ByRef参数: 最优先检查 (通过currentProc_->params, 不依赖符号表作用域)
    if (currentProc_) {
        for (auto& param : currentProc_->P().params) {
            if (Symbol::toLower(param.name) == lower) {
                if (param.isParamArray) {
                    // P14.1.5: ParamArray is SAFEARRAY*, no dereference needed
                    lastExpr_ = cName;
                } else if (!param.isByVal) {
                    // Fix 010r-6 rev2: ByRef array parameters are vb6_SafeArray1D**,
                    // need dereference to get the actual pointer value (*name)
                    if (static_cast<uint16_t>(param.type) & static_cast<uint16_t>(Vb6Type::Array)) {
                        lastExpr_ = "(*" + cName + ")";
                    } else {
                        lastExpr_ = "(*" + cName + ")";
                    }
                } else {
                    lastExpr_ = cName;
                }
                return;
            }
        }
    }

    // Fix 010r-12c + 010r-16b: 局部变量必须遮蔽跨模块外部符号 + 同模块的 Function/Property
    // codegen期间 symTab_.current_ 处于模块作用域(语义分析已完成),
    // lookup()会找到模块级 Public/Private Sub/Function/Property. 如果局部Dim变量
    // 与这些符号同名, VB6 作用域语义规定局部变量优先 (局部 > 模块 > 跨模块).
    // 注意: 自引用(过程内引用自身函数名作为返回值)已在上方 line 181-191 处理,
    // 此处的局部变量一定不是当前过程的自引用.
    if (knownLocalVars_.count(lower)) {
        // Dim As New 自动实例化守卫 (与下方Variable块的逻辑一致)
        auto itNew = knownNewVars_.find(lower);
        if (itNew != knownNewVars_.end()) {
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
