// cgen_expr_member_precheck.inc - 函数体片段：前置分派 —— AddressOf 模块限定函数 / Err·内建对象 / 控件数组 / 内置对象方法
// 由 src/backend/expr/cgen_expr_member.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 13~131 行，逐行未改。

    // Fix <vbeclipse>: UserControl.Controls 集合 (裸 `Controls.Item(k)` / `.Add(...)`
    // / For Each 形态的 `.Count`) —— 必须在一切类感知解析之前拦截, 否则工程里
    // 恰好有同名方法的类 (List.Item / List.Remove / List.Add) 会把成员抢挂过去,
    // 接收者被首参顶掉 (ucPerspective 实测: Controls.Item(p) → vb6_List_Item((*p)))。
    // rev14: RTL 侧 vb6_UC_Controls() 已返回真实的控件集合单例 (按当前 UC 实例回落),
    // 不再用恒 NULL 的 vb6_UserControl_Controls —— 后者使 `Set x = Controls.Item(...)`
    // 恒为 NULL, ucFolder_AddView(NULL) 解引用即 0xC0000005。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "controls") {
        comObjExpr_ = "(void*)vb6_UC_Controls()";
        comMemberName_ = node.memberName;
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = "(void*)vb6_UC_Controls()";
        return;
    }
    // PD: `.ctl` 里的**显式限定** `UserControl.Controls(...)` —— 与上面裸 `Controls(...)`
    // 同义。二十枚控件的 IsChildInControlArray 都是这一句
    // (`Not UserControl.Controls(ctlChild.Name) Is ctlChild`)。此前落 M22 宿主伪对象
    // 兜底，先拼出未声明的 `vb6_UserControl_Controls`，再被调用侧追加实参 ⇒
    // cl C2063 "not a function"（整编 pdResize.c:277）。这里折成集合单例 + 默认成员 Item，
    // 调用侧在 cgen_expr_call_com_bind.inc 的 UC-Control 那一格消费。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "usercontrol"
        && Symbol::toLower(node.memberName) == "controls") {
        comObjExpr_ = "(void*)vb6_UC_Controls()";
        comMemberName_ = "Item";
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = comObjExpr_;
        return;
    }
    // PD: `UserControl.<设计期子控件>.<成员>` —— pdResize.ctl:733/734/736/737 的
    // `UserControl.cmbWidthUnit.ListIndex = ...`。此前 M22 把接收者拼成
    // `vb6_UserControl_cmbWidthUnit`（RTL 无此符号 ⇒ C2065, 整编 pdResize.c 799-803），
    // 而裸写 `cmbWidthUnit.ListIndex` 那条路本来就会发 COM SetProp。这里只把接收者换成
    // 与裸名相同的控件槽，成员读写继续走外层已有路径。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "usercontrol") {
        const std::string childLower = Symbol::toLower(node.memberName);
        auto itChild = knownFormControls_.find(childLower);
        if (itChild != knownFormControls_.end()) {
            lastExpr_ = makeCtrlHwndArg(childLower, itChild->second);
            return;
        }
    }
    // PD-Parent: .ctl 里的裸 `Parent.Controls` —— VB6 的 `Parent` 是宿主容器对象，
    // `.Controls` 就是**父容器的**控件集合（与 UserControl.ParentControls 同一件事，
    // 同一枚码头 vb6_UC_ParentControls）。PhotoDemon pdCommandBar.ctl 7 处
    // `For Each eControl In Parent.Controls`；此前通用路径把裸 `Parent` 拼成
    // `vb6_Parent_Controls`（未声明符号）并配一条假 VB3001。
    // 放在裸 `Controls` 那一支之后、其余类感知解析之前，理由与它相同。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "parent"
        && Symbol::toLower(node.memberName) == "controls") {
        // 与限定写法同形：交出那枚已同步的兼容全局（host init 里 vb6_uc_syncParentControls
        // 每轮同步），For Each 发 `vb6_ForEach_Init(vb6_UserControl_ParentControls)`，
        // `.Count` 一类链式成员由 generic_access 的 ParentControls 那一支换真实访问器。
        // 不立 COM 标记 —— 集合对象已就绪，再解一层会发出 `...ComGetObjectProp(…, L"Controls")`。
        isComMarker_ = false;
        lastExpr_ = "vb6_UserControl_ParentControls";
        return;
    }
    // PD-Parent 语义刀: .ctl 里裸 `Parent` 的**其余成员** (`Parent.Name` /
    // `Parent.Caption` / `Parent.BackColor` / `Parent.hWnd` …)。
    // VB6 里 `Parent` 的静态类型是 **Object**(晚绑定), 且真值是**顶层窗体对象** ——
    // 不是"直接父容器"(那是 `Container`), 也不是 UC 窗口。RTL 那枚
    // vb6_UC_ParentObject() 交的正是这个口径(GA_ROOT), 宿主模型按名答属性。
    // 不立这一支的话, 通用路径会把这句当"模块名限定符"拼成 `vb6_Parent_Name`
    // (RTL 里没有这枚符号 ⇒ C2065), 与 `Parent.Controls` 修前同病。
    // 放在 `Parent.Controls` 之后: 集合那一支交的是已同步的兼容全局, 不能再解一层。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::IdentifierExpr
        && Symbol::toLower(static_cast<IdentifierExpr&>(*node.object).name) == "parent") {
        comObjExpr_ = "(void*)vb6_UC_ParentObject()";
        comMemberName_ = node.memberName;
        isComMarker_ = true;
        isEarlyBoundCom_ = false;
        earlyBoundSym_ = nullptr;
        lastExpr_ = "(void*)vb6_UC_ParentObject()";
        return;
    }
    // Fix 255: 上一支的**限定写法** —— `PropertyPage.Controls.Add(...)` /
    // `UserControl.Controls.Item(k)`. 上面的判据要求 node.object 是裸 `Controls`
    // 标识符, 而这里 node.object 是 MemberAccessExpr(`PropertyPage`.`Controls`),
    // 于是整句落到"宿主伪对象 + 成员"那条兜底: 先按 v6_<对象>_<成员> 拼出
    // `vb6_PropertyPage_Controls` (RTL 里没有这枚 ⇒ C2065), 再把 `.Add(...)` 挂在
    // 一个 void* 上 ⇒ C2224 "左侧必须具有结构/联合类型" (ComCtlsDemo
    // PPTextBoxWText.pag 的 PropertyPage_Initialize, PPTextBoxWText.c:17 两条)。
    // 表里 `PropertyPage/controls` 那一行本来就写着 HPF_CHANNEL = vb6_UC_Controls
    // (账 #278 §B105: 恒 NULL 的空桩"从来不该被发码", 真实答复是 vb6_UC_Controls()),
    // 这里只是让**限定形式**也问同一句 —— 不再自己拼一个未声明的符号名。
    if (isDesignerModule_ && node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& midHp = static_cast<MemberAccessExpr&>(*node.object);
        if (midHp.object && midHp.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string hostNameHp = Symbol::toLower(
                static_cast<IdentifierExpr&>(*midHp.object).name);
            std::string chanDockHp;
            // 限定写法 `UserControl.Parent.<成员>`：与上面裸 `Parent.<成员>` 同一口径。
            // `Parent` 的静态类型是 Object(晚绑定)，真值是顶层窗体；成员由宿主模型按名答。
            // 以前这一形落到通用路径，发成 `vb6_UC_ParentObject().Visible`（对 void* 取
            // 字段，C2224；整编 pdCommandBar.c / pdCommandBarMini.c 6 条）。
            //
            // 例外：hWnd / Icon / Move / BackColor 这四档在 cgen_base.cpp 的
            // fixupUserControlParentChain 里已有**专用通道**（vb6_UC_ParentHwnd /
            // vb6_UC_ParentIconHandle / vb6_UC_ParentMove / vb6_Ambient_BackColor，
            // 都是编译期直答，一处比 COM 派发少两次虚调用，且父窗体未必是 IDispatch）。
            // 那一层是**写出前**的文本改写，走的仍是 `vb6_UserControl_Parent.<成员>`
            // 这个中间符号；这里一旦先拦截成 `vb6_UC_ParentObject()`，它就匹配不上了
            // （czUI 5 行 / ucTreeView 1 行 / ve_units 1 行实测回退）。故这四档不拦。
            const std::string parentMemberHp = Symbol::toLower(node.memberName);
            const bool parentDedicatedHp =
                parentMemberHp == "hwnd" || parentMemberHp == "icon"
                || parentMemberHp == "move" || parentMemberHp == "backcolor";
            if (hostNameHp == "usercontrol"
                && Symbol::toLower(midHp.memberName) == "parent"
                && !parentDedicatedHp
                && !knownLocalVars_.count("parent")) {
                comObjExpr_ = "(void*)vb6_UC_ParentObject()";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = comObjExpr_;
                return;
            }
            if (hostNameHp == "usercontrol"
                && Symbol::toLower(midHp.memberName) == "ambient"
                && !knownLocalVars_.count("ambient")) {
                // `UserControl.Ambient.<成员>` 折到环境全局 (vb6_Ambient_*),
                // 此前发 `vb6_UserControl_Ambient.<成员>` (C2039: 结构体无此字段).
                const std::string ambSymHp = hostPseudoRtlSymbol("Ambient", node.memberName);
                if (!ambSymHp.empty()) {
                    lastExpr_ = ambSymHp;
                    return;
                }
            }
            if (hostPseudoIsObject(hostNameHp)
                && hostPseudoChannel(hostNameHp, midHp.memberName, chanDockHp)) {
                comObjExpr_ = "(void*)" + chanDockHp + "()";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = comObjExpr_;
                return;
            }
            // PD: `UserControl.<设计期子控件>.<成员>` —— pdResize.ctl:733/734/736/737
            // 的 `UserControl.cmbWidthUnit.ListIndex = ...`。内层接收者已在上面的分支
            // 折成控件槽，但外层若继续走 generic 就会发成
            // `vb6_hwnd_cmbWidthUnit.ListIndex = 3`（对 void* 取成员，C2224；
            // 整编 pdResize.c 799-803）。裸写 `cmbResolution.ListIndex` 那条路本来
            // 就是"控件槽 + COM 成员读写"，这里让限定写法立同一枚标记。
            if (hostNameHp == "usercontrol") {
                const std::string childLowerHp = Symbol::toLower(midHp.memberName);
                auto itCtlHp = knownFormControls_.find(childLowerHp);
                if (itCtlHp != knownFormControls_.end()) {
                    comObjExpr_ = makeCtrlHwndArg(childLowerHp, itCtlHp->second);
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = comObjExpr_;
                    return;
                }
            }
        }
    }
    // Fix 086: AddressOf 模块限定函数 (AddressOf ToolsTlsThunks.pvCallCollectionItem)
    // — 解析器将 `ToolsTlsThunks.pvCallCollectionItem` 交给 AddressOfExpr(仅取
    // object名) + 外层MemberAccessExpr(成员名). 此前生成非法的
    // (void*)vb6_<mod>_<mod>.<member> (C2065). 在此合成为真正的函数指针.
    if (node.object && node.object->kind == ASTNodeKind::AddressOfExpr) {
        auto& ao86 = static_cast<AddressOfExpr&>(*node.object);
        (void)ao86;
        std::string fnName86 = node.memberName;
        Symbol* fnSym86 = symTab_.lookupModule(fnName86);
        if (!fnSym86) fnSym86 = symTab_.lookup(fnName86);
        if (fnSym86 && (fnSym86->kind == SymbolKind::Sub || fnSym86->kind == SymbolKind::Function)) {
            // 账 #184: 被取址过的过程交**桩**地址 (与 visit(AddressOfExpr) 同一处口径)
            lastExpr_ = "(void*)" + addressOfTargetCName(fnSym86,
                cProcName(fnName86, fnSym86->access,
                          fnSym86->isExternal ? fnSym86->sourceModule : ""));
        } else {
            lastExpr_ = "(void*)" + addressOfTargetCName(fnSym86,
                                                         cProcName(fnName86, AccessLevel::Private));
        }
        return;
    }
    // ============================================================
    // P20-44: OLE 拖放的 **DataObject 形参**成员 —— `Data.GetText` / `Data.GetFileCount`。
    // 处理器形参 `void** Data` 不是 IDispatch, 掉 COM 派发运行期必崩 (实测 0xC0000005)。
    // **必须放在 visit(MemberAccessExpr&) 的最前面**: DataObject 是 COM 类, 走到
    // form_builtin / generic_access / resolveComValue / resolveComMarkerForPack
    // 任何一条都会发 ComGetStringProp (实测三条路都拦过、全被更早的分支抢走)。
    // 判据是 dataObjectParams_ (cgen_decl_func.cpp 注册参数时收的), **不能查 symTab_**
    // —— codegen 生成处理器体时形参不在符号表 (实测 lookup found=0)。
    // DataObject 指针 = *Data, 所以 RTL 调用首参是 `(void*)(*Data)`。
    // ============================================================
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        auto& ddObj44 = static_cast<IdentifierExpr&>(*node.object);
        std::string ddLower44 = Symbol::toLower(ddObj44.name);
        auto* ddSym44 = symTab_.lookup(ddLower44);
        if (dataObjectParams_.count(ddLower44)) {
            std::string memDD44 = Symbol::toLower(node.memberName);
            std::string ddArg44 = dataObjectArgExpr(ddObj44.name);
            if (memDD44 == "gettext")      { lastExpr_ = "vb6_oleDD_GetText(" + ddArg44 + ")"; return; }
            if (memDD44 == "getfilecount") { lastExpr_ = "vb6_oleDD_GetFileCount(" + ddArg44 + ")"; return; }
            // Data.Files (非调用形态, 后面跟 .Count): 留尾部注释标记, 外层 MemberAccess
            // 的 generic path 消费它 (搜 oleDD-files)。
            if (memDD44 == "files")        { lastExpr_ = ddArg44 + " /* oleDD-files */"; return; }
        }
        // ---- P20-44: 控件的 OLEDrag 方法 (无实参形态) ----
        // 语句 `X.OLEDrag` 的 callee 求值会走到这里 (visit 最前), 比 com_bind 的
        // "无参数 → ComCall" 分支早。实参形态 (allowedEffects) 走 call_callee_member。
        auto itCtlDDp = knownFormControls_.find(ddLower44);
        if (itCtlDDp != knownFormControls_.end()
            && Symbol::toLower(node.memberName) == "oledrag") {
            std::string hwndDDp = makeCtrlHwndArg(ddLower44, itCtlDDp->second);
            static const char* ddSrcEvP[4] = { "_OLEStartDrag", "_OLESetData",
                                               "_OLEGiveFeedback", "_OLECompleteDrag" };
            std::string regDDp;
            for (int ddK = 0; ddK < 4; ddK++) {
                auto* ddSym = symTab_.lookup(ddObj44.name + ddSrcEvP[ddK]);
                if (!ddSym) continue;
                std::string ddFn = cProcName(ddSym->name, AccessLevel::Private);
                regDDp += "  { extern void " + ddFn + "(); vb6_OLEDrop_SetHandler("
                        + hwndDDp + ", " + std::to_string(ddK + 2) + ", (void*)" + ddFn + "); }\n";
            }
            lastExpr_ = (std::string)"{ void* ddObj44 = (void*)vb6_oleDD_MakeDataObject("
                      "vb6_GetControlText(" + hwndDDp + "), NULL, 0);\n"
                      + regDDp
                      + "  vb6_OLEDrag_Start((void*)" + hwndDDp + ", ddObj44, 3); }";
            return;
        }
    }

    // Fix 010k: Err/builtin object member access — check FIRST before anything else
    // This must be at the very top to avoid any other code path consuming the node
    // Fix 214: 接收者名的两种写法 —— 裸标识符 (`Err.Number` / `VBA.Beep`), 或 VB6 的
    // `VBA.Interaction.<成员>` 两段式。VB6 把 Beep / Shell / AppActivate / CreateObject /
    // MsgBox 这些交互函数声明在 VBA 的 **Interaction 子模块**下, 所以真实工程两种写法
    // 都有 (ComCtlsDemo 里 4 处 `VBA.Interaction.Beep`)。此前判据只认"node.object 是裸
    // 标识符", 两段式于是掉进 M22 宿主伪对象兜底 → 发 `vb6_VBA_Interaction.Beep()`
    // (rtl 从来没有 vb6_VBA_Interaction → C2065)。这里把 `VBA.Interaction` 折成前段
    // `VBA`, 外层成员就落回下面同一条 VBA 通路 (常量折叠 / vb6_<Fn> 拼名)。
    std::string _objName214;
    if (node.object && node.object->kind == ASTNodeKind::IdentifierExpr) {
        _objName214 = static_cast<IdentifierExpr&>(*node.object).name;
    } else if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& _mid214 = static_cast<MemberAccessExpr&>(*node.object);
        if (_mid214.object && _mid214.object->kind == ASTNodeKind::IdentifierExpr) {
            // VBA 类型库的子模块名（VB6 把内建函数分装在 Interaction / DateTime /
            // Strings / Conversion / Information / Math / Financial 之下，三种写法
            // `Day(x)` / `VBA.Day(x)` / `VBA.DateTime.Day(x)` 都能编译）。
            // 前两段折成前段 `VBA`，外层成员就落回下面同一条 VBA 通路。
            // 修复前只认 interaction：cTaskDialog 里 31 处 `VBA.DateTime.Day(dt)`
            // 全发成 `vb6_VBA_DateTime.Day(...)`（rtl 无 vb6_VBA_DateTime ⇒ C2065）。
            static const std::unordered_set<std::string> vbaSubModules214 = {
                "interaction", "datetime", "strings", "conversion",
                "information", "math", "financial", "constants", "filesystem"
            };
            const std::string _base214 =
                static_cast<IdentifierExpr&>(*_mid214.object).name;
            std::string _baseLower214 = _base214;
            std::transform(_baseLower214.begin(), _baseLower214.end(),
                           _baseLower214.begin(), ::tolower);
            if ((_baseLower214 == "vba" || _baseLower214 == "vba5")
                && vbaSubModules214.count(Symbol::toLower(_mid214.memberName))) {
                _objName214 = _base214;
            }
        }
    }
    if (!_objName214.empty()) {
        std::string _objLower = _objName214;
        std::transform(_objLower.begin(), _objLower.end(), _objLower.begin(), ::tolower);
        std::string _memLower = node.memberName;
        std::transform(_memLower.begin(), _memLower.end(), _memLower.begin(), ::tolower);

        // 第411格: VB6 全局命名空间对象 `VB.<成员>`。`VB.Printer` 是 Printer 的另一写法
        // (SSE 的 bMes.Printer: `With VB.Printer`); 不折会落 M22 兜底发 `vb6_VB_Printer`
        // (rtl 无此名 -> C2065)。只折有 RTL 出口的两枚全局集合/对象, 其余仍走兜底。
        if (_objLower == "vb" || _objLower == "vb6") {
            if (_memLower == "printer")  { lastExpr_ = "vb6_Printer_Object()";      return; }
            if (_memLower == "printers") { lastExpr_ = "vb6_Printers_Collection()"; return; }
        }
        // VB6 全局枚举 SystemColorConstants.<成员> (VB6 自带类型库里的系统色常量模块；
        // 裸名 vbWindowBackground 等已在 builtin_consts 中，带模块前缀这一形原来会落到
        // vb6_SystemColorConstants_xxx 未声明 C2065，ListView.ctl 实测)。
        if (_objLower == "systemcolorconstants") {
            static const std::unordered_map<std::string, std::string> kSysColorConsts = {
                {"vbscrollbars",           "((int32_t)0x80000000u)"},
                {"vbdesktop",              "((int32_t)0x80000001u)"},
                {"vbactivetitlebar",       "((int32_t)0x80000002u)"},
                {"vbinactivetitlebar",     "((int32_t)0x80000003u)"},
                {"vbmenubar",              "((int32_t)0x80000004u)"},
                {"vbmenu",                 "((int32_t)0x80000004u)"},
                {"vbwindowbackground",     "((int32_t)0x80000005u)"},
                {"vbwindowframe",          "((int32_t)0x80000006u)"},
                {"vbmenutext",             "((int32_t)0x80000007u)"},
                {"vbwindowtext",           "((int32_t)0x80000008u)"},
                {"vbwindowtitle",          "((int32_t)0x80000008u)"},
                {"vbtitlebartext",         "((int32_t)0x80000009u)"},
                {"vbactiveborder",         "((int32_t)0x8000000au)"},
                {"vbinactiveborder",       "((int32_t)0x8000000bu)"},
                {"vbapplicationworkspace", "((int32_t)0x8000000cu)"},
                {"vbhighlight",            "((int32_t)0x8000000du)"},
                {"vbhighlighttext",        "((int32_t)0x8000000eu)"},
                {"vbbuttonface",           "((int32_t)0x8000000fu)"},
                {"vb3dface",               "((int32_t)0x8000000fu)"},
                {"vbbuttonshadow",         "((int32_t)0x80000010u)"},
                {"vb3dshadow",             "((int32_t)0x80000010u)"},
                {"vbgraytext",             "((int32_t)0x80000011u)"},
                {"vbbuttontext",           "((int32_t)0x80000012u)"},
                {"vbinactivecaptiontext",  "((int32_t)0x80000013u)"},
                {"vb3dhighlight",          "((int32_t)0x80000014u)"},
                {"vb3ddkshadow",           "((int32_t)0x80000015u)"},
                {"vb3dlight",              "((int32_t)0x80000016u)"},
                {"vbinfotext",             "((int32_t)0x80000017u)"},
                {"vbinfobackground",       "((int32_t)0x80000018u)"},
            };
            auto itSys = kSysColorConsts.find(_memLower);
            if (itSys != kSysColorConsts.end()) { lastExpr_ = itSys->second; return; }
        }

        if (_objLower == "err" || _objLower == "lasterror") {
            // Fix 056b: LastError 属性返回 VBA.ErrObject (全局单例),
            // .Number/.Description/.Source 等价于 Err.Number 等.
            if (_memLower == "number")      { lastExpr_ = "vb6_ErrNumber()";      return; }
            if (_memLower == "description") { lastExpr_ = "vb6_ErrDescription()"; return; }
            if (_memLower == "source")      { lastExpr_ = "vb6_ErrSource()";      return; }
            if (_memLower == "lastdllerror") { lastExpr_ = "vb6_ErrLastDllError()"; return; }
            if (_memLower == "helpfile")    { lastExpr_ = "vb6_ErrHelpFile()";    return; }
            if (_memLower == "helpcontext") { lastExpr_ = "vb6_ErrHelpContext()"; return; }
            if (_memLower == "clear")       { lastExpr_ = "vb6_ErrClear()";       return; }
            if (_memLower == "raise")       { lastExpr_ = "vb6_ErrRaiseEx";    return; }
        }

        // ai/022 B09: `MyBase.<成员>` = 显式基调用 (去虚化, 直调基类会跑的那一份实现)。
        // 按**接收者名字**在这里接管、不占 token: 与上面的 Err / VBA 同一条前置通路 (最早、
        // 小写名匹配), 于是 lexer/parser 一行不动 —— 零新语法工程的逐字节护栏自动成立。
        if (_objLower == "mybase") {
            if (tryEmitMyBaseMember(node)) return;
        }

        // Fix 084y-6: VBA 模块成员 (VBA.vbCr / VBA.Replace 等). 编译器不注册
        // "VBA" 模块符号 → M22 fallback 生成 vb6_VBA_<member> (rtl 无此名 →
        // C2065). 常量内联字面量; 函数生成裸 rtl 名 vb6_<member> (去 $ 后缀,
        // 如 VBA.Mid$ → vb6_Mid), 由外层 IndexOrCallExpr 的 Fix 033 回退
        // (lookupModule + lookup 全表) 解析参数表并填充 Optional 默认值.
        // VBA.Math 是 VB6 自带 VBA 类型库里的真实模块（PhotoDemon 的 Math.Log/Abs/Cos）。
        // 成员是同一批内建函数的限定写法 ⇒ 走与 VBA.<成员> 同一条折叠；成员名单的唯一出口
        // 在 common/vba_math.hpp（语义层用同一张表拦"未找到方法或数据成员"）。
        // 名单里刻意没有 fix/int：真 VB6 对 `Math.Fix` 报编译期错误，不是内建折叠。
        const bool isVbaMath = (_objLower == "math"
                                && vbaMathMemberNames().count(_memLower) != 0);
        if (_objLower == "vba" || _objLower == "vba5" || isVbaMath) {
            static const std::unordered_map<std::string, std::string> vbaConsts = {
                // 第403格附: vbCr/vbLf/vbTab 在 VB6 里是 **String** 常量 (Chr(13/10/9)),
                // 不是整数。此前内联成 13/10/9, 一进 `VBA.Replace(s, VBA.vbCr, "")`
                // 就变成把整数当 BSTR 解引用 -> 0xC0000005 (VBMAN cJson.Decode)。
                // 与裸名 vbCr 的口径 (cgen_expr_ident_dispatch.inc) 对齐。
                {"vbcr", "vb6_BSTR_FromStr(L\"\\r\")"},
                {"vblf", "vb6_BSTR_FromStr(L\"\\n\")"},
                {"vbcrlf", "vb6_BSTR_FromStr(L\"\\r\\n\")"},
                {"vbtab", "vb6_BSTR_FromStr(L\"\\t\")"},
                {"vbback", "vb6_BSTR_FromStr(L\"\\b\")"},
                {"vbformfeed", "vb6_BSTR_FromStr(L\"\\f\")"},
                {"vbverticaltab", "vb6_BSTR_FromStr(L\"\\v\")"},
                {"vbnullchar", "vb6_BSTR_FromStrN(L\"\\000\", 1)"}, {"vbnullstring", "vb6_BSTR_FromStr(L\"\")"},
                {"vbcrif", "vb6_BSTR_FromStr(L\"\\r\\n\")"},
                {"vbnewline", "vb6_BSTR_FromStr(L\"\\r\\n\")"},
                {"vbempty", "0"}, {"vbnull", "1"}, {"vbinteger", "2"}, {"vblong", "3"},
                {"vbsingle", "4"}, {"vbdouble", "5"}, {"vbcurrency", "6"}, {"vbdate", "7"},
                {"vbstring", "8"}, {"vbobject", "9"}, {"vberror", "10"}, {"vbboolean", "11"},
                {"vbvariant", "12"}, {"vbdecimal", "14"}, {"vbbyte", "17"}, {"vblonglong", "20"},
                {"vbuserdefinedtype", "36"}, {"vbarray", "8192"},
                {"vbtrue", "-1"}, {"vbfalse", "0"},
            };
            auto itC = vbaConsts.find(_memLower);
            if (itC != vbaConsts.end()) { lastExpr_ = itC->second; return; }
            // b988: VBA.Calendar (get/let) is a global property of the VBA library.
            // Both reads and writes lower to the RTL global vb6_VBA_Calendar
            // (the two-level and three-level spellings all arrive here).
            if (_memLower == "calendar") {
                lastExpr_ = "vb6_VBA_Calendar";
                return;
            }
            // b988: VBA.Error / VBA.Conversion.Error — the bare Error function has a
            // dedicated call site (cgen_expr_call_builtin_pre.inc); qualified spellings
            // route to the same two RTL entry points.
            if (_memLower == "error") {
                lastExpr_ = asCallCallee_ ? "vb6_ErrorFunc" : "vb6_ErrDescription()";
                return;
            }
            // b988: any other builtin constant (VBA.vbOK / VBA.vbObjectError /
            // VBA.vbUpper... enum members) resolves through the shared builtin table.
            if (Symbol* vbaConstSym = symTab_.lookup(node.memberName)) {
                if (vbaConstSym->isBuiltin && vbaConstSym->kind == SymbolKind::Constant
                    && vbaConstSym->hasConstValue) {
                    if (vbaConstSym->constType == Vb6Type::Long
                        || vbaConstSym->constType == Vb6Type::Integer
                        || vbaConstSym->constType == Vb6Type::Boolean
                        || vbaConstSym->constType == Vb6Type::Byte
                        || vbaConstSym->constType == Vb6Type::Error) {
                        lastExpr_ = intConstLiteral(vbaConstSym->constIntValue);
                        return;
                    }
                }
            }
            std::string fnName = node.memberName;
            if (!fnName.empty() && fnName.back() == '$') fnName.pop_back();
            Symbol* vbaFn = symTab_.lookup(fnName);
            if (vbaFn && (vbaFn->kind == SymbolKind::Function || vbaFn->kind == SymbolKind::Sub
                          || vbaFn->kind == SymbolKind::PropertyGet
                          || vbaFn->kind == SymbolKind::DeclareSub
                          || vbaFn->kind == SymbolKind::DeclareFunc)) {
                // Fix 086: VBA.Now() 等无参内置函数作为裸值引用 (非callee上下文,
                // 如 pvToFileTime(VBA.Now)) — 需带调用括号, 否则函数设计符裸名 → C2440
                static const std::unordered_set<std::string> vbaZeroArgFns = {
                    "now", "date", "time", "timer", "freefile", "command",
                    "curdir", "erl", "doevents", "imestatus"
                };
                // Fix 093a: 用符号表里的声明拼写 (VBA.varType → vb6_VarType). 此前用
                // 源码拼写 → vb6_varType, 与 RTL/intrinsic 符号名不一致 → LNK2019.
                std::string fnCanon = vbaFn->name.empty() ? fnName : vbaFn->name;
                std::string fnLower86 = Symbol::toLower(fnCanon);
                if (fnLower86 == "rnd") {
                    lastExpr_ = "vb6_Rnd(1)";
                } else if (fnLower86 == "curdir") {
                    // vb6_CurDir(BSTR drive) takes one arg; omitted drive = NULL.
                    lastExpr_ = "vb6_CurDir(NULL)";
                } else if (auto itB86 = builtinFuncs.find(fnLower86); itB86 != builtinFuncs.end()) {
                    // 账 #478: RTL 名一律问内置表, 不再用 `"vb6_" + cIdent(...)` **现拼**。
                    // `Int` 是 C 关键字 (cgen_base_naming.cpp 的 cKeywords), cIdent("Int") 先
                    // 转成 `vb6_Int`, 再被这里拼一次前缀 ⇒ `vb6_vb6_Int` ⇒ `VBA.Int(1.7)`
                    // LNK2019。`VBA.Fix` 只是恰好因为 "Fix" 不是关键字、cIdent 原样返回才名对。
                    // 表里其余名字两种拼法逐字节相同, 所以这一改只动 Int 一格。
                    lastExpr_ = itB86->second;
                    if (vbaZeroArgFns.count(fnLower86)) lastExpr_ += "()";
                } else if (vbaZeroArgFns.count(fnLower86)) {
                    lastExpr_ = "vb6_" + cIdent(fnCanon) + "()";
                } else {
                    lastExpr_ = "vb6_" + cIdent(fnCanon);
                }
                return;
            }
            // ucTreeView: VBA.Left$ 这类**内置函数**没有注册成 Symbol (只有裸写 `Left$`
            // 才走 IdentifierExpr 的内置表), 上一分支落空后旧代码继续走到 M22 的模块限定
            // 回退 → `vb6_VBA_Left_` ($ 被 cIdent 变成 _) ⇒ LNK2019。
            // 这里按内置表兜底, 名字与裸写 `Left$` 完全一致 (Rnd 特殊形照旧)。
            std::string fnLowerFb = Symbol::toLower(fnName);
            if (fnLowerFb == "rnd") { lastExpr_ = "vb6_Rnd(1)"; return; }
            if (fnLowerFb == "curdir") { lastExpr_ = "vb6_CurDir(NULL)"; return; }
            auto itBuiltinFb = builtinFuncs.find(fnLowerFb);
            if (itBuiltinFb != builtinFuncs.end()) {
                lastExpr_ = itBuiltinFb->second;
                return;
            }
        }
    }

    // Fix 110n: CallByName(...).成员 — RTL 的 vb6_CallByName 返回 vb6_VARIANT, 其值
    // 可能是对象 (VbGet 取到 Font 等对象属性). 对 VARIANT 结构体取成员在 C 里非法:
    //   CallByName(oCtrl, PropFont, VbGet).Size
    //     → vb6_CallByName(...).Size  C2039 ("Size" 不是 "vb6_VARIANT" 的成员)
    // 赋值时更会退化成 "<struct> = <double>" C2088. 必须走 COM 晚绑定: 先从 VARIANT
    // 取出对象 (vb6_VariantToObjectVal) 再 vb6_ComGetXxxProp / ComSetProp.
    // 读上下文由外层 (BinaryExpr/赋值) 的 resolveComValue 消费 marker;
    // 写上下文由 AssignmentStmt 的 COM SetProp 分支消费.
    // 实测: Charts 2020 ClsResizer.cls 107/147.
    if (node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& cbCall = static_cast<IndexOrCallExpr&>(*node.object);
        if (cbCall.callee && cbCall.callee->kind == ASTNodeKind::IdentifierExpr) {
            auto& cbId = static_cast<IdentifierExpr&>(*cbCall.callee);
            if (Symbol::toLower(cbId.name) == "callbyname") {
                emitExpr(*node.object);
                std::string cbObjExpr = std::move(lastExpr_);
                comObjExpr_ = "vb6_VariantToObjectVal(" + cbObjExpr + ")";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = comObjExpr_;
                return;
            }
        }
    }

    // P7.6c: 限定控件数组整体成员 —— `Me.Frame.Count` / `FormName.Arr.LBound` /
    // `UserControl.Arr.UBound`。P7.6 只拦了 `Me.Arr(i).Prop`, 整体 `.Count` 仍落到
    // 窗体 COM GetProp 问 "Frame" ⇒ 运行期 438 (BSnowComboCalc frmMain Form_Load)。
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& qa = static_cast<MemberAccessExpr&>(*node.object);
        if (qa.object && qa.object->kind != ASTNodeKind::IndexOrCallExpr) {
            bool baseIsThisModule = (qa.object->kind == ASTNodeKind::MeExpr);
            if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                std::string baseLower = Symbol::toLower(static_cast<IdentifierExpr&>(*qa.object).name);
                baseIsThisModule = (baseLower == "me" || baseLower == "usercontrol"
                                    || baseLower == Symbol::toLower(moduleName_));
            }
            if (baseIsThisModule) {
                std::string arrLower = Symbol::toLower(qa.memberName);
                if (knownControlArrays_.count(arrLower) && knownFormControls_.count(arrLower)) {
                    std::string metaExpr = ctrlArrayMetaMemberExpr(qa.memberName, Symbol::toLower(node.memberName));
                    if (!metaExpr.empty()) {
                        lastExpr_ = metaExpr;
                        return;
                    }
                }
            }
        }
    }

    // P7.6d: 限定单枚控件属性读 —— `Me.Picture1.Height` / `Me.VScroll1.Value` /
    // `FormName.Ctrl.Prop` / `UserControl.Ctrl.Prop`。外层 node.object 是
    // MemberAccess(Me, Ctrl), 以前内层被当 COM 接收者问窗体 HWND "Picture1" ⇒ 438。
    // 控件是已知设计期控件时直接按 bare `Ctrl.Prop` 的 getter/UC 实例成员出口。
    if (node.object && node.object->kind == ASTNodeKind::MemberAccessExpr) {
        auto& qa = static_cast<MemberAccessExpr&>(*node.object);
        if (qa.object && qa.object->kind != ASTNodeKind::IndexOrCallExpr) {
            bool baseIsThisModule = (qa.object->kind == ASTNodeKind::MeExpr);
            if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                std::string baseLower = Symbol::toLower(static_cast<IdentifierExpr&>(*qa.object).name);
                baseIsThisModule = (baseLower == "me" || baseLower == "usercontrol"
                                    || baseLower == Symbol::toLower(moduleName_)
                                    || (!knownFormName_.empty() && baseLower == knownFormName_));
            }
            if (baseIsThisModule) {
                std::string ctrlLower = Symbol::toLower(qa.memberName);
                auto itCtrl = knownFormControls_.find(ctrlLower);
                if (itCtrl != knownFormControls_.end() && !knownControlArrays_.count(ctrlLower)) {
                    std::string ctrlHwnd = makeCtrlHwndArg(ctrlLower, itCtrl->second);
                    auto itUc = knownUserControlCtrlVars_.find(ctrlLower);
                    if (itUc != knownUserControlCtrlVars_.end()
                        && emitUcInstanceMemberExpr(itUc->second, node.memberName, ctrlHwnd)) {
                        return;
                    }
                    std::string readFn = getControlPropReadFn(itCtrl->second, node.memberName);
                    if (!readFn.empty()) {
                        lastExpr_ = readFn + "(" + ctrlHwnd + ")  /* qualified ctrl prop read */";
                        return;
                    }
                }
            }
        }
    }

    // P7.6: 控件数组属性读取 ctrlArr(idx).Property
    // 必须在IdentifierExpr分支前检查, 因为cmdBtn(0)的object是IndexOrCallExpr
    // P7.6b (438 刀): 默认实例/Me 限定的控件数组 —— `FormMain.MainCanvas(0).SetPositionAndSize`
    // (PhotoDemon MainWindow.frm:2538, 冒烟 48004847056)。以前只认**裸名** `MainCanvas(0)`;
    // 写成 `FormMain.MainCanvas(0)` 时 callee 是 MemberAccessExpr ⇒ 落进 COM 兜底, 对窗体
    // GetProp 问 "MainCanvas"(窗体没有这个成员) ⇒ 438。VB6 里默认实例名与 Me 完全等价。
    // 只认**本模块**的控件数组表 (knownControlArrays_ 是逐模块的), 跨窗体名不会误进。
    if (node.object && node.object->kind == ASTNodeKind::IndexOrCallExpr) {
        auto& idxExpr = static_cast<IndexOrCallExpr&>(*node.object);
        std::string ctrlArrText;   // 控件数组名 (原大小写)
        if (idxExpr.callee && idxExpr.callee->kind == ASTNodeKind::IdentifierExpr) {
            ctrlArrText = static_cast<IdentifierExpr&>(*idxExpr.callee).name;
        } else if (idxExpr.callee && idxExpr.callee->kind == ASTNodeKind::MemberAccessExpr) {
            auto& qa = static_cast<MemberAccessExpr&>(*idxExpr.callee);
            if (qa.object && knownControlArrays_.count(Symbol::toLower(qa.memberName))) {
                // `Me.Arr(i)` 的 Me 在发码侧有两种 AST 形 (MeExpr / IdentifierExpr), 都认。
                bool baseIsThisForm = (qa.object->kind == ASTNodeKind::MeExpr);
                if (qa.object->kind == ASTNodeKind::IdentifierExpr) {
                    std::string baseLower = Symbol::toLower(static_cast<IdentifierExpr&>(*qa.object).name);
                    baseIsThisForm = (baseLower == "me" || baseLower == Symbol::toLower(moduleName_));
                }
                if (baseIsThisForm) ctrlArrText = qa.memberName;
            }
        }
        if (!ctrlArrText.empty()) {
            std::string arrNameLower = Symbol::toLower(ctrlArrText);
            if (knownControlArrays_.count(arrNameLower)) {
                auto itCtrl = knownFormControls_.find(arrNameLower);
                if (itCtrl != knownFormControls_.end()) {
                    std::string idxArg;
                    if (!idxExpr.positional.empty()) {
                        // 账 #305 第381刀复用: 控件数组下标 Variant 才包 VariantToLong。
                        idxArg = ctrlIndexIntArg(*idxExpr.positional[0]);
                    } else {
                        idxArg = "0";
                    }
                    std::string arrCanon = ctrlArrText;
                    auto itArrCanon = knownFormControlOriginalNames_.find(arrNameLower);
                    if (itArrCanon != knownFormControlOriginalNames_.end()) arrCanon = itArrCanon->second;
                    std::string ctrlHwndArr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(arrCanon) + ", " + idxArg + ")";
                    // 账 #191: 工程内 UserControl 的**数组元素** —— 方法/属性必须与单枚控件走同一个
                    // 出口 (`emitUcInstanceMemberExpr`, Fix 112 抽出来的那一个)。以前这条路上没有它,
                    // `ucChartBar1(i).AddSerie ...` 就整条落进 COM 兜底 ⇒ 交回空值 (真工程实测)。
                    auto itUcArr = knownUserControlCtrlVars_.find(arrNameLower);
                    if (itUcArr != knownUserControlCtrlVars_.end()
                        && emitUcInstanceMemberExpr(itUcArr->second, node.memberName, ctrlHwndArr)) {
                        return;
                    }
                    std::string readFn = getControlPropReadFn(itCtrl->second, node.memberName);
                    if (!readFn.empty()) {
                        // 菜单控件数组读属性：vb6_GetMenu* 与 vb6_SetMenu* 一样是
                        // (HMENU, menuId[, 值]) 两参，菜单元素没有 HWND 槽 —— 不能拿
                        // vb6_CtrlArr_GetAt 的结果当唯一实参（C2198 参数太少）。
                        lastExpr_ = readFn + "(" + ctrlArrReadCalleeArgs(readFn, ctrlArrText, idxArg) + ")";
                        return;
                    }
                    // Fix 0xx: OCX 控件数组元素属性 (如 NewTab1(c).Theme) — 内置 readFn
                    // 匹配不到 (第三方 ActiveX 特有属性), 走 COM 后期绑定读属性. 此前未
                    // 拦截, `NewTab1(c).Theme` 原样输出到 C → C2224. 数组元素取
                    // vb6_CtrlArr_GetAt 的 HWND 后按属性读取 (Theme 等返回 BSTR).
                    comObjExpr_ = ctrlHwndArr;
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = ctrlHwndArr;
                    return;
                }
            }
        }
    }
    // 内置对象方法: Debug.Print → vb6_DebugPrint
    // 检查 object 是否是 IdentifierExpr
