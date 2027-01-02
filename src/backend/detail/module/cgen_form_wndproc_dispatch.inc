// cgen_form_wndproc_dispatch.inc - emitFormFramework 函数体片段：WndProc 后半 —— 焦点 / 滚动 / 键盘 / 关闭 / 清理 / default
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 922~1272 行，逐行未改。

    // P18-B: GotFocus/LostFocus events (EN_SETFOCUS/EN_KILLFOCUS/CBN_SETFOCUS/CBN_KILLFOCUS)
    {
        // 账 #158：这张焦点码表**只写一遍**，顶层与容器子控件**两条创建路共用**。以前只有顶层
        // 那一趟（ID 100+）⇒ 放在 Frame/PictureBox 里的按钮与文本框连 arm 都没发过
        // —— 发码侧的读数：同一份 `.frm`，`cmdTop_GotFocus` 有 `id == 101 && code == 6`、
        // `cmdIn_GotFocus` 一条都没有（容器子控件的 ID 从 200 起，那一趟根本没被遍历）。
        // ID 口径与创建循环一致（跳过 Menu 与没有 Win32 窗口类的控件，DFS 顺序同步）。
        auto emitFocusArms158 = [&](const FrmControl& ctrl, int focusId) {
            int ctrlId = focusId;
            std::string gotFn = eventHandlerFn(ctrl.controlName, "_GotFocus");
            std::string lostFn = eventHandlerFn(ctrl.controlName, "_LostFocus");
            bool hasGot = symTab_.lookup(ctrl.controlName + "_GotFocus") != nullptr;
            bool hasLost = symTab_.lookup(ctrl.controlName + "_LostFocus") != nullptr;
            bool hasValidate = symTab_.lookup(ctrl.controlName + "_Validate") != nullptr;
            // 控件数组的 GotFocus/LostFocus 处理器带 Index As Integer 首形参，
            // 派发臂必须和 WM_COMMAND/WM_NOTIFY 一样经 vb6CtrlEvCallText 传元素下标；
            // 直接 `fn()` 会按零参调用带参函数（C2198）。
            std::string ctrlNameLower158 = ctrl.controlName;
            std::transform(ctrlNameLower158.begin(), ctrlNameLower158.end(),
                           ctrlNameLower158.begin(), ::tolower);
            bool isArr158 = knownControlArrays_.count(ctrlNameLower158) > 0;
            if (hasGot || hasLost) {
                if (ctrl.controlType == FrmControlType::TextBox) {
                    // EN_SETFOCUS=256, EN_KILLFOCUS=512
                    if (hasGot) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 256) " + vb6CtrlEvCallText(gotFn, isArr158, ctrl.index));
                    if (hasLost) { if (hasValidate) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 512 && !GetPropW((HWND)lParam, L\"VB6_ValidateCancel\")) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); else c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 512) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); }
                } else if (ctrl.controlType == FrmControlType::ImageCombo) {
                    // ImageCombo 焦点同样走内嵌 combo 的 CBN_SETFOCUS=3 / CBN_KILLFOCUS=4,
                    // 由 RTL 容器按容器控件 ID 转发成 WM_COMMAND。
                    if (hasGot) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 3) " + vb6CtrlEvCallText(gotFn, isArr158, ctrl.index));
                    if (hasLost) { if (hasValidate) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 4 && !GetPropW((HWND)lParam, L\"VB6_ValidateCancel\")) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); else c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 4) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); }
                } else if (ctrl.controlType == FrmControlType::ComboBox) {
                    // 账 #158：这里原本发的是 1024 / 2048 —— 那是 **CBEM_*（发给 ComboBoxEx 窗口的
                    // 消息号）**，根本不是 WM_COMMAND 的 notification code，所以这两个分支永远等不到。
                    // 真正的码表是 `CBN_SETFOCUS=3` / `CBN_KILLFOCUS=4`（对照同一段里
                    // EN_=256/512、LBN_=4/5、BN_=6/7 都是对的 —— 只有 Combo 这一格抄错了表）。
                    if (hasGot) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 3) " + vb6CtrlEvCallText(gotFn, isArr158, ctrl.index));
                    if (hasLost) { if (hasValidate) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 4 && !GetPropW((HWND)lParam, L\"VB6_ValidateCancel\")) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); else c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 4) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); }
                } else if (ctrl.controlType == FrmControlType::ListBox) {
                    // LBN_SETFOCUS=4, LBN_KILLFOCUS=5
                    if (hasGot) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 4) " + vb6CtrlEvCallText(gotFn, isArr158, ctrl.index));
                    if (hasLost) { if (hasValidate) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 5 && !GetPropW((HWND)lParam, L\"VB6_ValidateCancel\")) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); else c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 5) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); }
                } else if (ctrl.controlType == FrmControlType::CommandButton ||
                           ctrl.controlType == FrmControlType::CheckBox ||
                           ctrl.controlType == FrmControlType::OptionButton) {
                    // BN_SETFOCUS=6, BN_KILLFOCUS=7 (button class notifications via WM_COMMAND)
                    if (hasGot) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 6) " + vb6CtrlEvCallText(gotFn, isArr158, ctrl.index));
                    if (hasLost) { if (hasValidate) c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 7 && !GetPropW((HWND)lParam, L\"VB6_ValidateCancel\")) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); else c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 7) " + vb6CtrlEvCallText(lostFn, isArr158, ctrl.index)); }
                }
                // Label: no GotFocus/LostFocus in VB6 (windowless control)
                // PictureBox: GotFocus/LostFocus handled via subclassing (P18-F)
            }
        };
        ctrlId = 100;
        for (const auto& ctrl : frmDesc.formControl.children) {
            emitFocusArms158(ctrl, ctrlId);
            ctrlId++;
        }
        int childFocusId158 = 200;
        auto walkFocusChildren158 = [&](auto&& self, const FrmControl& container) -> void {
            for (const auto& child : container.children) {
                if (child.controlType == FrmControlType::Menu) continue;
                if (!FrmParser::controlTypeToWin32Class(child.controlType)) continue;
                emitFocusArms158(child, childFocusId158);
                childFocusId158++;
                if (!child.children.empty() && controlIsContainerType(child)) {   // 账 #167: 原来少认 SSTab
                    self(self, child);
                }
            }
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (!ctrl.children.empty() && controlIsContainerType(ctrl)) {   // 账 #167: 原来少认 SSTab
                walkFocusChildren158(walkFocusChildren158, ctrl);
            }
        }
    }
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // ============================================================
    // P20-42: WM_NOTIFY —— C3 此前**一个 WM_NOTIFY 分支都没有**。
    // comctl32 的通用控件 (SysTabControl32 等) 不用 WM_COMMAND 报事件, 一律走
    // WM_NOTIFY: lParam 指向 NMHDR{hwndFrom, idFrom, code}。
    // 这里只接 SSTab 的 TCN_SELCHANGE (code = -551): 交给 RTL 换算成"切换前的
    // 页号"并刷新子控件可见性, 再把该值作为参数调 <控件名>_Click。
    // ============================================================
    {
        bool anyNotify = false;
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::SSTab) {
                // 账 #305 第四百廿八刀: SSTab 切页显隐是**内在行为**, 与有没有写
                // <控件>_Click 无关 —— VB6 点 tab 自动按页 ShowWindow 子控件。改前
                // 只有存在 _Click 才 anyNotify=true, 于是没写 Click 的 SSTab (McListBox
                // frmListBox) 整条 WM_NOTIFY 分支不生成 → 切页从不刷新, 永远停在初始页。
                anyNotify = true;
                break;
            }
            // C29-7: ListView 的 ItemClick / ColumnClick 也走这条 WM_NOTIFY。
            // 两个事件共用一个 case 分支, 只要有一个处理器存在就得把分支建起来。
            if (ctrl.controlType == FrmControlType::ListView) {
                if (!symTab_.lookup(ctrl.controlName + "_ItemClick") &&
                    !symTab_.lookup(ctrl.controlName + "_ColumnClick")) continue;
                anyNotify = true;
                break;
            }
            // C29-8c: TreeView 的三条通知事件同理 (NodeClick / Expand / Collapse)。
            if (ctrl.controlType == FrmControlType::TreeView) {
                if (!symTab_.lookup(ctrl.controlName + "_NodeClick") &&
                    !symTab_.lookup(ctrl.controlName + "_Expand") &&
                    !symTab_.lookup(ctrl.controlName + "_Collapse")) continue;
                anyNotify = true;
                break;
            }
            // C29-4: StatusBar 的 PanelClick / PanelDblClick 同理。
            if (ctrl.controlType == FrmControlType::StatusBar) {
                if (!symTab_.lookup(ctrl.controlName + "_PanelClick") &&
                    !symTab_.lookup(ctrl.controlName + "_PanelDblClick")) continue;
                anyNotify = true;
                break;
            }
            // C29-5c: Toolbar 只有 _ButtonMenuClick 走这条 (TBN_DROPDOWN)；
            // _ButtonClick 在 WM_COMMAND 那一路 (见 cgen_form_wndproc_create.inc)。
            if (ctrl.controlType == FrmControlType::Toolbar) {
                if (!symTab_.lookup(ctrl.controlName + "_ButtonMenuClick")) continue;
                anyNotify = true;
                break;
            }
            // C29-DT-c: DTPicker 的三条 DTN_* 通知同理 (Change / DropDown / CloseUp)。
            if (ctrl.controlType == FrmControlType::DTPicker) {
                if (!symTab_.lookup(ctrl.controlName + "_Change") &&
                    !symTab_.lookup(ctrl.controlName + "_DropDown") &&
                    !symTab_.lookup(ctrl.controlName + "_CloseUp")) continue;
                anyNotify = true;
                break;
            }
            // C29-MV-c: MonthView 的 DateClick (原生 MCN_SELCHANGE) 同理。
            if (ctrl.controlType == FrmControlType::MonthView) {
                if (!symTab_.lookup(ctrl.controlName + "_DateClick")) continue;
                anyNotify = true;
                break;
            }
            // C29-RT-d: RichTextBox 的 SelChange (原生 EN_SELCHANGE) 同理。
            // 前提在 RTL 那侧：ENM_SELCHANGE 得由 vb6_RTB_Init 显式开（默认掩码是空的）。
            if (ctrl.controlType == FrmControlType::RichTextBox) {
                if (!symTab_.lookup(ctrl.controlName + "_SelChange")) continue;
                anyNotify = true;
                break;
            }
            // C30-UD-a: UpDown 的 UpClick / DownClick / Change 三条全走 UDN_DELTAPOS。
            // 三条里只要有一条处理器存在，WM_NOTIFY 这个 case 就得建起来。
            if (ctrl.controlType == FrmControlType::UpDown) {
                if (!symTab_.lookup(ctrl.controlName + "_UpClick") &&
                    !symTab_.lookup(ctrl.controlName + "_DownClick") &&
                    !symTab_.lookup(ctrl.controlName + "_Change")) continue;
                anyNotify = true;
                break;
            }
        }
        if (anyNotify) {
            c_.emitLine("case WM_NOTIFY: {");
            c_.indent();
            c_.emitLine("if (vb6_formLoading_" + cIdent(formName) + ") break;  /* block events during form init */");
            c_.emitLine("NMHDR* pNM42 = (NMHDR*)lParam;");
            c_.emitLine("if (!pNM42) break;");
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::SSTab) continue;
                // 账 #305 第四百廿八刀: OnSelChange (切页显隐) 对**每个** SSTab 无条件发射;
                // 仅当存在 <控件>_Click 时才额外调用户事件。改前整段被 `if(!clickSym) continue;`
                // 挡住, 没写 Click 的 SSTab 连显隐都没有。
                auto* clickSym = symTab_.lookup(ctrl.controlName + "_Click");
                std::string clickFn = clickSym ? cProcName(clickSym->name, AccessLevel::Private) : "";
                std::string ctlNLower = ctrl.controlName;
                std::transform(ctlNLower.begin(), ctlNLower.end(), ctlNLower.begin(), ::tolower);
                std::string hwndVar = knownControlArrays_.count(ctlNLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                // TCN_SELCHANGE = -551 (TCN_FIRST=-550, TCN_SELCHANGE=TCN_FIRST-1)
                c_.emitLine("if (pNM42->code == -551 && (void*)pNM42->hwndFrom == "
                            + hwndVar + ") {");
                c_.indent();
                if (clickSym) {
                    // extern 声明位置与旧版逐字一致 (OnSelChange 之前), 保持有 _Click 的
                    // 窗体 (ctrlsstab) emit 字节不变 → 形状门不因此漂。
                    c_.emitLine("extern void " + clickFn + "(int16_t*);");
                }
                c_.emitLine("int16_t vb6_prev42 = (int16_t)vb6_SSTab_OnSelChange((void*)"
                            + hwndVar + ");");
                if (clickSym) {
                    // 页号没变就不触发: 重建标签项 (Tabs/TabVisible 改动后) 时 comctl32
                    // 会自发一条 prev==cur 的噪声 TCN_SELCHANGE, VB6 语义里"没切换"不算 Click。
                    c_.emitLine("if (vb6_prev42 != (int16_t)vb6_SSTab_GetTab((void*)"
                                + hwndVar + ")) {");
                    c_.indent();
                    c_.emitLine(clickFn + "(&vb6_prev42);");
                    c_.dedent();
                    c_.emitLine("}");
                }
                c_.dedent();
                c_.emitLine("}");
            }
            // ---- C29-7: ListView 的 ItemClick / ColumnClick ----
            // 两个事件都从 WM_NOTIFY 来; RTL 的 vb6_ListView_OnNotify 把通知换算成
            // **1 基下标**, 再按下标取成员对象回调 —— VB6 的事件参数是**对象**:
            //   Sub ListView1_ItemClick(ByVal Item As ListItem)
            //   Sub ListView1_ColumnClick(ByVal ColumnHeader As ColumnHeader)
            // 生成的回调形参因此是 void** (对象指针的地址)。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::ListView) continue;
                auto* icSym = symTab_.lookup(ctrl.controlName + "_ItemClick");
                auto* ccSym = symTab_.lookup(ctrl.controlName + "_ColumnClick");
                if (!icSym && !ccSym) continue;
                std::string lvNameLower = ctrl.controlName;
                std::transform(lvNameLower.begin(), lvNameLower.end(), lvNameLower.begin(), ::tolower);
                std::string lvHwndVar = knownControlArrays_.count(lvNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                if (icSym) {
                    // LVN_ITEMACTIVATE = LVN_FIRST - 14 = -114 (双击/回车激活一行)
                    std::string icFn = cProcName(icSym->name, AccessLevel::Private);
                    c_.emitLine("if (pNM42->code == -114 && (void*)pNM42->hwndFrom == "
                                + lvHwndVar + ") {");
                    c_.indent();
                    c_.emitLine("extern void " + icFn + "(void*);");
                    c_.emitLine("int32_t vb6_lvIdx7 = vb6_ListView_OnNotify((void*)"
                                + lvHwndVar + ", -114, (void*)lParam);");
                    c_.emitLine("if (vb6_lvIdx7 > 0) {");
                    c_.indent();
                    c_.emitLine("void* vb6_lvItem7 = vb6_ListView_ListItemAt((void*)"
                                + lvHwndVar + ", vb6_lvIdx7);");
                    c_.emitLine("if (vb6_lvItem7) " + icFn + "(vb6_lvItem7);");
                    c_.dedent();
                    c_.emitLine("}");
                    c_.dedent();
                    c_.emitLine("}");
                }
                if (ccSym) {
                    // LVN_COLUMNCLICK = LVN_FIRST - 8 = -108 (点列头)
                    std::string ccFn = cProcName(ccSym->name, AccessLevel::Private);
                    c_.emitLine("if (pNM42->code == -108 && (void*)pNM42->hwndFrom == "
                                + lvHwndVar + ") {");
                    c_.indent();
                    c_.emitLine("extern void " + ccFn + "(void*);");
                    c_.emitLine("int32_t vb6_lvCol7 = vb6_ListView_OnNotify((void*)"
                                + lvHwndVar + ", -108, (void*)lParam);");
                    c_.emitLine("if (vb6_lvCol7 > 0) {");
                    c_.indent();
                    c_.emitLine("void* vb6_lvHdr7 = vb6_ListView_ColumnHeaderAt((void*)"
                                + lvHwndVar + ", vb6_lvCol7);");
                    c_.emitLine("if (vb6_lvHdr7) " + ccFn + "(vb6_lvHdr7);");
                    c_.dedent();
                    c_.emitLine("}");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
            // ---- C30-UD-a: UpDown 的 UpClick / DownClick / Change ----
            // 原生把 UDN_DELTAPOS(**-722**) 发到**父窗**（不是控件自己），NMUPDOWN.iDelta 的符号
            // 决定往哪边：>0 = 加（UpClick）、<0 = 减（DownClick）；值真动了再点一次 Change。
            // ⚠ 号是 -722 不是 -721：`UDN_FIRST = 0U-721U = -721`、`UDN_DELTAPOS = UDN_FIRST - 1`
            // （SDK commctrl.h 逐行核对过）。本批第一版写成 -721，而合成助手 `SimDelta` 发的
            // 是同一个错号 ⇒ 两边自洽、判据全绿；**真鼠标一点就露**：值照变、buddy 照跟，
            // 事件一条不到（读数 tools/updown_manual/UpManual.log：seq=1、A v=10、up/dn/ch 全 0）。
            // 三条处理器都没有形参（VB6 的 UpClick/DownClick/Change 就是无参的），
            // 所以这里 extern 声明的形参表是 void、调用也不递实参。
            // 返回值带两位信息（RTL 的 vb6_UpDown_OnNotify）：±1 = 值真动了、±2 = 点了但
            // 值没动（顶到量程且没开 UDS_WRAP）。分流按 VB6 语义：点箭头的两条都该响，
            // Change 只该在值真的变了时响 —— 早期这里写的是 `!= 0`，实测（tools/updown_manual
            // 第一轮 #8~#11）在 10 上连点▲ 会报两条 Change 而值始终 10。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::UpDown) continue;
                auto* upSym = symTab_.lookup(ctrl.controlName + "_UpClick");
                auto* dnSym = symTab_.lookup(ctrl.controlName + "_DownClick");
                auto* chSym = symTab_.lookup(ctrl.controlName + "_Change");
                if (!upSym && !dnSym && !chSym) continue;
                std::string udNameLower = ctrl.controlName;
                std::transform(udNameLower.begin(), udNameLower.end(), udNameLower.begin(), ::tolower);
                std::string udHwndVar = knownControlArrays_.count(udNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                c_.emitLine("if (pNM42->code == -722 && (void*)pNM42->hwndFrom == "
                            + udHwndVar + ") {");
                c_.indent();
                c_.emitLine("int32_t vb6_udDelta30 = 0;");
                c_.emitLine("int32_t vb6_udD30 = vb6_UpDown_OnNotify((void*)"
                            + udHwndVar + ", -722, (void*)lParam, &vb6_udDelta30);");
                c_.emitLine("if (vb6_udD30 != 0) {");
                c_.indent();
                if (upSym) {
                    c_.emitLine("extern void " + cProcName(upSym->name, AccessLevel::Private) + "(void);");
                    c_.emitLine("if (vb6_udD30 > 0) " + cProcName(upSym->name, AccessLevel::Private) + "();");
                }
                if (dnSym) {
                    c_.emitLine("extern void " + cProcName(dnSym->name, AccessLevel::Private) + "(void);");
                    c_.emitLine("if (vb6_udD30 < 0) " + cProcName(dnSym->name, AccessLevel::Private) + "();");
                }
                // C30-UD-c: 先把这次位移**真落下去**，再发 Change —— 于是 Change 处理器里读到的
                // 是**新值**（真 VB6 的 Change 是“值已变”；早期这里直接调，读的是旧值）。
                // 落定之后 `return 1` 把原生那一次实施取消掉，否则同一格会跳两次。
                // ⚠ Commit 必须无条件落在 “±1” 里面：没有 Change 处理器时也得把位移落下去，
                // 否则取消原生 = 值永远不动（这是本刀最容易踩的一脚）。
                c_.emitLine("if (vb6_udD30 == 1 || vb6_udD30 == -1) {");
                c_.indent();
                c_.emitLine("vb6_UpDown_Commit((void*)" + udHwndVar + ", vb6_udDelta30);");
                if (chSym) {
                    c_.emitLine("extern void " + cProcName(chSym->name, AccessLevel::Private) + "(void);");
                    c_.emitLine(cProcName(chSym->name, AccessLevel::Private) + "();");
                }
                c_.dedent();
                c_.emitLine("}");
                c_.emitLine("return 1;  /* 已自行落值，取消原生那一次 */");
                c_.dedent();
                c_.emitLine("}");
                c_.dedent();
                c_.emitLine("}");
            }
            // ---- C29-4: StatusBar 的 PanelClick / PanelDblClick ----
            // 原生 status bar 把**1 基面板号放在 NMHDR.idFrom**。RTL 的
            // vb6_StatusBar_OnNotify 校验 hwndFrom 并把 idFrom 折成返回值;
            // 再拿它造 Panel 对象 (vb6_StatusBar_PanelAt) 回调 —— VB6 的参数是对象:
            //   Sub StatusBar1_PanelClick(ByVal Panel As Panel)
            // 形状与上面 ListView 那两条完全同构。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::StatusBar) continue;
                auto* pcSym = symTab_.lookup(ctrl.controlName + "_PanelClick");
                auto* pdSym = symTab_.lookup(ctrl.controlName + "_PanelDblClick");
                if (!pcSym && !pdSym) continue;
                std::string sbNameLower = ctrl.controlName;
                std::transform(sbNameLower.begin(), sbNameLower.end(), sbNameLower.begin(), ::tolower);
                std::string sbHwndVar = knownControlArrays_.count(sbNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                // (code, handler) 对: NM_CLICK=-2 → PanelClick, NM_DBLCLK=-6 → PanelDblClick
                for (auto evt : { std::make_pair(-2, pcSym), std::make_pair(-6, pdSym) }) {
                    if (!evt.second) continue;
                    std::string fn = cProcName(evt.second->name, AccessLevel::Private);
                    c_.emitLine("if (pNM42->code == " + std::to_string(evt.first)
                                + " && (void*)pNM42->hwndFrom == " + sbHwndVar + ") {");
                    c_.indent();
                    c_.emitLine("extern void " + fn + "(void*);");
                    c_.emitLine("int32_t vb6_sbPnl4 = vb6_StatusBar_OnNotify((void*)"
                                + sbHwndVar + ", " + std::to_string(evt.first)
                                + ", (void*)lParam);");
                    c_.emitLine("if (vb6_sbPnl4 > 0) {");
                    c_.indent();
                    c_.emitLine("void* vb6_sbPanel4 = vb6_StatusBar_PanelAt((void*)"
                                + sbHwndVar + ", vb6_sbPnl4);");
                    c_.emitLine("if (vb6_sbPanel4) " + fn + "(vb6_sbPanel4);");
                    c_.dedent();
                    c_.emitLine("}");
                    c_.dedent();
                    c_.emitLine("}");
                }

            }
            // C30-2: TabStrip 的 _Click **不走这条 WM_NOTIFY**。
            // 理由一（行为）：VB6 的 TabStrip.Click 是“控件被点了一下”，点已选中的标签也应响；
            //   TCN_SELCHANGE(-551) 只在选中项**真的换了**时来，拿它当 Click 会漏报。
            // 理由二（已实测）：生成码里 TabStrip 走通用子类 vb6_ctrl_subproc_<名>，
            //   `if (msg == WM_LBUTTONUP) …_Click()` 那一路已经能把它发出来
            //   （.build/probe/verify_tab.ps1：clicks 逐次 +1）。
            // 两条如果都接就是一次点击两声 Click。RTL 的 vb6_TabStrip_OnNotify / SimSelect
            // 留给无头判据与以后真的需要区分“变页”的场合，不在本条派发链上。
            // ---- C29-8c: TreeView 的 NodeClick / Expand / Collapse ----
            // TVN_SELCHANGEDW(-451) 走 NodeClick；TVN_ITEMEXPANDEDW(-455) 按 action 分给
            // Expand / Collapse。通知负载 NMTREEVIEWW 里的 itemNew.hItem 由 RTL 折成 1 基
            // 节点序号，再拿 vb6_TreeView_NodeAt 造出 Node 对象回调 —— VB6 的处理器参数就
            // 是这个对象:
            //   Sub TreeView1_NodeClick(ByVal Node As Node)
            //   Sub TreeView1_Expand(ByVal Node As Node)   /   _Collapse 同形
            // 形状与上面 ListView / StatusBar 那两条完全同构 (共用同一个 anyNotify 分支)。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::TreeView) continue;
                auto* ncSym = symTab_.lookup(ctrl.controlName + "_NodeClick");
                auto* exSym = symTab_.lookup(ctrl.controlName + "_Expand");
                auto* coSym = symTab_.lookup(ctrl.controlName + "_Collapse");
                if (!ncSym && !exSym && !coSym) continue;
                std::string tvNameLower = ctrl.controlName;
                std::transform(tvNameLower.begin(), tvNameLower.end(), tvNameLower.begin(), ::tolower);
                std::string tvHwndVar = knownControlArrays_.count(tvNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                // wantExp == 999 = 这条不看 action (NodeClick)；否则 -1 = 展开、0 = 折回。
                struct TvEvt { int32_t code; Symbol* sym; const char* tag; int32_t wantExp; };
                TvEvt tvEvts[] = {
                    { -451, ncSym, "nc8c", 999 },
                    { -455, exSym, "ex8c",  -1 },
                    { -455, coSym, "co8c",   0 } };
                for (const TvEvt& ev : tvEvts) {
                    if (!ev.sym) continue;
                    std::string fn = cProcName(ev.sym->name, AccessLevel::Private);
                    // ev.tag 是 const char* —— 与字面量直接相加就是"两个指针相加" (C2110)，
                    // 先把中段包成 std::string 再拼。
                    std::string vIdx = std::string("vb6_tvIdx8c_") + ev.tag;
                    std::string vNode = std::string("vb6_tvNode8c_") + ev.tag;
                    c_.emitLine("if (pNM42->code == " + std::to_string(ev.code)
                                + " && (void*)pNM42->hwndFrom == " + tvHwndVar + ") {");
                    c_.indent();
                    c_.emitLine("extern void " + fn + "(void*);");
                    c_.emitLine("int32_t " + vIdx + " = vb6_TreeView_NotifyNodeIndex((void*)"
                                + tvHwndVar + ", (void*)lParam);");
                    if (ev.wantExp == 999)
                        c_.emitLine("if (" + vIdx + " > 0) {");
                    else
                        c_.emitLine("if (" + vIdx + " > 0 && vb6_TreeView_NotifyExpanded("
                                    + "(void*)lParam) == " + std::to_string(ev.wantExp) + ") {");
                    c_.indent();
                    c_.emitLine("void* " + vNode + " = vb6_TreeView_NodeAt((void*)"
                                + tvHwndVar + ", " + vIdx + ");");
                    c_.emitLine("if (" + vNode + ") " + fn + "(" + vNode + ");");
                    c_.dedent();
                    c_.emitLine("}");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
            // ---- C29-5c: Toolbar 的 ButtonMenuClick ----
            // TBN_DROPDOWN(-710) 只有带下拉箭头的按钮 (VB6 的 Style 5 = BTNS_DROPDOWN) 发得
            // 出来；hdr.idFrom 就是那颗按钮的 idCommand —— 与 WM_COMMAND 那一路同一个值，
            // 所以造对象照用 vb6_Toolbar_ButtonAt:
            //   Sub Toolbar1_ButtonMenuClick(ByVal Button As Button)
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::Toolbar) continue;
                auto* mcSym = symTab_.lookup(ctrl.controlName + "_ButtonMenuClick");
                if (!mcSym) continue;
                std::string mcNameLower = ctrl.controlName;
                std::transform(mcNameLower.begin(), mcNameLower.end(), mcNameLower.begin(), ::tolower);
                std::string tbHwndVar = knownControlArrays_.count(mcNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                std::string mcFn = cProcName(mcSym->name, AccessLevel::Private);
                c_.emitLine("if (pNM42->code == -710 && (void*)pNM42->hwndFrom == " + tbHwndVar + ") {");
                c_.indent();
                c_.emitLine("extern void " + mcFn + "(void*);");
                c_.emitLine("void* vb6_tbMenuBtn5c = vb6_Toolbar_ButtonAt((void*)" + tbHwndVar
                            + ", (int32_t)pNM42->idFrom);");
                c_.emitLine("if (vb6_tbMenuBtn5c) " + mcFn + "(vb6_tbMenuBtn5c);");
                c_.dedent();
                c_.emitLine("}");
            }
            // ---- C29-DT-c: DTPicker 的 Change / DropDown / CloseUp ----
            // 三条都由 DTN_* 通知来 (SDK: DTN_FIRST2 = (0U-753U)，本机那份头逐条对过)：
            //   DTN_DATETIMECHANGE = -759   DTN_DROPDOWN = -754   DTN_CLOSEUP = -753
            // 与 ListView / TreeView 那两条的**关键差别**：VB6 的这三个处理器都没有参数
            //   Sub DTPicker1_Change()   /   _DropDown()   /   _CloseUp()
            // 所以不需要按负载造成员对象，认来源 (hwndFrom) + 分流 (code) 就是全部工作。
            // DTN_DATETIMECHANGE 的负载里那位 dwFlags (GDT_VALID / GDT_NONE) 这里刻意**不读**:
            // VB6 的 Change 对"勾掉复选框"和"拨了日期"一视同仁，两条都是"值变了"。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::DTPicker) continue;
                struct DtEvt { int32_t code; const char* evt; const char* tag; };
                const DtEvt dtEvts[] = { { -759, "_Change", "chg" },
                                         { -754, "_DropDown", "drp" },
                                         { -753, "_CloseUp", "clu" } };
                std::string dtNameLower = ctrl.controlName;
                std::transform(dtNameLower.begin(), dtNameLower.end(), dtNameLower.begin(), ::tolower);
                std::string dtHwndVar = knownControlArrays_.count(dtNameLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                for (const DtEvt& ev : dtEvts) {
                    auto* evSym = symTab_.lookup(ctrl.controlName + ev.evt);
                    if (!evSym) continue;
                    std::string dtFn = cProcName(evSym->name, AccessLevel::Private);
                    c_.emitLine("if (pNM42->code == " + std::to_string(ev.code)
                                + " && (void*)pNM42->hwndFrom == " + dtHwndVar + ") {");
                    c_.indent();
                    c_.emitLine("{ extern void " + dtFn + "(); " + dtFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
            // ---- C29-MV-c: MonthView 的 DateClick ----
            // 原生一条 MCN_SELCHANGE(-749)，负载 NMSELCHANGE{nmhdr, stSelStart, stSelEnd}。
            // 与 DT-c 那三条的**关键差别**：VB6 这条处理器带一个 Date 参数
            //   Sub MonthView1_DateClick(ByVal DateSelected As Date)
            // ⇒ 要把负载折成 Date（vb6_MV_NotifyDate 干这件事）再传出去。
            // ⚠ **ABI 由 ByVal 决定**（实测：形状写错时 x64 侥幸读数正确、x86 当场错值）——
            //   cgen_decl_proc.cpp:94 那条规则是"ByVal ⇒ 原样传值，非 ByVal(即 ByRef) ⇒ 传指针",
            //   所以 Form_MouseDown 那批**没写 ByVal** 的参数才是 int16_t*/float*, 而这条
            //   `ByVal DateSelected As Date` 的定义发的是 `double DateSelected` ⇒ 按值传。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::MonthView) continue;
                auto* mvSym = symTab_.lookup(ctrl.controlName + "_DateClick");
                if (!mvSym) continue;
                std::string mvNLower = ctrl.controlName;
                std::transform(mvNLower.begin(), mvNLower.end(), mvNLower.begin(), ::tolower);
                std::string mvNHwnd = knownControlArrays_.count(mvNLower)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                std::string mvFn = cProcName(mvSym->name, AccessLevel::Private);
                c_.emitLine("if (pNM42->code == -749 && (void*)pNM42->hwndFrom == "
                            + mvNHwnd + ") {");
                c_.indent();
                c_.emitLine("extern void " + mvFn + "(double);");
                c_.emitLine(mvFn + "(vb6_MV_NotifyDate((void*)lParam));");
                c_.dedent();
                c_.emitLine("}");
            }
            // ---- C29-RT-d: RichTextBox 的 SelChange ----
            // EN_SELCHANGE = 0x0702 = 1794（richedit.h:526，**正数** —— 这一族的码都不取负，
            // 与 DTN_*/MCN_*/TVN_* 那批 (0U-n) 反着来，抄惯 comctl32 的人最容易在这里写错号）。
            // VB6 这条处理器没有参数（Sub RichTextBox1_SelChange()），所以又不需要造负载对象。
            // 掩码前提见 vb6_RTB_Init 那段；同一事件的 WM_COMMAND/1815 那条 arm 在
            // cgen_form_wndproc_create.inc —— 原生到底走哪一条不稳定（实测同产物连跑三次
            // 1 次 1794 / 2 次 1815），所以两条都接；判据各钉一条，见夹具的 SimNotify 那几行。
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::RichTextBox) continue;
                auto* rtSelSym = symTab_.lookup(ctrl.controlName + "_SelChange");
                if (!rtSelSym) continue;
                std::string rtLower42 = ctrl.controlName;
                std::transform(rtLower42.begin(), rtLower42.end(), rtLower42.begin(), ::tolower);
                std::string rtNHwnd = knownControlArrays_.count(rtLower42)
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                std::string rtSelFn = cProcName(rtSelSym->name, AccessLevel::Private);
                c_.emitLine("if (pNM42->code == 1794 && (void*)pNM42->hwndFrom == "
                            + rtNHwnd + ") {");
                c_.indent();
                // Fix 258: 同 create.inc 那条 arm —— 实参个数按**处理器自己的形参表**交
                // (零参那一形在夹具 tests/ctrlrichtextbox/RtfForm.frm:560 就是这个形状,
                //  且是既有 EMITC-SHAPE 针钉住的; 声明了 3 个形参的处理器才是 C2198 现场)。
                // 选区从 RTL 取, SelType 交 0。
                const size_t nSel258 = rtSelSym->P().params.size();
                if (nSel258 == 0) {
                    c_.emitLine("{ extern void " + rtSelFn + "(); " + rtSelFn + "(); }");
                } else {
                    std::string selArgs258 = "(int16_t)0";
                    std::string selPre258;
                    if (nSel258 >= 2) {
                        selPre258 = "int32_t vb6_rtSelS258 = vb6_RTB_GetSelStart((void*)"
                                     + rtNHwnd + "); ";
                        selArgs258 += ", vb6_rtSelS258";
                    }
                    if (nSel258 >= 3) {
                        selArgs258 += ", (int32_t)(vb6_rtSelS258 + vb6_RTB_GetSelLength((void*)"
                                      + rtNHwnd + "))";
                    }
                    c_.emitLine("{ extern void " + rtSelFn + "(); " + selPre258
                                + rtSelFn + "(" + selArgs258 + "); }");
                }
                c_.dedent();
                c_.emitLine("}");
            }
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }

    // WM_CLOSE: 调用Form_Unload判断是否允许关闭
    c_.emitLine("case WM_CLOSE: {");
    c_.indent();
    {
        std::string formUnloadFn = cProcName(std::string(formEvtBase334) + "_Unload", AccessLevel::Private);
        auto* formUnloadSym2 = symTab_.lookup(std::string(formEvtBase334) + "_Unload");
        std::string queryUnloadFn = cProcName(std::string(formEvtBase334) + "_QueryUnload", AccessLevel::Private);
        auto* quSym = symTab_.lookup(std::string(formEvtBase334) + "_QueryUnload");
        if (formUnloadSym2 || quSym) {
            // 生成trampoline: 桥接 int(*)(void) 回调和 void(int16_t*) VB6签名
            std::string trampoline = formUnloadFn + "_trampoline";
            // czUI fix (3DMenu 关闭卡顿): 先标记"卸载中"。Form_Unload 里常见的
            // `Me.Cls: Unload Me` 在 VB6 里第二次 Unload 是空操作; 不标记的话
            // vb6_UnloadForm 再发 WM_CLOSE ⇒ WM_CLOSE→Form_Unload→Unload Me→WM_CLOSE
            // 无限重入, 关窗卡一拍。RTL 的 vb6_UnloadForm 见此标记直接返回。
            c_.emitLine("SetPropW(hwnd, L\"VB6_Unloading\", (HANDLE)1);");
            // P18-B: Form_QueryUnload - check if close is allowed before Unload.
            // 必须独立于 Form_Unload 是否实现：只有 QueryUnload 的窗体（如未保存提示）
            // 同样要在 WM_CLOSE 时执行并可取消关闭。
            if (quSym) {
                c_.emitLine("{ int16_t vb6_cancel = 0; int16_t vb6_unloadmode = 0; /* 0=vbFormControlMenu */");
                c_.emitLine("extern void " + queryUnloadFn + "(int16_t*, int16_t*); " + queryUnloadFn + "(&vb6_cancel, &vb6_unloadmode);");
                c_.emitLine("if (vb6_cancel != 0) { RemovePropW(hwnd, L\"VB6_Unloading\"); return 0; } /* Cancel close */ }");
            }
            if (formUnloadSym2) {
                c_.emitLine("vb6_SetFormUnloadCallback((void*)" + trampoline + ");");
                c_.emitLine("if (vb6_QueryFormUnload() == 0) {");
                c_.indent();
                c_.emitLine("DestroyWindow(hwnd);");
                c_.dedent();
                c_.emitLine("} else {");
                c_.emitLine("  RemovePropW(hwnd, L\"VB6_Unloading\");  /* 关闭被 Form_Unload 取消, 解除标记 */");
                c_.emitLine("}");
            } else {
                c_.emitLine("DestroyWindow(hwnd);");
            }
        } else {
            c_.emitLine("DestroyWindow(hwnd);");
        }
    }
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");
    // WM_DESTROY: PostQuitMessage (如果是主窗体)
    c_.emitLine("case WM_DESTROY: {");
    c_.indent();
    c_.emitLine("vb6_Forms_Unregister((void*)hwnd);");
    // P18-F: 移除所有控件子类化
    {
        // ⚠ 这一句判据在仓里有**三份**（这里 + frame_menu 的"装" + subclass 的"发 arm"），
        // 不同步就是"装了不拆"或"发了不装"。C29-SL-g 把三份一起对齐：焦点档改成按
        // "有没有另一条原生来源"排除，并补上 C29-SL-d 那一条 `_Click`（上一批只同步了
        // 前两份，这一份漏了 —— 漏了不会崩，只是拆的时候少拆一枚，记在这里免得再漏）。
        // C29-SL-n（账 #141）: 这份「要不要子类化」原本在这里又抄了一遍，而且比发 arm 那一趟
        // 少了 `_DblClick` 与 `_Paint` ⇒ 只挂这两条处理器之一的控件，子类过程与消息臂都生成了、
        // 却一次也没被 install（编得过、永不触发）。三份现在共用 controlNeedsSubclass。
        auto needsSubclass = [&](const FrmControl& ctrl) -> bool {
            return controlNeedsSubclass(ctrl);
        };
        std::unordered_set<std::string> subEmitted;
        for (const auto& ctrl : frmDesc.formControl.children) {
            std::string ctrlNameLower = ctrl.controlName;
            std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
            if (subEmitted.count(ctrlNameLower)) continue;
            subEmitted.insert(ctrlNameLower);
            if (!needsSubclass(ctrl)) continue;
            if (knownControlArrays_.count(ctrlNameLower)) {
                c_.emitLine("{ int vb6_si; for (vb6_si = 0; vb6_si < VB6_CTRLARR_MAX; vb6_si++) {");
                c_.emitLine("  void* vb6_sub_hwnd = vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", vb6_si);");
                c_.emitLine("  if (vb6_sub_hwnd) vb6_RemoveControlSubclass(vb6_sub_hwnd); } }");
            } else {
                c_.emitLine("vb6_RemoveControlSubclass((void*)vb6_hwnd_" + cIdent(ctrl.controlName) + ");");
            }
        }
        // P0-5修复: 容器内子控件（账 #167: 这一份「谁是容器」抄得比"装"那一趟还少 ——
        // 只有 Frame ⇒ PictureBox / SSTab 的孩子在 install 那一趟发了子类化、这里不拆。
        // 三份合到 controlIsContainerType 这一个出口。）
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (!controlIsContainerType(ctrl)) continue;
            for (const auto& child : ctrl.children) {
                std::string childNameLower = child.controlName;
                std::transform(childNameLower.begin(), childNameLower.end(), childNameLower.begin(), ::tolower);
                if (subEmitted.count(childNameLower)) continue;
                subEmitted.insert(childNameLower);
                if (!needsSubclass(child)) continue;
                if (knownControlArrays_.count(childNameLower)) {
                    // 富贵竹 FIX-009: 数组控件声明侧只有 vb6_arr_<名>, 没有 vb6_hwnd_<名>;
                    // 旧发码引用未声明变量 ⇒ C2065, 而且只拆一个元素。与安装侧同一口径循环。
                    c_.emitLine("{ int vb6_si; for (vb6_si = 0; vb6_si < VB6_CTRLARR_MAX; vb6_si++) {");
                    c_.emitLine("  void* vb6_sub_hwnd = vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", vb6_si);");
                    c_.emitLine("  if (vb6_sub_hwnd) vb6_RemoveControlSubclass(vb6_sub_hwnd); } }");
                } else {
                    c_.emitLine("vb6_RemoveControlSubclass((void*)vb6_hwnd_" + cIdent(child.controlName) + ");");
                }
            }
        }
    }
    // M12-FIX: Cleanup Form.Picture and Form.Icon from .frx
    {
        auto picIt = frmDesc.formControl.properties.find("Picture");
        if (picIt != frmDesc.formControl.properties.end() && picIt->second.type == FrmValueType::FrxReference && frxLoaded) {
            c_.emitLine("{ HANDLE vb6_bg = GetPropW(hwnd, L\"VB6_Picture\");");
            c_.emitLine("  if (vb6_bg) { DeleteObject(vb6_bg); RemovePropW(hwnd, L\"VB6_Picture\"); } }");
        }
        auto iconIt = frmDesc.formControl.properties.find("Icon");
        if (iconIt != frmDesc.formControl.properties.end() && iconIt->second.type == FrmValueType::FrxReference && frxLoaded) {
            c_.emitLine("{ HANDLE vb6_ico = (HANDLE)SendMessageW(hwnd, WM_GETICON, ICON_BIG, 0);");
            c_.emitLine("  if (vb6_ico) DestroyIcon((HICON)vb6_ico); }");
        }
    }
    // Fix 144: 只有**启动窗体**的 WM_DESTROY 才 PostQuitMessage.
    // 此前无条件投 WM_QUIT: 用 Show vbModal 打开的子窗体一旦销毁就把主消息循环
    // 一起结束掉 — 症状是"点按钮打开子窗体后整个程序退出" (退出码 0).
    // Startup="Sub Main" 时由 main 返回结束进程, 窗体都不投.
    {
        bool postQuit = true;
        if (!startupObject_.empty()) {
            std::string so = Symbol::toLower(startupObject_);
            std::string fn = Symbol::toLower(formName);
            std::string modLower = Symbol::toLower(moduleName_);
            postQuit = (so == fn || so == modLower);
            if (so == "sub main") postQuit = false;
        }
        if (postQuit) {
            // C30-9 实测：这里原先是 PostQuitMessage(0)，而 WM_QUIT 投进队列就撤不回 ——
            // frmlogin 的 `Unload Me` 紧跟 `Main.Show`（同一事件）时，主窗体刚建完就被这条
            // 旧 quit 收工，进程退出码 0、登录“成功但窗口闪没”。改成运行时挂起意头：
            // 泵顶每轮重新问 `vb6_Forms_QuitPending()`，而 `Main.Show` 一走 Register
            // 就把它撤销（见 vb6rtl_system.c 的 g_formQuitPending）。
            c_.emitLine("vb6_Forms_RequestQuit();  /* Fix 144/C30-9: 启动窗体销毁 ⇒ 请求退出 (延迟到泵顶判) */");
        }
    }
    // P20-43: Form_Terminate —— VB6 语义是"窗体实例被销毁时最后触发"。
    // 挂在 WM_DESTROY 里、PostQuitMessage 之前, 这是窗体生命周期的最后一站。
    {
        auto* termSym43 = symTab_.lookup(formName + "_Terminate");
        if (!termSym43) termSym43 = symTab_.lookup("Form_Terminate");
        if (termSym43) {
            std::string termFn43 = cProcName(termSym43->name, AccessLevel::Private);
            c_.emitLine("{ extern void " + termFn43 + "(); " + termFn43 + "(); }");
        }
    }
    // P20-44: 窗体销毁时撤销该窗体控件的 OLE 放置目标登记 (RevokeDragDrop 对
    // 已销毁的 hwnd 无害, 但不清表会留悬垂 hwnd 在 g_targets 里)。
    c_.emitLine("vb6_OLEDrop_RevokeAll();");
    // 账 (ucTreeView 重复点击刀, 2026-11-07): 窗体销毁后必须把默认实例的三个槽
    // 复位成「未加载」。此前不清 ⇒ 第二次 `F.Show` 拿到的是已销毁的 hwnd:
    //   · `vb6_form_load_F` 见 hwnd 非空直接早退 (Form_Load 不重跑);
    //   · `ShowWindow`/事件派发打在死句柄上 ⇒ 点了没反应 (OPEN-FAIL);
    //   · 该 hwnd 值被系统复用给别的窗口时, 后续 WM_COMMAND 全打错对象。
    // 实测 (UC 五窗夹具, 连续 3 轮): 第 1 轮 5 窗全开, 第 2/3 轮全部 OPEN-FAIL,
    // 且销毁后读回 hwnd=0x1bf0bb8 / formLoaded=1。VB6 语义 = Unload 之后默认实例
    // 回到未加载, 下次引用隐式重载 ⇒ 这里在 Form_Terminate 之后统一清空。
    c_.emitLine("vb6_hwnd_" + cIdent(formName) + " = NULL;");
    c_.emitLine("vb6_formLoaded_" + cIdent(formName) + " = 0;");
    c_.emitLine("vb6_formLoading_" + cIdent(formName) + " = 0;");
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // P14.4.1b: WM_HSCROLL / WM_VSCROLL - ScrollBar事件
    c_.emitLine("case WM_HSCROLL:");
    c_.emitLine("case WM_VSCROLL: {");
    c_.indent();
    // 账 (TeeChart Chart display 夹具): HScroll/VScroll/Slider 可以住在 Frame/PictureBox
    // 里（.frm 的 Begin 嵌套）。原来只扫 frmDesc.formControl.children 的顶层 ⇒ 本例
    // HScroll4 在 Frame8 里，生成出来的 case 是**空的**，程序化 Value 的 Change 一条
    // 也派发不出去（实测：Panel.MarginRight 丢失 → 图表整体右移 12px）。这里与 WM_COMMAND
    // 那趟同样递归（含 UC 容器的子控件，但 UC 子控件的句柄/事件在 .ctl 模块，跳过）。
    std::vector<const FrmControl*> scrollCtrlsM3;
    {
        auto collectM3 = [&](auto&& self, const FrmControl& container) -> void {
            for (const auto& child : container.children) {
                if (child.controlType == FrmControlType::Menu) continue;
                if (findUserControlSpec(child.controlTypeName)) continue;
                if (child.controlType == FrmControlType::HScrollBar
                    || child.controlType == FrmControlType::VScrollBar
                    || child.controlType == FrmControlType::FlatScrollBar
                    || child.controlType == FrmControlType::Slider)
                    scrollCtrlsM3.push_back(&child);
                if (!child.children.empty() && controlIsContainerType(child))
                    self(self, child);
            }
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::HScrollBar
                || ctrl.controlType == FrmControlType::VScrollBar
                || ctrl.controlType == FrmControlType::FlatScrollBar
                || ctrl.controlType == FrmControlType::Slider)
                scrollCtrlsM3.push_back(&ctrl);
            if (!ctrl.children.empty() && controlIsContainerType(ctrl))
                collectM3(collectM3, ctrl);
        }
    }
    bool hasScrollBar = !scrollCtrlsM3.empty();
    if (hasScrollBar) {
    c_.emitLine("{ void* scrollHwnd = (void*)lParam; int scrollCode = LOWORD(wParam);");
    // b830: 原生 ScrollBar 的用户滚动通知先按 Win32 标准语义把位置落到控件上，
    // 再派发 VB6 的 Change/Scroll，否则 _Change 里读 Value 仍是旧值。
    c_.emitLine("vb6_ScrollBarApplyNotify(scrollHwnd, wParam);");
    // C29-SL-k: VB6 的 Slider 在拖滑块时把那颗气泡摆出来（ISlider.Text = 0x0010 就是气泡里那句
    // 串），而原生轨道条自己那枚 TBS_TOOLTIPS 服务不了自定义串（实测 slmeasure17.c：它自带一条
    // 工具、TTM_POP 无头里什么都不触发）⇒ 气泡由 RTL 自己持一枚 TRACK 型 tooltip 来摆。
    // 这一条**只发一次、不按控件展开**：RTL 里按窗口类名把 ScrollBar 筛掉。值取 wParam 高字
    // （实测 4/5 两档带新值、8 那档为 0 ⇒ 传 0 时 RTL 自己现问 TBM_GETPOS）。
    bool hasSlider = false;
    for (const FrmControl* sl : scrollCtrlsM3) {
        if (sl->controlType == FrmControlType::Slider) { hasSlider = true; break; }
    }
    if (hasSlider)
        c_.emitLine("vb6_Slider_BubbleNotify(scrollHwnd, scrollCode, HIWORD(wParam));");
    for (const FrmControl* ctrlPtr : scrollCtrlsM3) {
        const FrmControl& ctrl = *ctrlPtr;
        if (ctrl.controlType == FrmControlType::HScrollBar || ctrl.controlType == FrmControlType::VScrollBar
            || ctrl.controlType == FrmControlType::FlatScrollBar) {
            std::string ctrlHwnd = "vb6_hwnd_" + cIdent(ctrl.controlName);
            // 控件数组: 没有 `vb6_hwnd_VScroll1` 这一枚, 句柄在 `vb6_arr_VScroll1` 里按元素取;
            // `_Scroll/_Change` 处理器首形参是 Index (Form1.frm:1305), 调用必须带元素下标。
            const bool sbIsArr = knownControlArrays_.count(Symbol::toLower(ctrl.controlName)) > 0;
            if (sbIsArr) {
                const int sbIdx = ctrl.index >= 0 ? ctrl.index : 0;
                ctrlHwnd = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", "
                         + std::to_string(sbIdx) + ")";
            }
            std::string scrollFn = eventHandlerFn(ctrl.controlName, "_Scroll");
            std::string changeFn = eventHandlerFn(ctrl.controlName, "_Change");
            bool hasScroll = symTab_.lookup(ctrl.controlName + "_Scroll") != nullptr;
            bool hasChange = symTab_.lookup(ctrl.controlName + "_Change") != nullptr;
            c_.emitLine("if (scrollHwnd == (void*)" + ctrlHwnd + ") {");
            c_.indent();
            if (hasScroll) c_.emitLine("if (scrollCode == 5 || scrollCode == 4) " + vb6CtrlEvCallText(scrollFn, sbIsArr, ctrl.index));
            // 账 (TeeChart 夹具): 没挂 _Scroll 时不能发射裸 else（同 C2181）。原来只对顶层控件
            // 展开，只要顶层每一枚都恰好有 _Scroll 就看不出来；递归进 Frame 后本例 8 枚
            // 只有 _Change ⇒ 从前的写法当场编译失败。无 _Scroll 就无条件调 _Change。
            if (hasChange) {
                if (hasScroll) c_.emitLine("else " + vb6CtrlEvCallText(changeFn, sbIsArr, ctrl.index));
                else c_.emitLine(vb6CtrlEvCallText(changeFn, sbIsArr, ctrl.index));
            }
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // C29-SL-c: Slider 的 Change / Scroll —— 同一条通道、同一扇认来源的门。
    // 两条分法都在 RTL 那边定（029 §C29-SL-c 有实测理由）：Change 问"值真的变了没"
    // （`vb6_Slider_FireChange` 自带基准，拖拽中那串 TB_THUMBTRACK 因此连续触发），
    // Scroll 只认滑块那两档（4/5），与上面 ScrollBar 已发货的口径同一档。
    for (const FrmControl* ctrlPtr : scrollCtrlsM3) {
        const FrmControl& ctrl = *ctrlPtr;
        if (ctrl.controlType != FrmControlType::Slider) continue;
        // G4/M2: 工程内 UserControl 的名字里带 "slider" 就会被 parseControlType 判成 Slider
        // (frm_parser_util.cpp:206 pdSlider)，但它的 Change/Scroll 由 UC sink thunk 派发 ——
        // thunk 已经把元素下标实参化了。这里再发一份既是 C2198，修好后还会重复派发 ⇒
        // 与上面子控件收集那趟的口径对齐 (同一条 findUserControlSpec 门)，直接跳过。
        if (findUserControlSpec(ctrl.controlTypeName)) continue;
        std::string slHwnd = "vb6_hwnd_" + cIdent(ctrl.controlName);
        std::string slScrollFn = eventHandlerFn(ctrl.controlName, "_Scroll");
        std::string slChangeFn = eventHandlerFn(ctrl.controlName, "_Change");
        Symbol* slScrollSym = symTab_.lookup(ctrl.controlName + "_Scroll");
        Symbol* slChangeSym = symTab_.lookup(ctrl.controlName + "_Change");
        if (!slScrollSym && !slChangeSym) continue;
        // 控件数组: 没有 `vb6_hwnd_<name>` 这一枚，句柄按元素取 (与 ScrollBar 臂同一口径)。
        const bool slIsArr = knownControlArrays_.count(Symbol::toLower(ctrl.controlName)) > 0;
        if (slIsArr) {
            const int slIdx = ctrl.index >= 0 ? ctrl.index : 0;
            slHwnd = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", "
                   + std::to_string(slIdx) + ")";
        }
        c_.emitLine("if (scrollHwnd == (void*)" + slHwnd + ") {");
        c_.indent();
        // FireChange 只在**真挂了 Change 处理器**时才调：它会推进基准，白调一次等于吞掉一条 Change。
        if (slChangeSym)
            c_.emitLine("if (vb6_Slider_FireChange((void*)" + slHwnd + ")) "
                        + eventIndexCallText(slChangeFn, slChangeSym, slIsArr ? ctrl.index : -1));
        if (slScrollSym)
            c_.emitLine("if (scrollCode == 4 || scrollCode == 5) "
                        + eventIndexCallText(slScrollFn, slScrollSym, slIsArr ? ctrl.index : -1));
        c_.dedent();
        c_.emitLine("}");
    }
    c_.emitLine("}");
    }
    // P16: WithEvents HScrollBar/VScrollBar事件分发
    for (const auto& we : knownWithEventsCtrlVars_) {
        if (we.second == FrmControlType::HScrollBar || we.second == FrmControlType::VScrollBar) {
            std::string varName = knownWithEventsCtrlOrigNames_.count(we.first) ? knownWithEventsCtrlOrigNames_[we.first] : cIdent(we.first);
            auto* scrollSym = symTab_.lookup(we.first + "_scroll");
            auto* changeSym = symTab_.lookup(we.first + "_change");
            c_.emitLine("if (" + varName + " != NULL && (void*)" + varName + " == scrollHwnd) {");
            c_.indent();
            if (scrollSym) {
                std::string scrollFn = cProcName(scrollSym->name, AccessLevel::Private);
                c_.emitLine("if (scrollCode == 5 || scrollCode == 4) { extern void " + scrollFn + "(); " + scrollFn + "(); }");
            }
            if (changeSym) {
                std::string changeFn = cProcName(changeSym->name, AccessLevel::Private);
                c_.emitLine("else { extern void " + changeFn + "(); " + changeFn + "(); }");
            }
            c_.dedent();
            c_.emitLine("}");
        }
    }    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // P14.4.1d: WM_SIZE -> Form_Resize() (仅当处理器存在时生成)
    {
        std::string resizeFn = cProcName(std::string(formEvtBase334) + "_Resize", AccessLevel::Private);
        // 守卫只认**本模块自有**的处理器 (与 cgen_form_show.inc rev29 同批) ——
        // 裸名 lookup 会命中跨模块注入的别家 Form_Resize ⇒ LNK2019。
        auto hasOwnResizeWp = [&](const char* nm) -> bool {
            Symbol* sWp = symTab_.lookupModule(nm);
            return sWp && !sWp->isExternal;
        };
        if (hasOwnResizeWp((formName + "_Resize").c_str()) || hasOwnResizeWp("Form_Resize")
            || hasOwnResizeWp((std::string(formEvtBase334) + "_Resize").c_str())) {
            c_.emitLine("case WM_SIZE: {");
            c_.indent();
            // Fix 112: Form_Load 由 PostMessage 延迟执行, 而首次 WM_SIZE 在
            // CreateWindow 期间就到 — 若照搬 VB6 的 Load→Resize 顺序, 这里会在
            // Form_Load 之前触发 Form_Resize, 模块级对象 (如 cResizer) 还是
            // Nothing (空指针) · 故 Load 完成前跳过, 由 0x7FF0 分支补一次 Resize.
            //
            // Fix <vbeclipse> rev28: 这个门**只在窗体真的有 Form_Load 时**才该存在。
            // 原来无条件发, 于是**没有 Form_Load 过程的窗体永远过不了这一关**
            // (vb6_formLoaded_X 只能由 0x7FF0 分支置位, 而那整块也被 formLoadSym
            //  门住) ⇒ Form_Resize 一次都不跑。实测 play78 (--arch x86, 探针):
            //  frmViewViews 的 WndProc 只收到 **1 次** WM_SIZE 且 loaded=0,
            //  此后再无 WM_SIZE ⇒ `frmViewViews.frm:66`
            //  `tvwViews.Move 0, 0, ScaleWidth, ScaleHeight` 永不执行,
            //  树控件停在设计期 201x169, 比它 150x387 的窗体还宽 (溢出)。
            //
            // VB6 语义: Form_Resize 与 Form_Load **互相独立** —— 没有 Form_Load
            // 的窗体照样在每次尺寸变化时收到 Form_Resize。所以"等 Load 完成"这个
            // 前置条件只对**有 Load 可等**的窗体成立。
            if (symTab_.lookup(std::string(formEvtBase334) + "_Load")) {
                c_.emitLine("if (!vb6_formLoaded_" + cIdent(formName) + ") break;");
            }
            // Fix <vbeclipse> rev28: 排队到消息循环跑, 不同步跑。
            // WM_SIZE 是 SetWindowPos/MoveWindow 的同步 SendMessage —— 停靠布局里
            // ucPerspective → ucFolder → ViewArea → 视图窗体 一整串嵌套 Move 全在
            // 同一个栈里跑完才返回, 此刻各控件才有**最终**尺寸。同步跑 Form_Resize
            // 就会按中间态摆子控件: 探针实测 frmViewViews 的
            // `tvwViews.Move 0,0,ScaleWidth,ScaleHeight` 拿到 0x0 ⇒ 树被摆成 0x0。
            // 与 UC 侧 vb6_UC_QueueDesignResize (rev23) 同一问题的两个面。
            c_.emitLine("vb6_QueueFormResize(hwnd);  /* Fix <vbeclipse> rev28: defer Form_Resize */");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
            // 排队消息的接住点: 必须排在 default 之前。
            c_.emitLine("case VB6_FORM_FR_MSG: {");
            c_.indent();
            c_.emitLine("vb6_DrainFormResize(hwnd);");
            c_.emitLine("{ extern void " + resizeFn + "(); " + resizeFn + "(); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }

    // P14.4.1e: WM_KEYDOWN/WM_CHAR -> Form_KeyDown/KeyPress (仅当处理器存在时)
    {
        Symbol* keyDownSym = symTab_.lookup(formName + "_KeyDown");
        if (!keyDownSym) keyDownSym = symTab_.lookup("Form_KeyDown");
        std::string keyDownFn = cProcName(keyDownSym ? keyDownSym->name : "Form_KeyDown", AccessLevel::Private);
        if (keyDownSym) {
            c_.emitLine("case WM_KEYDOWN: {");
            c_.indent();
            c_.emitLine("{ int16_t vb6_keyCode = (int16_t)wParam; int16_t vb6_shift = 0; if (GetKeyState(VK_SHIFT) & 0x8000) vb6_shift |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
            c_.emitLine("extern void " + keyDownFn + "(int16_t*, int16_t*); " + keyDownFn + "(&vb6_keyCode, &vb6_shift); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    {
        Symbol* keyPressSym = symTab_.lookup(formName + "_KeyPress");
        if (!keyPressSym) keyPressSym = symTab_.lookup("Form_KeyPress");
        std::string keyPressFn = cProcName(keyPressSym ? keyPressSym->name : "Form_KeyPress", AccessLevel::Private);
        if (keyPressSym) {
            c_.emitLine("case WM_CHAR: {");
            c_.indent();
            c_.emitLine("{ int16_t vb6_keyAscii = (int16_t)wParam;");
            c_.emitLine("extern void " + keyPressFn + "(int16_t*); " + keyPressFn + "(&vb6_keyAscii); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // P18-B: Form_KeyUp (WM_KEYUP)
    {
        Symbol* keyUpSym = symTab_.lookup(formName + "_KeyUp");
        if (!keyUpSym) keyUpSym = symTab_.lookup("Form_KeyUp");
        std::string keyUpFn = cProcName(keyUpSym ? keyUpSym->name : "Form_KeyUp", AccessLevel::Private);
        if (keyUpSym) {
            c_.emitLine("case WM_KEYUP: {");
            c_.indent();
            c_.emitLine("{ int16_t vb6_keyCode = (int16_t)wParam; int16_t vb6_shift = 0; if (GetKeyState(VK_SHIFT) & 0x8000) vb6_shift |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
            c_.emitLine("extern void " + keyUpFn + "(int16_t*, int16_t*); " + keyUpFn + "(&vb6_keyCode, &vb6_shift); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // P18-B: Form_MouseDown/MouseUp/MouseMove (WM_LBUTTONDOWN/UP/MOVE)
    {
        Symbol* mouseDownSym = symTab_.lookup(formName + "_MouseDown");
        if (!mouseDownSym) mouseDownSym = symTab_.lookup("Form_MouseDown");
        Symbol* mouseUpSym = symTab_.lookup(formName + "_MouseUp");
        if (!mouseUpSym) mouseUpSym = symTab_.lookup("Form_MouseUp");
        Symbol* mouseMoveSym = symTab_.lookup(formName + "_MouseMove");
        if (!mouseMoveSym) mouseMoveSym = symTab_.lookup("Form_MouseMove");
        std::string mouseDownFn = cProcName(mouseDownSym ? mouseDownSym->name : "Form_MouseDown", AccessLevel::Private);
        std::string mouseUpFn = cProcName(mouseUpSym ? mouseUpSym->name : "Form_MouseUp", AccessLevel::Private);
        std::string mouseMoveFn = cProcName(mouseMoveSym ? mouseMoveSym->name : "Form_MouseMove", AccessLevel::Private);
        bool hasMouseDown = mouseDownSym != nullptr;
        bool hasMouseUp = mouseUpSym != nullptr;
        bool hasMouseMove = mouseMoveSym != nullptr;
        // P20-43: Form_Click —— VB6 在"按下并抬起"时触发。WM_LBUTTONUP 与 MouseUp
        // 是同一条消息, **不能各自发一个 case** (C2196 case 值重复), 必须并进同一组:
        // 有 MouseUp 处理器就共用它那组 case, 在里面补一次 Click 调用。
        auto* clickSym43 = symTab_.lookup(formName + "_Click");
        if (!clickSym43) clickSym43 = symTab_.lookup("Form_Click");
        bool hasFormClick43 = clickSym43 != nullptr;
        std::string formClickFn43 = hasFormClick43 ? cProcName(clickSym43->name, AccessLevel::Private) : std::string();
        if (hasMouseDown) {
            c_.emitLine("case WM_LBUTTONDOWN: case WM_RBUTTONDOWN: case WM_MBUTTONDOWN: {");
            c_.indent();
            // Fix <c3-menu3d-click>: VB6 在鼠标按下时**捕获鼠标** (SetCapture)。
            // 实证: VB6 的 Form_MouseMove 在按住左键拖出窗体时仍持续触发, 且 X/Y 会出现
            // 负值/超出 ScaleWidth|Height —— 只有持有 capture 才可能。缺这一步时按下与抬起
            // 不配对: 光标只要在抬起的一刻不在本窗体客户区上 (被别的前台窗/图标遮住、
            // 窗体在忙没及时泵消息), 那条 WM_xBUTTONUP 就归别人, `Form_MouseUp` 永不触发
            // ⇒ 应用侧"按下"标志卡在 True (3DMenu 的 Remote.Pressed) ⇒ 标题不再重画、
            // 整屏停在同一帧, 看上去就是"点一下就卡死、不再随点击变化"。
            // capture 保证 DOWN/UP 一定成对回到本窗体, 与 UC 宿主同口径
            // (见 vb6forms/uc/uc_host_window.c)。
            c_.emitLine("SetCapture(hwnd);");
            c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
            c_.emitLine("if (msg == WM_LBUTTONDOWN) vb6_button = 1;");
            c_.emitLine("else if (msg == WM_RBUTTONDOWN) vb6_button = 2;");
            c_.emitLine("else if (msg == WM_MBUTTONDOWN) vb6_button = 4;");
            c_.emitLine("if (wParam & MK_SHIFT) vb6_shift |= 1; if (wParam & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
            c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lParam); float vb6_y = (float)(int16_t)HIWORD(lParam);");
            c_.emitLine("extern void " + mouseDownFn + "(int16_t*, int16_t*, float*, float*); " + mouseDownFn + "(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        } else {
            // 无 Form_MouseDown 处理器的窗体也要捕获, 否则上面的 UP 可能归别人。
            c_.emitLine("case WM_LBUTTONDOWN: case WM_RBUTTONDOWN: case WM_MBUTTONDOWN: SetCapture(hwnd); break;");
        }
        if (hasMouseUp || hasFormClick43) {
            c_.emitLine("case WM_LBUTTONUP: case WM_RBUTTONUP: case WM_MBUTTONUP: {");
            c_.indent();
            // Fix <c3-menu3d-click>: 与上面的 SetCapture 配对。放在用户处理器**之前** ——
            // VB6 语义是"这一拍按钮已抬起, 隐式捕获随之结束"; 处理器内部要自己接着捕获
            // (拖拽类用法) 时, 早放不会把它刚设上的 capture 抹掉。
            c_.emitLine("if (GetCapture() == hwnd) ReleaseCapture();");
            // Fix 161f: 参数计算裸块只在真有 Form_MouseUp 处理器时才发。
            // 此前 "{ int16_t vb6_button ... " 的闭合 "}" 挂在 MouseUp 调用行尾,
            // 工程"只有 Form_Click 没有 Form_MouseUp"时裸块永不闭合 ⇒ 后续所有
            // 函数定义被吞进 WndProc ⇒ C2143/C2065 雪崩 (extlist 实测)。
            if (hasMouseUp) {
                c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
                c_.emitLine("if (msg == WM_LBUTTONUP) vb6_button = 1;");
                c_.emitLine("else if (msg == WM_RBUTTONUP) vb6_button = 2;");
                c_.emitLine("else if (msg == WM_MBUTTONUP) vb6_button = 4;");
                c_.emitLine("if (wParam & MK_SHIFT) vb6_shift |= 1; if (wParam & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lParam); float vb6_y = (float)(int16_t)HIWORD(lParam);");
                c_.emitLine("extern void " + mouseUpFn + "(int16_t*, int16_t*, float*, float*); " + mouseUpFn + "(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }");
            }
            // P20-43: 同一条消息里补 Form_Click (有处理器才发)
            if (hasFormClick43) {
                c_.emitLine("{ extern void " + formClickFn43 + "(); " + formClickFn43 + "(); }");
            }
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        } else {
            // 无 Form_MouseUp/Form_Click 处理器的窗体: 仍要把配对按下时设的捕获放掉,
            // 否则鼠标被本窗体一直攥着, 之后所有点击都到不了别的窗口。
            c_.emitLine("case WM_LBUTTONUP: case WM_RBUTTONUP: case WM_MBUTTONUP: if (GetCapture() == hwnd) ReleaseCapture(); break;");
        }
        if (hasMouseMove) {
            c_.emitLine("case WM_MOUSEMOVE: {");
            c_.indent();
            c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
            c_.emitLine("if (wParam & MK_LBUTTON) vb6_button |= 1; if (wParam & MK_RBUTTON) vb6_button |= 2; if (wParam & MK_MBUTTON) vb6_button |= 4;");
            c_.emitLine("if (wParam & MK_SHIFT) vb6_shift |= 1; if (wParam & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
            c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lParam); float vb6_y = (float)(int16_t)HIWORD(lParam);");
            c_.emitLine("extern void " + mouseMoveFn + "(int16_t*, int16_t*, float*, float*); " + mouseMoveFn + "(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // P18-B: Form_DblClick (WM_LBUTTONDBLCLK)
    {
        // P20-43: 调用名必须取**符号真名**。此前写死 formName + "_DblClick",
        // 而用户写的是 `Form_DblClick` → 定义落在 vb6_Form_DblClick, 调用却发
        // vb6_<窗体名>_DblClick → LNK2019 (与 Activate 同一处缺陷)。
        auto* dblSym43 = symTab_.lookup(formName + "_DblClick");
        if (!dblSym43) dblSym43 = symTab_.lookup("Form_DblClick");
        std::string dblClickFn = dblSym43 ? cProcName(dblSym43->name, AccessLevel::Private) : std::string();
        if (dblSym43) {
            c_.emitLine("case WM_LBUTTONDBLCLK: {");
            c_.indent();
            c_.emitLine("extern void " + dblClickFn + "(); " + dblClickFn + "();");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // P18-B: WM_ACTIVATE -> Form_Activate/Deactivate
    {
        // P20-43: 同 DblClick —— 调用名取符号真名。写死 formName + "_Activate"
        // 会让 `Form_Activate` 的定义 (vb6_Form_Activate) 连不上 → LNK2019。
        auto* actSym43 = symTab_.lookup(formName + "_Activate");
        if (!actSym43) actSym43 = symTab_.lookup("Form_Activate");
        auto* deactSym43 = symTab_.lookup(formName + "_Deactivate");
        if (!deactSym43) deactSym43 = symTab_.lookup("Form_Deactivate");
        bool hasActivate = actSym43 != nullptr;
        bool hasDeactivate = deactSym43 != nullptr;
        if (hasActivate || hasDeactivate) {
            c_.emitLine("case WM_ACTIVATE: {");
            c_.indent();
            // 运行期验收 (KafraDesk frmPopup): CreateWindow 期间控件创建/激活会先把
            // WM_ACTIVATE 送进来, 而 Form_Load 是 0x7FF0 延迟执行的 ⇒ Form_Activate 在
            // Form_Load 之前跑: 模块级状态还是 0 (curMsg=0 而非 -1)、hwnd 槽也还没赋,
            // `SetAlwaysOnTop Me` / `memo(curMsg)` 直接错误 13/9。与 WM_SIZE 同一道门
            // (Fix 112): 有 Form_Load 的窗体等 vb6_formLoaded_<F> 置位后才派发 Activate。
            if (symTab_.lookup(std::string(formEvtBase334) + "_Load")) {
                c_.emitLine("if (!vb6_formLoaded_" + cIdent(formName) + ") break;");
            }
            if (hasActivate) {
                std::string activateFn = cProcName(actSym43->name, AccessLevel::Private);
                // KafraDesk frmPopup: 同线程另一扇窗体 Show/激活时, Windows 会把
                // WM_ACTIVATE(WA_ACTIVE) 送到这扇**尚未可见**的窗体; 此前不看可见性,
                // Form_Activate 在隐藏态就跑起来 (Kafra 的 SetAlwaysOnTop 带
                // SWP_SHOWWINDOW, 于是启动就把记事簿提前弹出来, 且激活态错位)。
                // VB6 语义: 隐藏窗体不触发 Activate, ShowWindow 之后 (WS_VISIBLE 已置)
                // 的激活消息才派发。 */
                c_.emitLine("if (LOWORD(wParam) != WA_INACTIVE && IsWindowVisible(hwnd)) { extern void " + activateFn + "(); " + activateFn + "(); }");
            }
            if (hasDeactivate) {
                std::string deactivateFn = cProcName(deactSym43->name, AccessLevel::Private);
                c_.emitLine("if (LOWORD(wParam) == WA_INACTIVE) { extern void " + deactivateFn + "(); " + deactivateFn + "(); }");
            }
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }
    // ============================================================
    // P20-43: 补齐窗体常用事件 (调用名一律取**符号真名**, 与 Activate 同一修法)。
    // ============================================================
    // Form_Paint (WM_PAINT) —— **已有**: create.inc 的 WM_PAINT 分支里
    // (BeginPaint/EndPaint 之间, 还捎带 OCX 绘制), 那边的命名 bug 已一并修掉,
    // 这里不能再发一个 case, 否则 C2196 case 值重复。
    // Form_GotFocus / Form_LostFocus (WM_SETFOCUS / WM_KILLFOCUS)
    {
        auto* gotSym43 = symTab_.lookup(formName + "_GotFocus");
        if (!gotSym43) gotSym43 = symTab_.lookup("Form_GotFocus");
        auto* lostSym43 = symTab_.lookup(formName + "_LostFocus");
        if (!lostSym43) lostSym43 = symTab_.lookup("Form_LostFocus");
        if (gotSym43) {
            std::string gotFn43 = cProcName(gotSym43->name, AccessLevel::Private);
            c_.emitLine("case WM_SETFOCUS: {");
            c_.indent();
            c_.emitLine("{ extern void " + gotFn43 + "(); " + gotFn43 + "(); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
        if (lostSym43) {
            std::string lostFn43 = cProcName(lostSym43->name, AccessLevel::Private);
            c_.emitLine("case WM_KILLFOCUS: {");
            c_.indent();
            c_.emitLine("{ extern void " + lostFn43 + "(); " + lostFn43 + "(); }");
            c_.emitLine("break;");
            c_.dedent();
            c_.emitLine("}");
        }
    }

    // P24-Timer: WM_TIMER分发 (窗口关联定时器触发)
    c_.emitLine("case WM_TIMER: {");
    c_.indent();
    c_.emitLine("vb6_DispatchTimer((int)wParam);");
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // default: DefWindowProc (P7.7: MDI窗体使用DefFrameProc/DefMDIChildProc)
    // Fix 190: 必须用 W 版。窗口类现在由 RegisterClassExW 注册, 窗体的 Unicode
    // 标志随之打开 —— DefWindowProcA 会把 WM_SETTEXT/WM_GETTEXT 的 **宽字符串**
    // 当 ANSI 字节串处理, 于是标题/文本只剩第一个字符 (实测 Form1 -> "F",
    // 探针窗口 "PROBE" -> "P"; 同文件的控件子类过程本来就用 DefWindowProcW)。
    c_.emitLine("default:");
    c_.indent();
    if (isMDIForm) {
        // 账 #305 第三百四十六刀: Codejock 停靠条共存 —— MDIClient 收进空余带
        c_.emitLine("vb6_MDI_RelayoutClient((void*)hwnd);");
        c_.emitLine("return DefFrameProcW(hwnd, (HWND)vb6_GetMDIClient(hwnd), msg, wParam, lParam);");
    } else if (isMDIChild) {
        c_.emitLine("return DefMDIChildProcW(hwnd, msg, wParam, lParam);");
    } else {
        c_.emitLine("return DefWindowProcW(hwnd, msg, wParam, lParam);");
    }
    c_.dedent();

    c_.dedent();
    c_.emitLine("}");  // switch
    c_.emitLine("return 0;");
    c_.dedent();
    c_.emitLine("}");  // WndProc
    c_.emitBlank();
