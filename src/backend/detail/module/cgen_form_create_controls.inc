// cgen_form_create_controls.inc - emitFormFramework 函数体片段：CreateControls —— 控件树 CreateWindow
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1272~1475 行，逐行未改。

    // --- 控件创建函数 ---
    // 运行期 `Load <UC控件数组>(i)` 的加载器: HostCreate 建宿主 → 登记数组 →
    // ReadProps 重放设计属性包 → Activate → 挂回事件子类。设计属性包在下面
    // CreateControls 的 bag 段里保留到静态槽 (不释放), 供每个新元素重复读取。
    {
        std::unordered_set<std::string> emittedUcLoaders;
        std::function<void(const FrmControl&)> emitUcLoadersRec;
        emitUcLoadersRec = [&](const FrmControl& ctrl) {
            if (findUserControlSpec(ctrl.controlTypeName)) {
                std::string ctlLower = Symbol::toLower(ctrl.controlName);
                std::string ctlClass = knownUserControlCtrlVars_[ctlLower];
                if (!ctlClass.empty() && knownControlArrays_.count(ctlLower)
                    && emittedUcLoaders.insert(ctlLower).second) {
                    int ucL = 0, ucT = 0, ucW = 1000, ucH = 300;
                    auto ucP = c3FindProp(ctrl.properties, "Left");
                    if (ucP != ctrl.properties.end()) ucL = (int)ucP->second.intValue;
                    ucP = c3FindProp(ctrl.properties, "Top");
                    if (ucP != ctrl.properties.end()) ucT = (int)ucP->second.intValue;
                    ucP = c3FindProp(ctrl.properties, "Width");
                    if (ucP != ctrl.properties.end()) ucW = (int)ucP->second.intValue;
                    ucP = c3FindProp(ctrl.properties, "Height");
                    if (ucP != ctrl.properties.end()) ucH = (int)ucP->second.intValue;
                    const FrmFile* spL = findUserControlSpec(ctlClass);
                    bool skipInit = spL && Symbol::toLower(spL->codeSection)
                        .find("sub usercontrol_readproperties") != std::string::npos;
                    bool winless = ucInvisibleAtRuntime(spL);
                    std::string fId = cIdent(formName);
                    std::string cId = cIdent(ctrl.controlName);
                    std::string fnName = "vb6_form_uc_ctrl_load_" + fId + "_" + cId;
                    std::string bagName = "vb6_ucbag_" + fId + "_" + cId;
                    std::string clsId = cIdent(ctlClass);
                    c_.emitLine("static void* " + bagName + " = NULL;");
                    c_.emitLine("void* " + fnName + "(int32_t idx, void* parent, void* hinst) {");
                    c_.indent();
                    c_.emitLine("if (idx < 0 || idx >= VB6_CTRLARR_MAX) return NULL;");
                    c_.emitLine("void* _cur = vb6_CtrlArr_GetAt(&vb6_arr_" + cId + ", idx);");
                    c_.emitLine("if (_cur) return _cur;");
                    c_.emitLine("extern void vb6_" + clsId + "_RegisterHost(void);");
                    c_.emitLine("vb6_" + clsId + "_RegisterHost();");
                    c_.emitLine("char _nm[160];");
                    c_.emitLine("wsprintfA(_nm, \"%s_%d\", \"" + escapeCString(cId) + "\", (int)idx);");
                    if (skipInit) c_.emitLine("vb6_UC_SetSkipInitProps(1);");
                    if (winless) c_.emitLine("vb6_UC_SetWindowless(1);");
                    c_.emitLine("void* _hw = vb6_UC_HostCreate(\"" + escapeCString(ctlClass) + "\", "
                              + std::to_string(ucL) + ", " + std::to_string(ucT) + ", "
                              + std::to_string(ucW) + ", " + std::to_string(ucH)
                              + ", parent, hinst, _nm, idx);");
                    if (winless) c_.emitLine("vb6_UC_SetWindowless(0);");
                    if (skipInit) c_.emitLine("vb6_UC_SetSkipInitProps(0);");
                    c_.emitLine("if (!_hw) return NULL;");
                    if (ucIsControlContainer(spL))
                        c_.emitLine("vb6_UC_SetControlContainer(_hw);");
                    c_.emitLine("vb6_CtrlArr_SetAt(&vb6_arr_" + cId + ", idx, _hw);");
                    c_.emitLine("vb6_UC_Enter(_hw);");
                    if (skipInit) {
                        c_.emitLine("extern void vb6_" + clsId + "_UC_ReadProps(void* me, void** PropBag);");
                        c_.emitLine("{ void* _bag = " + bagName + ";");
                        c_.emitLine("  if (_bag) vb6_" + clsId + "_UC_ReadProps((vb6_cls_" + clsId
                                  + "*)vb6_UC_InstanceOf(_hw), &_bag); }");
                    }
                    if (skipInit) c_.emitLine("vb6_UC_ActivateHost(_hw);");
                    if (knownSubclassCtrls_.count(ctlLower)) {
                        c_.emitLine("SetPropW((HWND)_hw, L\"VB6_CtrlArrIndex\", (HANDLE)(INT_PTR)(idx + 1));");
                        c_.emitLine("vb6_InstallControlSubclass(_hw, (void*)vb6_ctrl_subproc_" + cId + ");");
                    }
                    c_.emitLine("return _hw;");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
            for (const auto& child : ctrl.children) emitUcLoadersRec(child);
        };
        for (const auto& ctrl : frmDesc.formControl.children) emitUcLoadersRec(ctrl);
        c_.emitBlank();
    }
    c_.emitLine("// === " + formName + " CreateControls ===");
    c_.emitLine("void " + createFn + "(void* hwnd, void* hInstance) {");
    c_.indent();
    c_.emitLine("(void)hwnd; (void)hInstance;");
    c_.emitLine("vb6_formLoading_" + cIdent(formName) + " = 1;  /* block events during form init */");
    // 账 (TeeChart 夹具): 只有存在「程序化赋值会派发事件」的控件时才挂闸（判定见
    // formTreeHasEventLoadingUsers）—— 别的窗体一行不发，发码形状不动。
    if (formTreeHasEventLoadingUsers(frmDesc.formControl)) {
        c_.emitLine("vb6_Form_SetLoading((void*)hwnd, 1);  /* 设计期灌入期间不触发 Change/Click */");
    }
    c_.emitLine("vb6_ResetControlId();");
    // b934: 声明顺序 z-order (VB6 先声明者在上): 建控件期间新子窗插到上一枚之下.
    c_.emitLine("vb6_DeclZOrderBegin();");
    c_.emitBlank();

    // P7.6: 初始化控件数组
    for (const auto& kv : knownControlArrays_) {
        // Find the original control name (need non-lowered version)
        for (const auto& ctrl : frmDesc.formControl.children) {
            std::string ctrlNameLower = ctrl.controlName;
            std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
            if (ctrlNameLower == kv.first) {
                c_.emitLine("vb6_CtrlArr_Init(&vb6_arr_" + cIdent(ctrl.controlName) + ");");
                break;
            }
        }
    }
    c_.emitBlank();
    // P20-35: 注册Shape/Line自定义窗口类
    {
        bool hasShape = false, hasLine = false, hasCd = false, hasTmr = false, hasOle = false, hasData = false;
        bool hasWs = false;   // C29-WS-a
bool hasMs = false;   // C30-4 MSComm（同上：身份窗要自收读线程投的通知）
        bool hasAdodc = false;   // C30-5 Adodc（属性宿主；内部再自建隐藏的 VB6_DATA 引擎窗）
        bool hasGrid = false;    // C30-5 DataGrid（要真画格线/表头/选中行）
        bool hasMfg = false;     // C30-6 MSHFlexGrid（字符串矩阵 + 自绘 + 键盘编辑）
        bool hasTc = false;      // C30-10 TeeChart（内置图表: 自绘 Panel/Axes/Legend/Series）
        bool hasIc = false;      // ImageCombo（自注册容器 VB6_IMAGECOMBO + 内嵌 owner-draw COMBOBOX）
        std::function<void(const FrmControl&)> scanIc = [&](const FrmControl& c) {
            if (c.controlType == FrmControlType::ImageCombo) hasIc = true;
            for (const auto& ch : c.children) scanIc(ch);
        };
        scanIc(frmDesc.formControl);
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::Shape) hasShape = true;
            if (ctrl.controlType == FrmControlType::Line) hasLine = true;
            // D6 / C29-9: CommonDialog 的属性宿主类要在这之前注册好，否则
            // CreateWindowExW 拿不到类 ⇒ 句柄 NULL ⇒ 又回到"静默空转"那个症状。
            if (ctrl.controlType == FrmControlType::CommonDialog) hasCd = true;
            if (ctrl.controlType == FrmControlType::Timer) hasTmr = true;  // C29-T
            // C29-OLE: 同理 —— VB6_OLECONTAINER 类先注册, 控件创建才有窗口。
            if (ctrl.controlType == FrmControlType::OLE) hasOle = true;
            // C29-Data: 同理 —— VB6_DATA 类先注册。
            if (ctrl.controlType == FrmControlType::Data) hasData = true;
            // C29-WS: 同理 —— VB6_WINSOCK 类要先注册。差别只在**这枚的 WndProc 有逻辑**
            // （WSAAsyncSelect 的 FD_* 投在它自己的窗口上），不是又一枚属性袋。
            if (ctrl.controlType == FrmControlType::Winsock) hasWs = true;
            // C30-4: MSComm 同理 —— VB6_MSCOMM 类要先注册；它的身份窗要自收读线程
            // 投的 WM_APP+0x16（属性袋那一类不需要这条）。
            if (ctrl.controlType == FrmControlType::MSComm) hasMs = true;
            // C30-5: Adodc / DataGrid —— 各自的类都要先注册，否则 CreateWindowExW 拿 NULL。
            if (ctrl.controlType == FrmControlType::Adodc) hasAdodc = true;
            if (ctrl.controlType == FrmControlType::DataGrid) hasGrid = true;
            if (ctrl.controlType == FrmControlType::MshFlexGrid) hasMfg = true;
            if (ctrl.controlType == FrmControlType::TeeChart) hasTc = true;
        }
        if (hasShape || hasLine) {
            c_.emitLine("vb6_RegisterShapeLineClasses((void*)hInstance);");
        }
        if (hasCd) {
            c_.emitLine("vb6_RegisterCommDialogClass((void*)hInstance);");
        }
        if (hasTmr) {
            c_.emitLine("vb6_RegisterTimerClass((void*)hInstance);");
        }
        if (hasOle) {
            c_.emitLine("vb6_RegisterOleConClass((void*)hInstance);");
        }
        if (hasData) {
            c_.emitLine("vb6_RegisterDataClass((void*)hInstance);");
        }
        if (hasWs) {
            c_.emitLine("vb6_RegisterWinsockClass((void*)hInstance);");
        }
        if (hasMs) {
            c_.emitLine("vb6_RegisterMsCommClass((void*)hInstance);");
        }
        if (hasAdodc) {
            c_.emitLine("vb6_RegisterAdodcClass((void*)hInstance);");
        }
        if (hasGrid) {
            c_.emitLine("vb6_RegisterDataGridClass((void*)hInstance);");
        }
        if (hasMfg) {
            c_.emitLine("vb6_RegisterMshFlexGridClass((void*)hInstance);");
        }
        if (hasTc) {
            c_.emitLine("vb6_RegisterTChartClass((void*)hInstance);");
        }
        if (hasIc) {
            c_.emitLine("vb6_RegisterImageComboClass((void*)hInstance);");
        }
    }
    // 为每个控件生成CreateWindow调用
    ctrlId = 100;

    // Fix 127/128: Property Set 型字体属性 —— 走 Fix 128 的"Get + 原地覆写字段"通道
    // (不调用 Set, 因其实现体末尾的 Refresh 会在 CreateWorks 阶段把图表置空)。
    // 环境变量 C3_FONT_SET=1 可临时打开旧的直接调用路径以便对照。
    const bool kApplyFontSet127 = ([] {
        const char* e = std::getenv("C3_FONT_SET");
        return e && *e && *e != '0';
    })();
    (void)kApplyFontSet127;

    // Fix 119: .frm 的 BeginProperty Font 块 → 构造 vb6_ComIface_Font 对象。
    // VB6 里每个控件实例都持有自己的 Font 对象, 且控件 InitProperties 常以
    // UserControl.Font 为基准 (如 TitleFont.Size = Font.Size + 8); 此前字体块被
    // 整体跳过, 所有控件都退回默认字体 → 字号/文字测量/整体布局全错。
    // 2026-11-07: 字段发射独立成 emitFontObjFields —— `.frm` 的 `font = "x.frx":0000`
    // (火 frx 序列化的 StdFont) 也要走同一套形状, 只换字段来源 (FrxReader::readFont)。
    auto emitFontObjFields = [&](const std::string& nm, double sz, long weight, long charset,
                                 long bBold, long bItalic, long bUnder, long bStrike,
                                 const std::string& varName) {
        c_.emitLine("{ vb6_ComIface_Font* " + varName
                  + " = (vb6_ComIface_Font*)vb6_UC_NewFont();");
        c_.emitLine("  if (" + varName + ") {");
        c_.emitLine("    " + varName + "->Name = vb6_BSTR_FromStr(L\"" + escapeWideCString(nm) + "\");");
        // 账 #188: 这里以前自己 snprintf("%.4g") 再拼 "f" —— 整数字号 (12/14/16…) 拼出来就是
        // C 里的非法 token `12f` (C2059 bad suffix on number)。VB6 默认字号 8.25 带小数点,
        // 所以门禁里一直看不见; 带设计期整数字号的工程 (Charts 2020 的 ucChartBar/ucProgressCircular)
        // 直接编不过。形状归 common/float_literal.hpp 一处, 位数照旧 4 位 (8.25 的写法不变)。
        c_.emitLine("    " + varName + "->Size = " + floatSingleLiteral(sz, 4) + ";");
        c_.emitLine("    " + varName + "->Weight = " + std::to_string(weight) + ";");
        c_.emitLine("    " + varName + "->Charset = " + std::to_string(charset) + ";");
        c_.emitLine("    " + varName + "->Bold = " + std::to_string(bBold) + ";");
        c_.emitLine("    " + varName + "->Italic = " + std::to_string(bItalic) + ";");
        c_.emitLine("    " + varName + "->Underline = " + std::to_string(bUnder) + ";");
        c_.emitLine("    " + varName + "->Strikethrough = " + std::to_string(bStrike) + ";");
    };
    auto emitFrmFontObj = [&](const FrmPropertyBlock& blk, const std::string& varName) {
        std::string nm = "MS Sans Serif";
        double sz = 8.25;
        long weight = 400, charset = 0;
        long bBold = 0, bItalic = 0, bUnder = 0, bStrike = 0;
        auto it = blk.properties.find("Name");
        if (it != blk.properties.end()) {
            nm = it->second.rawText;
            if (nm.size() >= 2 && nm.front() == '"' && nm.back() == '"')
                nm = nm.substr(1, nm.size() - 2);
        }
        it = blk.properties.find("Size");
        if (it != blk.properties.end())
            sz = (it->second.type == FrmValueType::Float) ? it->second.floatValue
                                                          : (double)it->second.intValue;
        it = blk.properties.find("Weight");
        if (it != blk.properties.end()) weight = (long)it->second.intValue;
        it = blk.properties.find("Charset");
        if (it != blk.properties.end()) charset = (long)it->second.intValue;
        it = blk.properties.find("Bold");
        if (it != blk.properties.end()) bBold = (long)it->second.intValue;
        it = blk.properties.find("Italic");
        if (it != blk.properties.end()) bItalic = (long)it->second.intValue;
        it = blk.properties.find("Underline");
        if (it != blk.properties.end()) bUnder = (long)it->second.intValue;
        it = blk.properties.find("Strikethrough");
        if (it != blk.properties.end()) bStrike = (long)it->second.intValue;
        // 常规字重(400) 时 VB6 的 Bold 由 Weight>=700 推导
        if (weight >= 700) bBold = -1;

        emitFontObjFields(nm, sz, weight, charset, bBold, bItalic, bUnder, bStrike, varName);
    };

    // 控件自己的设计期 `BeginProperty Font` —— 与窗体那块同一套字段、同一个发射器。
    // VB6 里这是"控件自带的字体", 优先于 ambient 继承 (继承那一张在创建时已经发过了);
    // 顶层控件与 Frame/PictureBox 子控件两路都要发, 否则容器里的控件永远只有继承字体。
    auto emitFrmFontBlock = [&](const FrmControl& ctrl, const std::string& hwndExpr) -> void {
        for (const auto& blk : ctrl.propertyBlocks) {
            if (_stricmp(blk.blockName.c_str(), "Font") != 0) continue;
            emitFrmFontObj(blk, "_vb6_fblk");
            c_.emitLine("    vb6_UC_ApplyFontToWindow(" + hwndExpr + ", (void*)_vb6_fblk);");
            c_.emitLine("  } }");
        }
    };

    // 残差 #8: 窗体级 `BeginProperty Font` —— 此前**从未发射过**:
    // vb6_CreateFormWindowB 只发 NULL (默认 MS Sans Serif 8.25pt), 生成码里没有任何
    // 一处把窗体自己的设计期字体发到窗口上 —— 实测窗体 WM_GETFONT 得到 MS Sans
    // Serif lfHeight=-13, 而 Form1.frm 写的是 Arial Narrow 9.75pt (= -16 @120dpi)。
    // 这里在任何子控件创建之前先把窗体字体落窗; 子控件随后在 vb6_CreateControl 里
    // 按 ambient 继承它 (VB6 的规则: 控件 Font 默认取父窗体 Font)。
    // 用与子控件同一个发射器, 两处字体的字段口径就不会分家。
    emitFrmFontBlock(frmDesc.formControl, "(void*)hwnd");

    // Fix 182: .frx 设计期属性发射（主控件循环与容器子控件共用）。
    // 原先这段内联在 cgen_form_ctrl_style_apply.inc 的 P24 块里, 只有顶层控件走得到;
    // Frame/PictureBox 的子控件由 cgen_form_frame_menu.inc 的 emitChildControls 另起一条精简路径,
    // 从未获取 Picture/Text/List → VBFlexGridDemo 的 Picture1.Picture(MainForm.frx:0000) 一直留白。
    // 放在片段最外层作用域, 后续片段（同一个函数体）都能捕获。
    auto emitControlFrxProps = [&](const FrmControl& ctrl) -> void {
        if (!frxLoaded) return;
            std::string ctrlHwndVar;
            {
                std::string ctrlNameLower = ctrl.controlName;
                std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
                if (knownControlArrays_.count(ctrlNameLower)) {
                    ctrlHwndVar = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", " +
                                  std::to_string(ctrl.index >= 0 ? ctrl.index : 0) + ")";
                } else {
                    ctrlHwndVar = "vb6_hwnd_" + cIdent(ctrl.controlName);
                }
            }

            // P24: Control.Picture from .frx (CommandButton/OptionButton/CheckBox/PictureBox/Image)
            if (ctrl.controlType == FrmControlType::CommandButton ||
                ctrl.controlType == FrmControlType::OptionButton ||
                ctrl.controlType == FrmControlType::CheckBox ||
                ctrl.controlType == FrmControlType::PictureBox ||
                ctrl.controlType == FrmControlType::Image) {
                auto picIt = c3FindProp(ctrl.properties, "Picture");
                if (picIt != ctrl.properties.end() && picIt->second.type == FrmValueType::FrxReference) {
                    auto pic = FrxReader::readPicture(picIt->second.frxOffset, false);
                    if (!pic.data.empty()) {
                        // 富贵竹合并 FIX-007: 控件名跨窗体不唯一 (每个窗体都可能有 Image1/Picture1),
                        // 而这些 frx 数组是 C 文件作用域 const 外链接全局符号 (见 bytesToHexArray
                        // 注释, 不能退回 static 否则会被每个 include .h 的 TU 各物化一份)。
                        // 只带控件名会让两个窗体发同名定义 ⇒ LNK2005。必须带窗体名前缀消歧。
                        std::string varName = "vb6_frx_pic_" + cIdent(formName) + "_" + cIdent(ctrl.controlName);
                        if (ctrl.index >= 0) varName += "_" + std::to_string(ctrl.index);
                        frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                        h_.emitLine(bytesToHexArrayDecl(varName));
                        bool isGraphicalBtn = (ctrl.controlType == FrmControlType::CommandButton ||
                                               ctrl.controlType == FrmControlType::OptionButton ||
                                               ctrl.controlType == FrmControlType::CheckBox) &&
                                              ctrl.properties.count("Style") &&
                                              ctrl.properties.at("Style").intValue == 1;
                        if (isGraphicalBtn) {
                            // Graphical button: use BM_SETIMAGE with IMAGE_BITMAP
                            c_.emitLine("{ void* vb6_pic = vb6_LoadPictureFromMemory(" + varName + ", " + varName + "_size);");
                            c_.emitLine("  if (vb6_pic) vb6_GraphicalBtn_SetImage((void*)" + ctrlHwndVar + ", vb6_pic); }");
                        } else {
                            // PictureBox/Image: use vb6_SetControlPicture
                            c_.emitLine("{ void* vb6_pic = vb6_LoadPictureFromMemory(" + varName + ", " + varName + "_size);");
                            c_.emitLine("  if (vb6_pic) vb6_SetControlPicture((void*)" + ctrlHwndVar + ", vb6_pic); }");
                        }
                    }
                }
            }

            // P24: TextBox.Text from .frx (multiline text)
            if (ctrl.controlType == FrmControlType::TextBox) {
                auto txtIt = c3FindProp(ctrl.properties, "Text");
                if (txtIt != ctrl.properties.end() && txtIt->second.type == FrmValueType::FrxReference) {
                    auto txt = FrxReader::readText(txtIt->second.frxOffset);
                    if (!txt.text.empty()) {
                        c_.emitLine("{ wchar_t* vb6_wtxt = vb6_Utf8ToWide(\"" + escapeCString(txt.text) + "\");");
                        c_.emitLine("  if (vb6_wtxt) { SetWindowTextW((HWND)" + ctrlHwndVar + ", vb6_wtxt); free(vb6_wtxt); } }");
                    }
                }
            }

            // P24 / 账 #207: 设计期 List + ItemData from .frx —— **一处出口, 两类控件**。
            // 以前这一档只认 ListBox，而语料里用同一份 .frx blob 的 **ComboBox 有 17 处**
            // （Charts 2020 四个 demo 工程的 "Number of Series" 那一类）⇒ 编出来的下拉框是空的，
            // 而 ucTreeMaps 的 demo 正是拿 `Combo1.ListIndex` 决定画不画 ⇒ 图体空白。
            // 消息对按控件型取，发出去的 ListBox 那一路文本与改前逐字节相同（护栏靠 A/B）。
            // 两条创建路都走这里：调用点见 cgen_form_ctrl_style_apply.inc 与 cgen_form_frame_menu.inc。
            const bool frxIsList = (ctrl.controlType == FrmControlType::ListBox);
            const bool frxIsCombo = (ctrl.controlType == FrmControlType::ComboBox);
            if (frxIsList || frxIsCombo) {
                const char* addMsg = frxIsList ? "LB_ADDSTRING" : "CB_ADDSTRING";
                const char* setMsg = frxIsList ? "LB_SETITEMDATA" : "CB_SETITEMDATA";
                auto listIt = c3FindProp(ctrl.properties, "List");
                bool hasListFromFrx = (listIt != ctrl.properties.end() && listIt->second.type == FrmValueType::FrxReference);
                FrxListData listData;
                if (hasListFromFrx) {
                    listData = FrxReader::readStringList(listIt->second.frxOffset);
                    for (size_t i = 0; i < listData.items.size(); i++) {
                        c_.emitLine("{ wchar_t* vb6_witem = vb6_Utf8ToWide(\"" + escapeCString(listData.items[i]) + "\");");
                        c_.emitLine("  if (vb6_witem) { SendMessageW((HWND)" + ctrlHwndVar + ", " + addMsg + ", 0, (LPARAM)vb6_witem); free(vb6_witem); } }");
                    }
                }
                auto idataIt = c3FindProp(ctrl.properties, "ItemData");
                if (idataIt != ctrl.properties.end() && idataIt->second.type == FrmValueType::FrxReference) {
                    auto intData = FrxReader::readIntList(idataIt->second.frxOffset);
                    for (size_t i = 0; i < intData.items.size(); i++) {
                        c_.emitLine("SendMessageW((HWND)" + ctrlHwndVar + ", " + setMsg + ", " +
                                    std::to_string((int)i) + ", (LPARAM)" + std::to_string(intData.items[i]) + ");");
                    }
                }
            }

        // C30-10 P2-b: TeeChart 设计期外观。`.frm` 里那句
        //   OleObjectBlob = "Xxx.frx":0000
        // 指向的就是 Delphi TPF0 流（VB6 建完控件后拿它 IPersistStreamInit::Load 灌进 OCX）。
        // 内置控件没有 OCX，这里在编译期解析、按结果发 AddSeries / SeriesColor / Title / Header。
        if (ctrl.controlType == FrmControlType::TeeChart) {
            auto obIt = c3FindProp(ctrl.properties, "OleObjectBlob");
            if (obIt != ctrl.properties.end() && obIt->second.type == FrmValueType::FrxReference) {
                FrxOleBlob ob = FrxReader::readOleBlob(obIt->second.frxOffset);
                Tpf0Comp tpfRoot;
                if (ob.found && Tpf0Reader::parse(ob.bytes, tpfRoot)) {
                    // 根组件的 `Title.Text.Strings` = 图表标题（列表首元素）
                    const Tpf0Value* ttl = Tpf0Reader::findProp(tpfRoot.props, "Title.Text.Strings");
                    if (ttl && ttl->kind == Tpf0Kind::List && !ttl->items.empty()
                        && !ttl->items[0].str.empty()) {
                        c_.emitLine("{ wchar_t* vb6_tch = vb6_Utf8ToWide(\""
                                    + escapeCString(ttl->items[0].str) + "\");");
                        c_.emitLine("  if (vb6_tch) { vb6_TChart_SetHeaderText((void*)" + ctrlHwndVar
                                    + ", vb6_tch); free(vb6_tch); } }");
                    }
                    int serIdx = 0;
                    for (const auto& ch : tpfRoot.children) {
                        int stype = -1;
                        if (ch.cls == "TLineSeries") stype = 0;
                        else if (ch.cls == "TBarSeries") stype = 1;
                        else if (ch.cls == "THorizBarSeries") stype = 2;
                        else if (ch.cls == "TAreaSeries") stype = 3;
                        else if (ch.cls == "TPointSeries") stype = 4;
                        else if (ch.cls == "TPieSeries") stype = 5;
                        if (stype < 0) continue;   // 未接的类型不发明默认值
                        c_.emitLine("vb6_TChart_AddSeries((void*)" + ctrlHwndVar + ", "
                                    + std::to_string(stype) + ");");
                        // SeriesColor 是 Delphi 颜色标识符（clRed…），TColor 与 COLORREF 同序
                        const std::string cid = Tpf0Reader::propStr(ch.props, "SeriesColor");
                        struct { const char* n; int v; } kMap[] = {
                            {"clBlack",0x000000},{"clMaroon",0x000080},{"clGreen",0x008000},
                            {"clOlive",0x008080},{"clNavy",0x800000},{"clPurple",0x800080},
                            {"clTeal",0x808000},{"clGray",0x808080},{"clSilver",0xC0C0C0},
                            {"clRed",0x0000FF},{"clLime",0x00FF00},{"clYellow",0x00FFFF},
                            {"clBlue",0xFF0000},{"clFuchsia",0xFF00FF},{"clAqua",0xFFFF00},
                            {"clWhite",0xFFFFFF},{nullptr,0}
                        };
                        for (int mi = 0; kMap[mi].n; ++mi) {
                            if (_stricmp(cid.c_str(), kMap[mi].n) == 0) {
                                c_.emitLine("vb6_TChart_SetSeriesColor((void*)" + ctrlHwndVar + ", "
                                            + std::to_string(serIdx) + ", "
                                            + std::to_string(kMap[mi].v) + ");");
                                break;
                            }
                        }
                        if (!ch.name.empty()) {
                            c_.emitLine("vb6_TChart_SetSeriesTitle((void*)" + ctrlHwndVar + ", "
                                        + std::to_string(serIdx) + ", L\""
                                        + escapeCString(ch.name) + "\");");
                        }
                        serIdx++;
                    }
                }
            }
        }
    };

    // 账 #160: 声明序号 —— 设计期没写 `TabIndex` 时的回落值（见 emitDesignerTabIndexProp）。
    // 自增放在循环体第一句：这条循环里有多处 `continue`，放末尾会让后面的控件集体少一号。
    int tabIndexFallback = -1;
    std::unordered_set<std::string> ucBagSavedSet;
    // P20-39 / b854 / b856: 无窗口 ImageList 的原生复刻创建与设计期图片灌入。
    // 顶层 (.frm 直接子控件) 与容器内 (Frame/PictureBox 里嵌的 Begin MSComctlLib.ImageList)
    // 共用这一出口 —— frmAbout.picPopup(Visible=False) 里的 ImageList1 就是后者。
    auto emitNativeImageListInit = [&](const FrmControl& ilCtrl) {
        std::string ilSlot = "vb6_com_" + cIdent(ilCtrl.controlName);
        // 登记裸名 (不是 ilSlot): cgen_util_com.cpp 里的 imageListSlotOfExpr 是从
        // `vb6_ComGetObjectProp(vb6_com_X, L"ListImages")` 里抠出 X 来比对的。
        imageListVars_.insert(ilCtrl.controlName);
        int ilW = 0, ilH = 0;
        auto ilWIt = c3FindProp(ilCtrl.properties, "ImageWidth");
        if (ilWIt != ilCtrl.properties.end() && ilWIt->second.intValue > 0)
            ilW = (int)ilWIt->second.intValue;
        auto ilHIt = c3FindProp(ilCtrl.properties, "ImageHeight");
        if (ilHIt != ilCtrl.properties.end() && ilHIt->second.intValue > 0)
            ilH = (int)ilHIt->second.intValue;
        // 传槽的**地址** (vb6_ImageList_Create 会 malloc 并写回, 槽里放的是
        // 复刻实例指针, 不是 HWND)。
        c_.emitLine("vb6_ImageList_Create((void**)&" + ilSlot + ", "
                  + std::to_string(ilW) + ", " + std::to_string(ilH) + ");");

        // 设计期图片: .frm 的 Images 块里每个 ListImage 带
        // `Picture = "<控件名>.frx":<偏移>`, 字节已由 FrxReader 读出并烤成 hex 数组。
        // 块名两种都得认: 老解析器写的是 `BeginProperty Images {GUID}`, 而 P20-39
        // 的集合块解析器按 VB6 原文取集合名 → `ListImages`。只认 "Images" 会让
        // 设计期图片被整个跳过 (表现为 Count 从 2 掉成 0, 且不报任何错)。
        for (const auto& block : ilCtrl.propertyBlocks) {
            if (block.blockName != "Images" && block.blockName != "ListImages") continue;
            int imgIdx = 0;
            for (const auto& listImg : block.nestedBlocks) {
                auto picIt = listImg.properties.find("Picture");
                if (picIt == listImg.properties.end()
                    || picIt->second.type != FrmValueType::FrxReference) continue;
                FrxPictureData pic = FrxReader::readPicture(picIt->second.frxOffset, true);
                if (pic.data.empty()) continue;
                imgIdx++;
                // FIX-007: 同 vb6_frx_pic_ —— 必须带窗体名前缀避免跨模块 LNK2005。
                std::string varName = "vb6_frx_imglist_" + cIdent(formName) + "_" + cIdent(ilCtrl.controlName)
                                    + "_" + std::to_string(imgIdx);
                frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                h_.emitLine(bytesToHexArrayDecl(varName));
                std::string keyLit = "NULL";
                auto keyIt = listImg.properties.find("Key");
                if (keyIt != listImg.properties.end()
                    && keyIt->second.type == FrmValueType::String) {
                    std::string raw = keyIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                        std::string key = raw.substr(1, raw.size() - 2);
                        for (char& ch : key) if (ch == '"') ch = '\'';
                        keyLit = "L\"" + key + "\"";
                    }
                }
                c_.emitLine("vb6_ImageList_AddDesignTimeImage((void*)" + ilSlot
                          + ", " + keyLit + ", " + varName + ", "
                          + varName + "_size);");
            }
            break;
        }
    };
    for (const auto& ctrl : frmDesc.formControl.children) {
        // 刀A #111: c3UsedProps 全程累积不 clear —— wndproc_create（Timer Interval/
        // Enabled）在 per-control 循环之前消费, clear 会把它抹成误报; 各分支本就只
        // 消费自己控件的属性, 全局集合不损 per-control 精度。
        tabIndexFallback++;
        // Fix 112: 工程内 UserControl (.ctl) 子控件 — 实例化到宿主子窗口.
        // 此前这类 controlTypeToWin32Class()==nullptr 的非 ActiveX 类型直接 continue,
        // Form2 上的 ucChartBar1 等从未创建 → vb6_ComCall(NULL,...) 被丢弃 → 白板窗体.
        if (findUserControlSpec(ctrl.controlTypeName)) {
            std::string ctlClass = knownUserControlCtrlVars_[Symbol::toLower(ctrl.controlName)];
            // 该 .ctl 模块的宿主描述必须先注册 (无 TU: extern 声明 + 直接调用)
            c_.emitLine("{ extern void vb6_" + cIdent(ctlClass) + "_RegisterHost(void);"
                      + " vb6_" + cIdent(ctlClass) + "_RegisterHost(); }");
            int ucL = 0, ucT = 0, ucW = 1000, ucH = 300;
            auto ucP = c3FindProp(ctrl.properties, "Left");
            if (ucP != ctrl.properties.end()) ucL = (int)ucP->second.intValue;
            ucP = c3FindProp(ctrl.properties, "Top");
            if (ucP != ctrl.properties.end()) ucT = (int)ucP->second.intValue;
            ucP = c3FindProp(ctrl.properties, "Width");
            if (ucP != ctrl.properties.end()) ucW = (int)ucP->second.intValue;
            ucP = c3FindProp(ctrl.properties, "Height");
            if (ucP != ctrl.properties.end()) ucH = (int)ucP->second.intValue;

            std::string ctlLower = Symbol::toLower(ctrl.controlName);
            // Fix 119: 实例字体 (BeginProperty Font) 必须在 HostCreate 之前设定 —
            // 控件的 InitProperties 会以 UserControl.Font 为默认字体基准。
            for (const auto& blk : ctrl.propertyBlocks) {
                if (_stricmp(blk.blockName.c_str(), "Font") != 0) continue;
                emitFrmFontObj(blk, "_vb6_f119");
                c_.emitLine("    vb6_UC_SetPendingFont(_vb6_f119);");
                c_.emitLine("  } }");
            }
            bool ucIsArr = knownControlArrays_.count(ctlLower) != 0;
            // Fix <vbeclipse> 2026-10-12 (账 #257 第十二层): 该 .ctl 有
            // UserControl_ReadProperties ⇒ 这条 HostCreate 走的是**加载路径**(本函数稍后
            // 会把 bag 交给 ReadProps), 按 VB6 语义不得跑 InitProperties —— 否则控件会先按
            // 硬编码默认值把派生结构建好(如 VBFlexGrid 的 `VBFlexGridCells.Rows(0 To 1)` 与
            // VBFlexGridCellsInit=True), ReadProperties 只改私有字段, 那条 `Call
            // CreateVBFlexGrid` 又被 `VBFlexGridHandle <> NULL_PTR` 挡掉 ⇒ 数组停在默认尺寸
            // 而 PropRows=150 ⇒ SetCellText 读 Rows(2) 错误 9 ⇒ 窗口 5s 内不出现。
            // 设计子控件(本实例内部再 HostCreate)看到的标志在 ucHostInit 入口已被消费清零,
            // 仍按原行为跑它们的 InitProperties (Fix 112d 依赖)。
            bool ucSkipInitProps = false;
            // 账 #305 第二百五十八刀: InvisibleAtRuntime = VB6 里**根本不建窗口**。
            // 这一位住在这枚 UC 自己的 .ctl 头里（与 CanGetFocus/HasDC 同表），见
            // src/common/invisible_at_runtime.hpp。下面四条创建路（本文件两处、frame_menu
            // 两处）都按它置/清同一个 RTL 标志。
            const FrmFile* spUc258 = findUserControlSpec(ctlClass);
            const bool ucWindowless258 = ucInvisibleAtRuntime(spUc258);
            if (spUc258)
                ucSkipInitProps = Symbol::toLower(spUc258->codeSection)
                                      .find("sub usercontrol_readproperties") != std::string::npos;
            std::string hwndExpr;
            if (ucIsArr) {
                int idx = ctrl.index >= 0 ? ctrl.index : 0;
                if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(1);");
                if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(1);");
                c_.emitLine("{ void* vb6_uc_h = vb6_UC_HostCreate(\"" + ctlClass + "\", "
                    + std::to_string(ucL) + ", " + std::to_string(ucT) + ", "
                    + std::to_string(ucW) + ", " + std::to_string(ucH)
                    + ", hwnd, hInstance, \"" + cIdent(ctrl.controlName) + "_" + std::to_string(idx)
                    + "\", " + std::to_string(idx) + ");");
                c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", "
                           + std::to_string(idx) + ", vb6_uc_h); }");
                if (ucIsControlContainer(spUc258))
                    c_.emitLine("vb6_UC_SetControlContainer(vb6_CtrlArr_GetAt(&vb6_arr_"
                              + cIdent(ctrl.controlName) + ", " + std::to_string(idx) + "));");
                if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(0);");
                if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(0);");
                hwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", "
                         + std::to_string(idx) + ")";
            } else {
                // Fix 220: 槽变量名必须与 emitControlHandleDecls 的**声明同一判据**。
                // 全工程只有 ImageList 一类"声明写 vb6_com_、创建写 vb6_hwnd_":
                //   emitControlHandleDecls (cgen_form.cpp:165) 按 P20-39 把 ImageList
                //   的槽定为原生复刻实例指针 vb6_com_<X>; 而这条 C29 的宿主创建路径
                //   对一切工程内 UserControl 一律写 vb6_hwnd_<X>。
                // 于是 MainForm.c 出现:
                //   :321,497,570   vb6_hwnd_ImageList1/2/3 = vb6_UC_HostCreate(...)
                //   :72,94,95      static void* vb6_com_ImageList1/2/3 = NULL;   ← 从未赋值
                // 前者没有声明 (C2065×13: ImageList1/2/3 各 + UC_Enter/InstanceOf/
                // 各 prop_let_ 的连锁), 后者声明了却恒 NULL。
                // 权威在**声明侧**: 槽名的消费者有 6 处 (cgen_util_com 的 ListImages
                // ×2、com_bind 的 ListImages ×4) 加 makeCtrlHwndArg, 全写 vb6_com_,
                // 只有这一处创建点写错。改这一处 → 声明/赋值/读取三者一致。
                std::string slot220 = (ctrl.controlType == FrmControlType::ImageList
                                       ? "vb6_com_" : "vb6_hwnd_")
                                    + cIdent(ctrl.controlName);
                if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(1);");
                if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(1);");
                c_.emitLine(slot220 + " = vb6_UC_HostCreate(\""
                    + ctlClass + "\", " + std::to_string(ucL) + ", " + std::to_string(ucT) + ", "
                    + std::to_string(ucW) + ", " + std::to_string(ucH)
                    + ", hwnd, hInstance, \"" + ctrl.controlName + "\", -1);");
                if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(0);");
                if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(0);");
                if (ucIsControlContainer(spUc258))
                    c_.emitLine("vb6_UC_SetControlContainer(" + slot220 + ");");
                hwndExpr = slot220;
            }
            // 账 #305 第二百五十四刀: 设计期 Enabled/Visible/Value 此前**三条创建路只打了两条**
            // (顶层 cgen_form_ctrl_style_apply.inc、容器内 cgen_form_frame_menu.inc), 工程内
            // UserControl 这一路走 vb6_UC_HostCreate, 一盏都没发 —— 而 `Visible` 在 UC 那两张
            // 属性跳过名单 (kSkip / kBagSkip) 里, 既不去 prop_let 也不进属性包 ⇒ .frm 里写的
            // `Visible = 0` 对 UC 是**纯丢**。
            //   实测 ComCtlsDemo MainForm.frm:368 `Begin ComCtlsDemo.ListBoxW ListBoxW1` 带
            //   `Visible = 0`(Height 2595 / Width 3855 缇 = 173x257 px): VB6 那台对应窗口
            //   ThunderRT6UserControl 257x170 vis=False(连它里面那枚 ListBox 一起藏),
            //   C3 这台 VB6_UserControlHost 257x173 vis=True ⇒ 屏幕上凭空多一块列表区。
            //   同为 `Visible = 0` 的 VB.PictureBox Picture3 (MainForm.frm:407) 在 C3 里**藏对了**
            //   (它走顶层那条路) ⇒ 病根就是"这一路没去问那位主人", 不是 Visible 本身没解析。
            //   修法照搬旧招 = 复用同一出口 emitDesignerStateProps(它按"属性"分出口、只在 .frm
            //   显式写过反面时才发; ImageList / Timer / Menu 在它自己那道 switch 里早退, 而
            //   Value 那两条只认 CheckBox / OptionButton ⇒ 对 UC 实际只可能发出 Enabled/Visible)。
            emitDesignerStateProps(ctrl, hwndExpr);

            // Fix 112/114: 设计期持久化的 UserControl 公共属性
            // (Caption=... / Value=30 / PB_Color1=... / Caption2="..." / ChartStyle=1 ...)
            // — 逐个调用该 .ctl 的 prop_let_ (跳过几何/Tab 等标准属性).
            // Fix 114: 原来用 symTab_.lookupModule(pn) 判断属性是否为 Property Let,
            // 但 lookupModule 只查**当前模块**(Form2)作用域, 而 Property Let 符号属于
            // 被引用 .ctl 模块 → 恒为 nullptr → 所有设计期属性一个都没发射, 导致
            // 三个 ucProgressCircular 只剩默认 50% 蓝环 / LabelPlus 无标题与底色 /
            // 饼图 ChartStyle、LabelsVisible 等全部丢失。改为跨模块查类写方向形参表。
            {
                static const char* kSkip[] = {"Left", "Top", "Width", "Height", "Index",
                    "TabIndex", "TabStop", "Visible", "Enabled", "Name", "_ExtentX",
                    "_ExtentY", "Tag", "ToolTipText", "WhatisThis", "HelpContextID",
                    // BeginProperty 复合块由 propertyBlocks 单独处理, 不应作为简单属性发射
                    "Font", "IconFont", "TitleFont", "Caption1_Font", "Caption2_Font",
                    "Images", "ListImages", "MouseIcon"};
                c_.emitLine("vb6_UC_Enter(" + hwndExpr + ");  /* Fix 112: 换入宿主状态 */");
                // Fix <vbeclipse> 2026-10-12 (账 #257 第九层): 下面这一轮的**直接 prop_let
                // 回放**不得覆盖「该 .ctl 的 UserControl_ReadProperties 会消费」的属性。
                //
                // 为什么要收: 这两条路是**同一批**属性 (都取 ctrl.properties、同一份
                // kSkip 表), 但时序错了 —— 直发在 `vb6_UC_ReadProps(&_bag)` **之前**,
                // 那时控件还停在 InitProperties 的原始默认值上 (它的 .frm 配置一个都还没
                // 读进来)。于是**任何跨属性的设计期守卫都会误触发**:
                //   · ComboBoxW.ctl:1178 `Property Let Style` 判 `ComboBoxDesignMode`
                //     ⇒ Err.Raise 382 "read-only at run time" (未处理 ⇒ ExitProcess);
                //   · UpDown.ctl:837 `Property Let BuddyProperty` 判 `GetBuddyControl()`
                //     ⇒ MsgBox "BuddyControl property must be set first";
                //   · DTPicker.ctl:1484 `Property Let Value` 判 MinDate/MaxDate (还没读进来)
                //     ⇒ MsgBox "A date was specified that does not fall within ...".
                // 三条都是同一条机制 (实测 ComCtlsDemo 启动期逐个弹框/退进程, 窗口永不出现)。
                //
                // VB6 里这些属性**只有一条**设计期应用通道 = `ReadProperties(PropBag)`,
                // 控件作者正是按「字段直写、顺序自定」写的 ReadProperties, 公开 Property Let
                // 只服务运行期用户代码 (所以它们才敢在 Let 里放 382/35754/35773 这类守卫)。
                // ⇒ 该 ReadProperties 会读的属性交给 bag 那条路 (它本来也装了同一批),
                // 判据 = .ctl 代码段里是否存在 `.ReadProperty("<名>"`。
                // 不在 ReadProperties 里的 (本工程只余 Align/Bindings 这类 Extender 转发属性)
                // 保持原样直发 —— 它们没有"先读别的属性"的依赖。
                std::string ucRpCodeLower;
                if (const FrmFile* spRp = findUserControlSpec(ctlClass))
                    ucRpCodeLower = Symbol::toLower(spRp->codeSection);
                // Fix 119: 字体类复合属性块 (Caption1_Font / Caption2_Font / TitleFont /
                // IconFont / Font ...) — 若 .ctl 有同名属性写方向, 构造字体对象后调用之。
                // 例: 三个 ucProgressCircular 的 Caption1_Font=14.25 此前完全没生效。
                for (const auto& blk : ctrl.propertyBlocks) {
                    // Fix 119/125: 字体类块 → 构造字体对象后调用 .ctl 的同名写属性。
                    // · Property Let (ByVal StdFont)  → vb6_ComIface_Font*  直接传
                    // · Property Set (ByRef StdFont)  → vb6_ComIface_Font** 传 &变量
                    //   这类实现体是 `With m_X_Font: .Name = New_Font.Name ...`, 由
                    //   vb6_ComSetProp 落到"字体结构体直写字段"快路径 (Fix 125), 不再崩。
                    std::vector<ParameterInfo> fp119;
                    bool isSet119 = false;
                    if (findClassMemberWriteParams(ctlClass, blk.blockName, false, fp119)
                        && !fp119.empty()) {
                        isSet119 = false;
                    // Fix 130: Property **Set** 型字体属性 (ucProgressCircular.Caption1_Font /
                    // Caption2_Font, LabelPlus.Font) 走 vb6_UC_FontAssign 安全通道:
                    // 用该控件自己的 Property Get 拿到内部字体对象后**直写字段**,
                    // 不调用其 Set 实现体 (内含 Refresh, 会在 CreateControls 阶段
                    // 数据未就绪时刷新并把图表永久置空 —— Fix 127 实测)。
                    // 若不应用, InitProperties 的 `Set m_X_Font = Ambient.Font` 会把
                    // 宿主共享字体当成员用, 后续 COM 读写把它打坏 (实测 Size 变 1,
                    // 仪表 50%/30%/70% 与 Band/Visitors/Volume 缩成一点)。
                    } else if (findClassMemberWriteParams(ctlClass, blk.blockName, true, fp119)
                               && !fp119.empty()) {
                        isSet119 = true;
                    } else {
                        continue;
                    }
                    // 字体类块命名惯例: Font / TitleFont / Caption1_Font / IconFont ...
                    bool fontName119 = false;
                    {
                        std::string bn = Symbol::toLower(blk.blockName);
                        if (bn == "font" || bn.size() >= 4
                            && bn.compare(bn.size() - 4, 4, "font") == 0)
                            fontName119 = true;
                    }
                    if (!fontName119) continue;
                    std::string canonF = canonicalClassMemberName(ctlClass, blk.blockName);
                    if (canonF.empty()) canonF = blk.blockName;
                    std::string setterF = "vb6_" + cIdent(ctlClass) + "_"
                                        + propFnSegment(isSet119 ? "prop_set_" : "prop_let_", canonF);
                    emitFrmFontObj(blk, "_vb6_f119");
                    if (isSet119) {
                        // Fix 128: Property Set 型**不调用**其 Set 实现体 (内含 Refresh,
                        // 会在数据未就绪时刷新并把图表永久置空)。改用该控件自己的
                        // Property Get 取到内部字体对象, 原地覆写字段。
                        std::string getterF = "vb6_" + cIdent(ctlClass) + "_"
                                            + propFnSegment("prop_get_", canonF);
                        c_.emitLine("    vb6_UC_FontAssign((void*)" + getterF
                                  + "((vb6_cls_" + cIdent(ctlClass) + "*)vb6_UC_InstanceOf("
                                  + hwndExpr + ")), _vb6_f119);");
                    } else {
                        c_.emitLine("    " + setterF + "((vb6_cls_" + cIdent(ctlClass)
                                  + "*)vb6_UC_InstanceOf(" + hwndExpr + "), _vb6_f119);");
                    }
                    c_.emitLine("  } }");
                }
                for (const auto& kv : ctrl.properties) {
                    const std::string& pn = kv.first;
                    bool skip = false;
                    for (const char* sk : kSkip) if (_stricmp(pn.c_str(), sk) == 0) { skip = true; break; }
                    if (skip) continue;
                    // 该 .ctl 的 UserControl_ReadProperties 会读这条属性 ⇒ 由下面那条
                    // bag 路径应用 (见本块开头 Fix <vbeclipse> 的说明: 直发跑在 bag 之前,
                    // 控件还停在 InitProperties 默认值上, 会误触 382 / BuddyProperty /
                    // MinMax 那三类设计期守卫)。
                    if (!ucRpCodeLower.empty()
                        && ucRpCodeLower.find(".readproperty(\"" + Symbol::toLower(pn) + "\"")
                               != std::string::npos) {
                        continue;
                    }
                    // Fix 114: 跨模块查询 .ctl 类的 Property Let 形参表 (driver 已注入
                    // 外部 Class 符号 → Phase B 可命中 memberLetParams).
                    std::vector<ParameterInfo> wp114;
                    if (!findClassMemberWriteParams(ctlClass, pn, false, wp114) || wp114.empty())
                        continue;
                    // 属性名拼写按 .ctl 内声明规范化 (VB6 大小写不敏感), 否则 LNK2019
                    std::string canonPn = canonicalClassMemberName(ctlClass, pn);
                    if (canonPn.empty()) canonPn = pn;
                    std::string setter = "vb6_" + cIdent(ctlClass) + "_"
                                       + propFnSegment("prop_let_", canonPn);
                    const ParameterInfo& p114 = wp114.back();
                    // Fix 243c: 是否"真" Variant 形参 —— 判据是 typeRefName 为空**或**就叫
                    // "Variant"。ParameterInfo::type 对源码里写了类型名的形参 (尤其
                    // `As <枚举>`) 也被 resolveTypeOrDefault 折成 Vb6Type::Variant, 只看
                    // type 会把 `Property Let ChartOrientation(ByVal New_Value As
                    // ChartOrientationConstants)` (C 形参其实是 int32_t) 也装箱 ⇒ C2440
                    // (Charts 2020 / ucChartBar / ucPieChart 三工程 Form1.c 回归)。
                    // 而 `As Variant` 的 typeRefName 是 "Variant" (不是空), 所以两条都要收。
                    const std::string p114RefLower = Symbol::toLower(p114.typeRefName);
                    const bool p114RealVariant =
                        p114.type == Vb6Type::Variant
                        && (p114.typeRefName.empty() || p114RefLower == "variant");
                    std::string meExpr = "(vb6_cls_" + cIdent(ctlClass)
                                       + "*)vb6_UC_InstanceOf(" + hwndExpr + ")";

                    // 解析字符串值 (含 .frx 属性包持久化引用, 如 Caption="Form2.frx":006E)
                    std::string textVal;
                    bool isStr = false;
                    if (kv.second.type == FrmValueType::String) {
                        isStr = true;
                        textVal = kv.second.rawText;
                    } else if (kv.second.type == FrmValueType::FrxReference) {
                        if (frxLoaded) {
                            FrxTextData ds114 = FrxReader::readDocString(kv.second.frxOffset);
                            if (!ds114.text.empty()) { isStr = true; textVal = ds114.text; }
                        }
                        if (!isStr) continue;   // 无法解析则跳过, 避免发射非法字面量
                    }
                    if (isStr) {
                        if (textVal.size() >= 2 && textVal.front() == '"' && textVal.back() == '"')
                            textVal = textVal.substr(1, textVal.size() - 2);
                        std::string lit = "vb6_BSTR_FromStr(L\"" + escapeWideCString(textVal) + "\")";
                        // Fix 243c: 目标属性末形参是 **真 Variant** 时设计期字面量必须装箱。
                        // 实测 ComCtlsDemo MainForm.frm 的 `Begin ... ImageList =
                        // "ImageList1" ... End` (CoolBar.ctl:1499 `Property Let
                        // ImageList(ByVal Value As Variant)`) 发成
                        // vb6_CoolBar_prop_let_ImageList(me, vb6_BSTR_FromStr(L"ImageList1"))
                        // → C2440 BSTR→vb6_VARIANT ×10 (MainForm.c)。
                        // 数值同理: `Value = 44012` (DTPicker.ctl:1468 `Property Let
                        // Value(ByVal DateValue As Variant)`) → C2440 int→vb6_VARIANT ×8。
                        if (p114RealVariant && p114.isByVal) {
                            lit = "vb6_VariantFromValue(" + lit + ")";
                        }
                        if (p114.isByVal) {
                            c_.emitLine(setter + "(" + meExpr + ", " + lit + ");");
                        } else {
                            // ByRef New_X As String → C 形参为 BSTR*, 需可寻址临时量
                            c_.emitLine("{ BSTR _lp114 = " + lit + "; "
                                      + setter + "(" + meExpr + ", &_lp114); }");
                        }
                    } else {
                        std::string valExpr = kv.second.rawText.empty()
                                ? std::to_string(kv.second.intValue) : kv.second.rawText;
                        if (p114RealVariant && p114.isByVal) {
                            valExpr = "vb6_VariantFromValue(" + valExpr + ")";
                        }
                        if (!p114.isByVal && p114.type != Vb6Type::Variant) {
                            const std::string cType114 = mapComType(p114.type);
                            if (!cType114.empty() && cType114 != "void" && cType114 != "void*") {
                                c_.emitLine("{ " + cType114 + " _v114 = (" + cType114 + ")("
                                          + valExpr + "); " + setter + "(" + meExpr
                                          + ", &_v114); }");
                                continue;
                            }
                        }
                        c_.emitLine(setter + "(" + meExpr + ", " + valExpr + ");");
                    }
                }

                // czUI fix: UC 事件接线 — thunk/sink 已在文件作用域 (prelude) 生成,
                // 这里按实例挂接 (attach 行由 prelude 存入 ucEventAttach_)。
                {
                    // 账 #222: 键与 sink 名都由 prelude 那一处算/拼, 这里只查表。
                    auto itAtt114 = ucEventAttach_.find(ctrlElemKey(ctrl.controlName, ctrl.index));
                    if (itAtt114 != ucEventAttach_.end() && !getenv("C3_NO_EVENTS")) {
                        std::string shortCls114 = ctlClass;
                        size_t dotCls114 = shortCls114.rfind('.');
                        if (dotCls114 != std::string::npos) shortCls114 = shortCls114.substr(dotCls114 + 1);
                        c_.emitLine("{ /* UC events */");
                        for (const auto& al : itAtt114->second.lines) c_.emitLine("  " + al);
                        c_.emitLine("  ((vb6_cls_" + cIdent(shortCls114) + "*)vb6_UC_InstanceOf(" + hwndExpr + "))->events = &" + itAtt114->second.sinkVar + ";");
                        c_.emitLine("}");
                    }
                }

                // czUI fix: 设计期属性除 prop_let 直赋外, 再经轻量 PropertyBag 重放一次
                // UserControl_ReadProperties — 复现 .ctl 内部"读取后同步"逻辑
                // (czUI.ctl: `If m_Checked Then m_AnimPos = 1!` → toggle 初始 ON;
                //  这类语句只在 ReadProperties 里, prop_let 直赋路径会绕过它)。
                {
                    // ctlClass 可能是 "czFormDemo.czControl" 带命名空间 —
                    // 用设计器描述 + 代码段文本探测 .ctl 是否定义了
                    // UserControl_ReadProperties (CCodeGen 每模块重建, 不能用
                    // 跨模块 state; 类符号只存可调用成员, Private Sub 不在其中)
                    const FrmFile* ucSpec114 = findUserControlSpec(ctlClass);
                    bool hasReadProps114 = false;
                    if (ucSpec114) {
                        std::string lowerCode = Symbol::toLower(ucSpec114->codeSection);
                        hasReadProps114 =
                            lowerCode.find("sub usercontrol_readproperties") != std::string::npos;
                    }
                    static const char* noBagCls = getenv("C3_NO_BAG_CLS");
                    static const char* onlyBagCls = getenv("C3_ONLY_BAG_CLS");
                    bool bagBlocked = (noBagCls && strstr(noBagCls, Symbol::toLower(ctlClass).c_str()))
                        || (onlyBagCls && strstr(onlyBagCls, Symbol::toLower(ctlClass).c_str()) == nullptr);
                    if (hasReadProps114 && !getenv("C3_NO_BAG") && !bagBlocked) {
                        c_.emitLine("extern void vb6_" + cIdent(ctlClass) + "_UC_ReadProps(void* me, void** PropBag);");
                        c_.emitLine("{ void* _bag = vb6_UC_PropBagCreate();");
                        // Fix: .frx 属性包块 (UserControl 持久化 PropertyBag: InitPanels/InitBands/
                        // InitButtons/InitListImages/InitTabs...) —— 交**原始字节**, 运行期
                        // `PropBag.Contents = <字节数组>` 由 RTL 按 VB6 PropertyBag 序列化格式
                        // 解析成扁平的 InitXCount / InitXText<i> ... 项 (uc_propbag.c)。
                        // 此前按 DocString 解 ⇒ 得到 `L"\uE874\uF9B1\uD001"` 这类垃圾, 且 flat 项
                        // 全缺 ⇒ ComCtlsDemo StatusBar1 设计期 3 个面板全丢, Command2_Click
                        // `Panels(1)` 取回 NULL 直接 AV (Unhandled 整只退出)。
                        // 字节按 C 串转义 (可打印 ASCII 原样, 其余 \ooo 八进制 —— 后接数字
                        // 不会被吞, 换 \xNN 会贪吃), 每 ~900 字符断一行拼接。
                        auto emitFrxBagBlob = [&](const std::string& putFn,
                                                  const std::string& litName,
                                                  const std::vector<uint8_t>& bytes,
                                                  const std::string& tail = "") {
                            c_.emitLine(putFn + "(_bag, " + litName + ",");
                            std::string line = "\"";
                            for (unsigned char b : bytes) {
                                if (b == '"')        line += "\\\"";
                                else if (b == '\\')  line += "\\\\";
                                else if (b >= 0x20 && b < 0x7F) line += (char)b;
                                else {
                                    line += '\\';
                                    line += (char)('0' + ((b >> 6) & 7));
                                    line += (char)('0' + ((b >> 3) & 7));
                                    line += (char)('0' + (b & 7));
                                }
                                if (line.size() >= 900) { c_.emitLine(line + "\""); line = "\""; }
                            }
                            c_.emitLine(line + "\",");
                            c_.emitLine(std::to_string(bytes.size()) + tail + ");");
                        };
                        for (const auto& kvb : ctrl.properties) {
                            const std::string& pn114 = kvb.first;
                            bool skip114 = false;
                            for (const char* sk : kSkip) if (_stricmp(pn114.c_str(), sk) == 0) { skip114 = true; break; }
                            // 账 <uc-designer-enabled>: 设计期 Enabled/Visible 不在 prop_let 直发
                            // 名单里 (kSkip)，但 UC 的 UserControl_ReadProperties 往往从 own
                            // PropertyBag 读取这两个属性且默认值可能是 False (vkTimer.ctl:
                            // `Me.Enabled = .ReadProperty("Enabled", False)`) ⇒ 若 bag 也跳过，
                            // .frm 里 `Enabled = -1` 永远读不到，timer 永不 SetTimer。把这两条
                            // 显式写过的状态属性放进 bag，由 ReadProperties 自己消费。
                            if (skip114 && kvb.second.type == FrmValueType::Integer
                                && (_stricmp(pn114.c_str(), "Enabled") == 0
                                    || _stricmp(pn114.c_str(), "Visible") == 0)) {
                                skip114 = false;
                            }
                            // kSkip 里的 Font/IconFont/... 是给 BeginProperty 复合块让路用的;
                            // 但设计期 StdFont 也可能以 `.frx` 引用出现 (`font = "Form3.frx":0000`),
                            // 这时没有 propertyBlock, 再不放进 bag 就整块丢了。按 StdFont GUID 精确识别。
                            if (skip114 && kvb.second.type == FrmValueType::FrxReference && frxLoaded) {
                                std::string pl120 = Symbol::toLower(pn114);
                                bool f120 = (pl120 == "font")
                                    || (pl120.size() >= 4
                                        && pl120.compare(pl120.size() - 4, 4, "font") == 0);
                                if (f120 && FrxReader::readFont(kvb.second.frxOffset).found) skip114 = false;
                            }
                            if (skip114) continue;
                            std::string litName = "L\"" + escapeWideCString(pn114) + "\"";
                            if (kvb.second.type == FrmValueType::Integer) {
                                c_.emitLine("vb6_UC_BagPutInt(_bag, " + litName + ", " + std::to_string((int)kvb.second.intValue) + ");");
                            } else if (kvb.second.type == FrmValueType::Float) {
                                c_.emitLine("vb6_UC_BagPutDbl(_bag, " + litName + ", " + std::to_string(kvb.second.floatValue) + ");");
                            } else if (kvb.second.type == FrmValueType::String) {
                                std::string tv = kvb.second.rawText;
                                if (tv.size() >= 2 && tv.front() == '"' && tv.back() == '"')
                                    tv = tv.substr(1, tv.size() - 2);
                                c_.emitLine("vb6_UC_BagPutStr(_bag, " + litName + ", L\"" + escapeWideCString(tv) + "\");");
                            } else if (kvb.second.type == FrmValueType::Identifier) {
                                std::string idl = Symbol::toLower(kvb.second.rawText);
                                if (idl == "true")  c_.emitLine("vb6_UC_BagPutBool(_bag, " + litName + ", -1);");
                                else if (idl == "false") c_.emitLine("vb6_UC_BagPutBool(_bag, " + litName + ", 0);");
                            } else if (kvb.second.type == FrmValueType::FrxReference && frxLoaded) {
                                // 2026-11-07: 设计期 StdFont 也可能序列化在 .frx 里
                                // (Form3/Form5 的 `font = "x.frx":0000` / `subtextfont = ...`)。
                                // 它不是 DocString 也不是 PropertyBag 块; 之前落到 readDocString
                                // 只拿到 "Segoe UI" 字符串, bag 里成了 VT_BSTR ⇒ .ctl 的
                                // `Set m_Font = .ReadProperty("Font", Ambient.Font)` 拿不到 IFont,
                                // 整窗退回 ambient 8.25pt MS Sans Serif。按 GUID 精确识别后走字体槽。
                                std::string pnLow120 = Symbol::toLower(pn114);
                                bool fontish120 = (pnLow120 == "font")
                                    || (pnLow120.size() >= 4
                                        && pnLow120.compare(pnLow120.size() - 4, 4, "font") == 0);
                                if (fontish120) {
                                    FrxFontData fx120 = FrxReader::readFont(kvb.second.frxOffset);
                                    if (fx120.found) {
                                        long fw120 = fx120.weight;
                                        emitFontObjFields(fx120.name, fx120.size, fw120, 0,
                                                          fw120 >= 700 ? -1 : 0, 0, 0, 0,
                                                          "_vb6_f120x");
                                        c_.emitLine("    vb6_UC_BagPutFont(_bag, " + litName
                                                  + ", (void*)_vb6_f120x);");
                                        c_.emitLine("  } }");
                                        continue;
                                    }
                                }
                                // 设计期 StdPicture 属性 (Picture/PictureMouseOn/PictureDown):
                                // .frx 块是 [payloadLen][CLSID_StdPicture][lt][imgSize][图片],
                                // 交给 BagPutPicture 还原成 IPictureDisp 对象。
                                FrxBlobBytes spB114 = FrxReader::readStdPicturePayload(kvb.second.frxOffset);
                                if (spB114.found) {
                                    emitFrxBagBlob("vb6_UC_BagPutPicture", litName, spB114.bytes);
                                    continue;
                                }
                                // Fix: 先试"属性包块" (UserControl 持久化 PropertyBag) —— 交原始字节;
                                // 不是属性包块时退回原来的 DocString 路径 (Caption 等字符串常存于 .frx)。
                                FrxPropBagBlob pbB114 = FrxReader::readPropBagBlob(kvb.second.frxOffset);
                                if (pbB114.found) {
                                    emitFrxBagBlob("vb6_UC_BagPutBin", litName, pbB114.bytes);
                                } else {
                                // 图片等二进制属性 (`image_N`): DocProperty 块负载是
                                // PNG/JPEG/BMP…, 必须按**原始字节**进属性包 —— VB6 里
                                // `ReadProperty("image_N", 0)` 交回 Byte(), .ctl 的
                                // `ItemImage(i) = b` 才拿得到图。此前落到 readDocString,
                                // 二进制过不了"UTF-16 可打印"校验 ⇒ 属性缺失 ⇒ 控件只剩文字。
                                FrxBlobBytes dbB114 = FrxReader::readDocBlobBytes(kvb.second.frxOffset);
                                if (dbB114.found && FrxReader::detectFormat(dbB114.bytes.data(), dbB114.bytes.size())
                                        != FrxImageFormat::Unknown) {
                                    emitFrxBagBlob("vb6_UC_BagPutBinLB", litName, dbB114.bytes,
                                                   ", " + std::to_string(dbB114.lBound));
                                } else {
                                FrxTextData dsB114 = FrxReader::readDocString(kvb.second.frxOffset);
                                if (!dsB114.text.empty()) {
                                    std::string tvB = dsB114.text;
                                    if (tvB.size() >= 2 && tvB.front() == '"' && tvB.back() == '"')
                                        tvB = tvB.substr(1, tvB.size() - 2);
                                    c_.emitLine("vb6_UC_BagPutStr(_bag, " + litName + ", L\"" + escapeWideCString(tvB) + "\");");
                                }
                                }
                                }
                            }
                        }
                        // 设计期字体块 (`BeginProperty Font` / `SubTextFont` /
                        // `Caption1_Font` ...) 也必须进 bag: .ctl 的 ReadProperties 用
                        //   Set m_Font       = .ReadProperty("Font", Ambient.Font)
                        //   Set m_SubTextFont = .ReadProperty("SubTextFont", Ambient.Font)
                        // 读回它们。bag 里缺这一项 ⇒ ReadProperty 交回默认值 Ambient.Font,
                        // 把上面 prop_let 回放过的 9pt SubTextFont 覆盖成 8.25, 且 m_Font 与
                        // m_SubTextFont 变成**同一枚**对象 (ucTreeView 行高因此少算子文本字号)。
                        for (const auto& blk : ctrl.propertyBlocks) {
                            std::string bnLow = Symbol::toLower(blk.blockName);
                            bool fontBlk = (bnLow == "font")
                                || (bnLow.size() >= 4
                                    && bnLow.compare(bnLow.size() - 4, 4, "font") == 0);
                            if (!fontBlk) continue;
                            if (!ucRpCodeLower.empty()
                                && ucRpCodeLower.find(".readproperty(\"" + bnLow + "\"")
                                       == std::string::npos) {
                                continue;   /* ReadProperties 不读它 ⇒ 不塞, 保持面不变 */
                            }
                            emitFrmFontObj(blk, "_vb6_f120");
                            c_.emitLine("    vb6_UC_BagPutFont(_bag, L\""
                                      + escapeWideCString(blk.blockName) + "\", (void*)_vb6_f120);");
                            c_.emitLine("  } }");
                        }
                        c_.emitLine("vb6_" + cIdent(ctlClass) + "_UC_ReadProps((vb6_cls_" + cIdent(ctlClass)
                                  + "*)vb6_UC_InstanceOf(" + hwndExpr + "), &_bag);");
                        if (ucIsArr && hasReadProps114 && ucBagSavedSet.insert(ctlLower).second) {
                            // 同数组的模板元素 (第一个设计元素): 保留设计属性包, 供运行期
                            // Load 出来的新元素在生成的加载器里重复 ReadProps。
                            c_.emitLine("vb6_ucbag_" + cIdent(formName) + "_" + cIdent(ctrl.controlName)
                                      + " = _bag; }");
                        } else {
                            c_.emitLine("vb6_UC_PropBagFree(_bag); }");
                        }
                    }
                }
                // Fix <vbeclipse> 2026-10-12 (第十二层): 加载路径的 Show/Resize 在这里补齐。
                // 上面 HostCreate 已把本实例的 Show/Resize 挂起(pendingActivate), 因为 VB6 的
                // 顺序是 Initialize → ReadProperties → Show/Resize; 不补齐的话 Resize 会读
                // 未恢复的设计期属性 (实测 czUI: m_ControlType 未恢复 = 0 = czTitleBar ⇒ AV)。
                // 放在 bag 块**之外**: 即使用 C3_NO_BAG 关掉 bag 也必须激活, 否则实例永不 Show。
                if (ucSkipInitProps) c_.emitLine("vb6_UC_ActivateHost(" + hwndExpr + ");");
            }
            ctrlId++;
            continue;
        }
        const char* win32Class = FrmParser::controlTypeToWin32Class(ctrl.controlType);
        if (!win32Class) {
            // P7.9: WebBrowser控件用vb6_CreateWebView创建
            if (ctrl.controlType == FrmControlType::WebBrowser) {
                int wbLeft = 0, wbTop = 0, wbWidth = 5000, wbHeight = 3000;
                auto pIt = c3FindProp(ctrl.properties, "Left");
                if (pIt != ctrl.properties.end()) wbLeft = (int)pIt->second.intValue;
                pIt = c3FindProp(ctrl.properties, "Top");
                if (pIt != ctrl.properties.end()) wbTop = (int)pIt->second.intValue;
                pIt = c3FindProp(ctrl.properties, "Width");
                if (pIt != ctrl.properties.end()) wbWidth = (int)pIt->second.intValue;
                pIt = c3FindProp(ctrl.properties, "Height");
                if (pIt != ctrl.properties.end()) wbHeight = (int)pIt->second.intValue;
                // 缇转像素: 1缇=1/15像素 (96DPI)
                c_.emitLine("{ void* vb6_tmp_hwnd = vb6_CreateWebView((void*)hwnd, " +
                    std::to_string(wbLeft / 15) + ", " + std::to_string(wbTop / 15) + ", " +
                    std::to_string(wbWidth / 15) + ", " + std::to_string(wbHeight / 15) + ", L\"" +
                    cIdent(ctrl.controlName) + "\");");
                c_.emitLine("vb6_hwnd_" + cIdent(ctrl.controlName) + " = vb6_tmp_hwnd; }");
            }
            // P20-39: ImageList 走**原生复刻** (comctl32 ImageList_* API), 不 CoCreateInstance。
            // 三个理由: ①mscomctl.ocx 未注册 (缺 InprocServer32); ②32 位 inproc OCX 进不了
            // x64 进程; ③ImageList 无窗口, 走 COM 还得养一个假 IDispatch, 而它的全部价值
            // 就是给其它控件递 HIMAGELIST —— 原生句柄一步到位。
            if (ctrl.controlType == FrmControlType::ImageList) {
                emitNativeImageListInit(ctrl);
                ctrlId++;
                continue;
            }
            // ActiveX控件: CoCreateInstance
            // 以下 **Toolbar / CommonDialog** 仍是 OCX 占位, 等 P20-40+ 逐个复刻。
            // P20-40: **StatusBar 不在此列** —— 它是 msctls_status32 原生复刻, 必须落到下面
            // 的常规创建路径 (vb6_CreateControl) 才有窗口; 走这里的 CoCreateInstance 会
            // 直接 `continue` 掉, 窗口根本不创建, 属性全落 vb6_ComGetStringProp 静默答错。
            // P24-05: 优先用TypeLib中的CLSID直接生成代码, 避免ProgID不存在或错误
            // VB6 .frm的Begin行用CoClass名(如MSComctlLib.ImageList), 但真实ProgID可能不同(如MSComctlLib.ImageListCtrl)
            // D6 / C29-9: CommonDialog **已从这一组摘出** —— MSComDlg.OCX 只有 32 位，
            // x64 里 CoCreateInstance 失败 ⇒ 整枚控件静默空转。它现在走上面那条普通
            // 控件创建路（自注册的不可见类 VB6_COMMONDIALOG 当属性袋），六个 Show*
            // 直接调 comdlg32。剩下这三类等各自批次到位后同样摘出去。
            // 合并(P20-40 + C29-9): StatusBar 与 CommonDialog **都从这一组摘出**了
            // (前者 msctls_status32 原生复刻、后者 VB6_COMMONDIALOG 属性宿主), 它们
            // 落到下面的常规创建路 vb6_CreateControl 才有窗口。这里只剩无窗口的两类。
            // C29-5a: **Toolbar 已从这一组摘出** —— 它现在走下面那条常规创建路
            // (vb6_CreateControl) 才有真窗口；留在这里会被 continue 掉、句柄压根不声明。
            if (ctrl.controlType == FrmControlType::ImageList) {
                // 从符号表查找ComClass, 获取真实的CLSID或ProgID
                std::string comVarName = "vb6_com_" + cIdent(ctrl.controlName);
                Symbol* comSym = lookupDotted(ctrl.controlTypeName);
                if (!comSym || comSym->kind != SymbolKind::ComClass) {
                    // Try short name (e.g. "ImageList")
                    size_t dot = ctrl.controlTypeName.find('.');
                    if (dot != std::string::npos) {
                        comSym = symTab_.lookup(ctrl.controlTypeName.substr(dot + 1));
                    }
                }
                if (comSym && comSym->kind == SymbolKind::ComClass && !comSym->comClsidStr.empty()) {
                    // Use CLSID directly (most reliable, no runtime ProgID lookup)
                    // Convert "{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}" to C init form:
                    // {0xXXXXXXXX,0xXXXX,0xXXXX,{0xXX,0xXX,0xXX,0xXX,0xXX,0xXX,0xXX,0xXX}}
                    std::string raw = comSym->comClsidStr;  // e.g. "{2C247F23-8591-11D1-B16A-00C0F0283628}"
                    std::string cInit;
                    if (raw.size() >= 38 && raw.front() == '{' && raw.back() == '}') {
                        std::string h = raw.substr(1, raw.size()-2); // strip braces
                        // Split by '-'
                        std::vector<std::string> parts;
                        size_t pos = 0;
                        while (pos < h.size()) {
                            size_t dash = h.find('-', pos);
                            if (dash == std::string::npos) { parts.push_back(h.substr(pos)); break; }
                            parts.push_back(h.substr(pos, dash-pos));
                            pos = dash + 1;
                        }
                        if (parts.size() == 5) {
                            cInit = "0x" + parts[0] + ",0x" + parts[1] + ",0x" + parts[2] + ",{0x"
                                + parts[3].substr(0,2) + ",0x" + parts[3].substr(2,2) + ",0x"
                                + parts[4].substr(0,2) + ",0x" + parts[4].substr(2,2) + ",0x"
                                + parts[4].substr(4,2) + ",0x" + parts[4].substr(6,2) + ",0x"
                                + parts[4].substr(8,2) + ",0x" + parts[4].substr(10,2) + "}";
                        }
                    }
                    if (cInit.empty()) cInit = "0,0,0,{0,0,0,0,0,0,0,0}";  // fallback
                    c_.emitLine("{ static const CLSID vb6_clsid_" + cIdent(ctrl.controlName) + " = {" + cInit + "};");
                    c_.emitLine("  CoCreateInstance(&vb6_clsid_" + cIdent(ctrl.controlName) + ", NULL, 1/*CLSCTX_INPROC_SERVER*/, &IID_IDispatch, (void**)&" + comVarName + "); }");
                } else {
                    // Fallback: use ProgID from TypeLib if available, else controlTypeName
                    std::string progId = (comSym && !comSym->comProgId.empty()) ? comSym->comProgId : ctrl.controlTypeName;
                    c_.emitLine("{ CLSID vb6_clsid; CLSIDFromProgID(L\"" + progId + "\", &vb6_clsid);");
                    c_.emitLine("  CoCreateInstance(&vb6_clsid, NULL, 1/*CLSCTX_INPROC_SERVER*/, &IID_IDispatch, (void**)&" + comVarName + "); }");
                }

                // ImageList: set ImageWidth/ImageHeight and load ListImages from .frx
                if (ctrl.controlType == FrmControlType::ImageList && frxLoaded) {
                    std::string comVar = "vb6_com_" + cIdent(ctrl.controlName);
                    // Set ImageWidth/ImageHeight via COM (must be set before adding images)
                    auto iwIt = c3FindProp(ctrl.properties, "ImageWidth");
                    if (iwIt != ctrl.properties.end() && iwIt->second.intValue > 0) {
                        c_.emitLine("vb6_ComSetProp((void*)" + comVar + ", L\"ImageWidth\", vb6_ComPackInt(" + std::to_string((int)iwIt->second.intValue) + "));");
                    }
                    auto ihIt = c3FindProp(ctrl.properties, "ImageHeight");
                    if (ihIt != ctrl.properties.end() && ihIt->second.intValue > 0) {
                        c_.emitLine("vb6_ComSetProp((void*)" + comVar + ", L\"ImageHeight\", vb6_ComPackInt(" + std::to_string((int)ihIt->second.intValue) + "));");
                    }

                    // Find "Images" property block with nested ListImage entries
                    for (const auto& block : ctrl.propertyBlocks) {
                        if (block.blockName == "Images") {
                            int imgIdx = 0;
                            for (const auto& listImg : block.nestedBlocks) {
                                // Each nested block is like: blockName="ListImage1", has Picture/Key/Tag
                                auto picIt = listImg.properties.find("Picture");
                                if (picIt == listImg.properties.end() || picIt->second.type != FrmValueType::FrxReference) continue;

                                // Read image data from .frx (ImageList format: isImageList=true)
                                auto pic = FrxReader::readPicture(picIt->second.frxOffset, true);
                                if (pic.data.empty()) continue;

                                // Generate byte array in .h file
                                imgIdx++;
                                // FIX-007: 同 vb6_frx_pic_ —— 必须带窗体名前缀避免跨模块 LNK2005。
                                std::string varName = "vb6_frx_imglist_" + cIdent(formName) + "_" + cIdent(ctrl.controlName) + "_" + std::to_string(imgIdx);
                                frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                                h_.emitLine(bytesToHexArrayDecl(varName));

                                // Get Key property (may be empty string)
                                std::string keyStr;
                                auto keyIt = listImg.properties.find("Key");
                                if (keyIt != listImg.properties.end() && keyIt->second.type == FrmValueType::String) {
                                    std::string raw = keyIt->second.rawText;
                                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') keyStr = raw.substr(1, raw.size() - 2);
                                }

                                // ListImages.Add(index, key, picture) via COM
                                // Get ListImages collection, then call Add method
                                c_.emitLine("{ void* vb6_lstImgs = vb6_ComGetObjectProp((void*)" + comVar + ", L\"ListImages\");");
                                c_.emitLine("  if (vb6_lstImgs) {");
                                c_.emitLine("    void* vb6_picCom = vb6_LoadPictureAsCom(" + varName + ", " + varName + "_size);");
                                c_.emitLine("    if (vb6_picCom) {");
                                // args: [index, key, picture] -- VB6 positional parameter order
                                c_.emitLine("      void* vb6_args[] = { vb6_ComPackInt(" + std::to_string(imgIdx) + "), vb6_ComPackBSTR(L\"" + keyStr + "\"), vb6_ComPackObject(vb6_picCom) };");
                                c_.emitLine("      vb6_ComVarFree((void*)vb6_ComCall(vb6_lstImgs, L\"Add\", vb6_args, 3));");
                                c_.emitLine("      vb6_ReleaseObject(&vb6_picCom);");
                                c_.emitLine("    }");
                                c_.emitLine("    vb6_ReleaseObject(&vb6_lstImgs);");
                                c_.emitLine("  } }");
                            }
                            break;  // Only one "Images" block expected
                        }
                    }
                }

                ctrlId++;
                continue;
            }
            // Fix 143: 其他第三方 OCX 控件 (NewTabCtl.NewTab 等) → vb6_OcxHost_Create 真宿主.
            // 之前 Unknown 控件什么都不生成: vb6_hwnd_<name> 恒 NULL, 全部 COM 属性/方法
            // 调用静默无效 → 控件不渲染、集合为空 (NewTab1.Themes 枚举不出).
            // 现路径: CLSID 从 typelib ComClass 符号取; ocx 文件从 vbp Object= 表取;
            // 设计期属性走 IPersistPropertyBag. IDispatch* 存入 vb6_hwnd_<name>,
            // 使 vb6_ComCall/ComSetProp(vb6_hwnd_<name>, ...) 走真实 IDispatch.
            {
                // ai/034 §五-5: 未实现的原生复刻必须**有声音**。
                // 静默跳过是本线最贵的教训 (029 §二-2): 句柄恒 NULL、属性读写全打空、
                // 退出码照旧 0 —— 在 x64 上尤其致命 (32 位 OCX 根本装不进进程)。
                // 一次编译内按 "类型名|控件名" 去重, 免得一个控件数组刷一屏。
                // 判据**只限 Unknown**: Menu / WebBrowser / ImageList 的 win32Class 也是
                // nullptr (它们各自有别的创建路), 不加这一条就会把每个菜单项都报一遍。
                if (ctrl.controlType == FrmControlType::Unknown) {
                    static std::unordered_set<std::string> noteDiag034;
                    std::string key034 = ctrl.controlTypeName + "|" + ctrl.controlName;
                    if (noteDiag034.insert(key034).second) {
                        std::cerr << "C3: note: 控件 " << ctrl.controlName
                                  << " 的类型 '" << ctrl.controlTypeName
                                  << "' 没有内建原生复刻 —— 按外部 OCX 宿主创建; "
                                  << "x64 进程里 32 位 OCX 无法加载, 该控件将静默不存在。"
                                  << std::endl;
                    }
                }
                // 类型名来自 .frm (`Begin <库>.<CoClass>`): 类型库 CoClass 优先,
                // 否则会被工程内同名 Public 成员遮蔽 (见 lookupControlComClass 的注释).
                Symbol* comSym143 = lookupControlComClass(ctrl.controlTypeName);
                if (comSym143 && comSym143->kind == SymbolKind::ComClass
                    && !comSym143->comClsidStr.empty()) {
                    // Fix 143b: 控件实例化 CLSID 优先用 typelib 的 coclass GUID (它来自
                    // OCX 文件本身, 是真实类); vbp Object= 的 GUID 作备用 — 实测工程里
                    // 两者不一致 (vbp 写的是旧 GUID, OCX 的 DllGetClassObject 不认它,
                    // 而 typelib GUID 已注册可用). 两个都交给 RTL 依次尝试.
                    auto normGuid = [](const std::string& g) {
                        std::string r;
                        for (char ch : g) {
                            if (ch == '{' || ch == '}') continue;
                            r += (ch >= 'A' && ch <= 'Z') ? (char)(ch - 'A' + 'a') : ch;
                        }
                        return r;
                    };
                    std::string tlKey143 = normGuid(comSym143->comClsidStr);
                    std::string clsid143 = comSym143->comClsidStr;
                    std::string altClsid143;
                    std::string ocxPath143;
                    if (ocxRefs_ && !ocxRefs_->empty()) {
                        for (const auto& ref143 : *ocxRefs_) {
                            if (ref143.first == tlKey143) {
                                // typelib GUID 命中: 只用它, 路径取该条
                                ocxPath143 = ref143.second;
                                break;
                            }
                        }
                        if (ocxPath143.empty()) {
                            // 不命中 (vbp 写的 GUID 与 typelib coclass GUID 不一致, 见
                            // Fix 143b): vbp 的 GUID 作备用 CLSID, 路径取第一条。
                            //
                            // Fix 160: 备用 CLSID 与路径【都】只在单 OCX 工程回退。
                            // 旧实现只给路径加了 size()==1 守卫, altClsid143 却对任意
                            // 条目数都取 front() —— 多 OCX 工程下正在生成 B 控件时拿到
                            // A.ocx 的 CLSID, 而此时 ocxPath143 为空 (下方 ocxFiles_
                            // 按 tlKey143 也查不到), vb6_ocxCreateAny 会退到 CoCreateInstance
                            // 用 A 的 CLSID 激活出 A 的控件, 代码生成侧却按 B 处理,
                            // 静默用错控件。单 OCX 工程 front() 就是自己, 回退语义不变。
                            // Fix 148: front() 前必须判空 — ocxRefs_ 为空时是 UB, 实测段错误.
                            if (ocxRefs_->size() == 1) {
                                altClsid143 = "{" + ocxRefs_->front().first + "}";
                                ocxPath143 = ocxRefs_->front().second;
                            }
                        }
                    }
                    if (ocxPath143.empty() && ocxFiles_) {
                        auto itOcx143 = ocxFiles_->find(tlKey143);
                        if (itOcx143 != ocxFiles_->end()) ocxPath143 = itOcx143->second;
                    }
                    std::string ocxArg143 = ocxPath143.empty()
                        ? std::string("NULL")
                        : "L\"" + escapeWideCString(ocxPath143) + "\"";
                    std::string altArg143 = altClsid143.empty()
                        ? std::string("NULL")
                        : "L\"" + escapeWideCString(altClsid143) + "\"";

                    // 几何 (缇→像素)
                    int l143 = 0, t143 = 0, w143 = 3000, h143 = 1500;
                    auto pIt143 = c3FindProp(ctrl.properties, "Left");
                    if (pIt143 != ctrl.properties.end()) l143 = (int)pIt143->second.intValue;
                    pIt143 = c3FindProp(ctrl.properties, "Top");
                    if (pIt143 != ctrl.properties.end()) t143 = (int)pIt143->second.intValue;
                    pIt143 = c3FindProp(ctrl.properties, "Width");
                    if (pIt143 != ctrl.properties.end()) w143 = (int)pIt143->second.intValue;
                    pIt143 = c3FindProp(ctrl.properties, "Height");
                    if (pIt143 != ctrl.properties.end()) h143 = (int)pIt143->second.intValue;

                    // 设计期属性包: 简单属性 (跳过几何/_Extent/Index 与 .frx 引用)
                    static const char* kBagSkip[] = {"Left", "Top", "Width", "Height", "Index",
                        "_ExtentX", "_ExtentY", "Name", "Tag", "TabIndex", "TabStop",
                        "Visible", "Enabled", "WhatsThisHelp", "HelpContextID"};
                    std::vector<std::string> bagLines143;
                    // Fix 148 诊断: C3_OCX_PROPS_MAX=N 只发前 N 个属性 (二分定位崩因)
                    int propsMax143 = 100000;
                    if (const char* pm = std::getenv("C3_OCX_PROPS_MAX")) { int v = atoi(pm); if (v > 0) propsMax143 = v; }
                    for (const auto& kv143 : ctrl.properties) {
                        if ((int)bagLines143.size() >= propsMax143) break;
                        const std::string& pn143 = kv143.first;
                        bool skip143 = false;
                        for (const char* sk : kBagSkip)
                            if (_stricmp(pn143.c_str(), sk) == 0) { skip143 = true; break; }
                        if (skip143) continue;
                        const FrmValue& fv143 = kv143.second;
                        if (fv143.type == FrmValueType::Integer) {
                            bagLines143.push_back("{L\"" + escapeWideCString(pn143) + "\", 3/*VT_I4*/, "
                                + std::to_string(fv143.intValue) + ", 0, NULL, NULL, 0.0f, 0, 0, 0}");
                        } else if (fv143.type == FrmValueType::Float) {
                            bagLines143.push_back("{L\"" + escapeWideCString(pn143) + "\", 4/*VT_R4*/, 0, "
                                + floatFixed6Literal(fv143.floatValue) + ", NULL, NULL, 0.0f, 0, 0, 0}");
                        } else if (fv143.type == FrmValueType::String) {
                            std::string sv143 = fv143.rawText;
                            if (sv143.size() >= 2 && sv143.front() == '"' && sv143.back() == '"')
                                sv143 = sv143.substr(1, sv143.size() - 2);
                            bagLines143.push_back("{L\"" + escapeWideCString(pn143) + "\", 8/*VT_BSTR*/, 0, 0, L\""
                                + escapeWideCString(sv143) + "\", NULL, 0.0f, 0, 0, 0}");
                        }
                        /* Identifier / FrxReference: 跳过 (枚举常量/.frx 二进制, 后续支持) */
                    }
                    /* Fix 149: BeginProperty 字体块 (Font / IconFont(n)) → 设计期 IFont.
                     * stdole 的 IFontDisp 类型库 GUID. VB6 控件的 ReadProperties 会
                     * 直接解引用字体对象 (ctlNewTab.ctl:
                     * `If mTabData(c).IconFontName <> mTabData(c).IconFont.Name`),
                     * 只给默认 Nothing 会空指针解引用 → 异常逃逸 (0xC000041D). */
                    {
                        static const char* kFontGuid143 = "{0BE35203-8F91-11CE-9DE3-00AA004BB851}";
                        for (const auto& blk143 : ctrl.propertyBlocks) {
                            bool isFont143 = false;
                            if (!blk143.blockGuid.empty()) {
                                std::string g143 = blk143.blockGuid;
                                for (auto& ch : g143) ch = (char)toupper((unsigned char)ch);
                                std::string want143 = kFontGuid143;
                                for (auto& ch : want143) ch = (char)toupper((unsigned char)ch);
                                if (g143 == want143) isFont143 = true;
                            }
                            if (!isFont143 && _stricmp(blk143.blockName.c_str(), "Font") == 0) isFont143 = true;
                            if (!isFont143) continue;

                            std::string fName143 = "Tahoma";
                            double fSize143 = 9.0;
                            long fWeight143 = 400, fCharset143 = 0, fFlags143 = 0;
                            auto bit143 = blk143.properties.find("Name");
                            if (bit143 != blk143.properties.end() && bit143->second.type == FrmValueType::String) {
                                std::string s143 = bit143->second.rawText;
                                if (s143.size() >= 2 && s143.front() == '"' && s143.back() == '"')
                                    s143 = s143.substr(1, s143.size() - 2);
                                if (!s143.empty()) fName143 = s143;
                            }
                            bit143 = blk143.properties.find("Size");
                            if (bit143 != blk143.properties.end()) {
                                if (bit143->second.type == FrmValueType::Float) fSize143 = bit143->second.floatValue;
                                else fSize143 = (double)bit143->second.intValue;
                                if (fSize143 <= 0) fSize143 = 9.0;
                            }
                            bit143 = blk143.properties.find("Weight");
                            if (bit143 != blk143.properties.end() && bit143->second.intValue > 0)
                                fWeight143 = (long)bit143->second.intValue;
                            bit143 = blk143.properties.find("Charset");
                            if (bit143 != blk143.properties.end()) fCharset143 = (long)bit143->second.intValue;
                            bit143 = blk143.properties.find("Italic");
                            if (bit143 != blk143.properties.end() && bit143->second.intValue) fFlags143 |= 1;
                            bit143 = blk143.properties.find("Underline");
                            if (bit143 != blk143.properties.end() && bit143->second.intValue) fFlags143 |= 2;
                            bit143 = blk143.properties.find("Strikethrough");
                            if (bit143 != blk143.properties.end() && bit143->second.intValue) fFlags143 |= 4;

                            bagLines143.push_back("{L\"" + escapeWideCString(blk143.blockName)
                                + "\", 9/*VT_DISPATCH(IFont)*/, 0, 0, NULL, L\""
                                + escapeWideCString(fName143) + "\", "
                                + floatFixed6Literal(fSize143) + ", "
                                + std::to_string(fWeight143) + ", "
                                + std::to_string(fCharset143) + ", "
                                + std::to_string(fFlags143) + "}");
                        }
                    }
                    std::string bagArr143 = "NULL";
                    std::string bagCnt143 = "0";
                    if (!bagLines143.empty()) {
                        // 控件数组: 每实例属性不同 → 数组名带索引后缀防重定义
                        bool ocxIsArr143 = knownControlArrays_.count(Symbol::toLower(ctrl.controlName)) != 0;
                        std::string arrName143 = "vb6_ocxprops_" + cIdent(ctrl.controlName);
                        if (ocxIsArr143)
                            arrName143 += "_" + std::to_string(ctrl.index >= 0 ? ctrl.index : 0);
                        c_.emitLine("static const Vb6OcxProp " + arrName143 + "[] = {");
                        c_.indent();
                        for (auto& bl : bagLines143) c_.emitLine(bl + ",");
                        c_.dedent();
                        c_.emitLine("};");
                        bagArr143 = arrName143;
                        bagCnt143 = std::to_string(bagLines143.size());
                    }
                    // 设计期 OleObjectBlob: VB6 建完控件后用 IPersistStreamInit::Load
                    // 把 .frx 里控件自己的持久化数据灌回去 (TeeChart 是 TPF0 流,
                    // 里面才有设计期建好的 Series/Axis/Title)。只交包装头之后的负载。
                    std::string blobArr143 = "NULL";
                    std::string blobSize143 = "0";
                    if (frxLoaded) {
                        auto blobIt143 = c3FindProp(ctrl.properties, "OleObjectBlob");
                        if (blobIt143 != ctrl.properties.end()
                            && blobIt143->second.type == FrmValueType::FrxReference) {
                            auto blob143 = FrxReader::readOleBlob(blobIt143->second.frxOffset);
                            if (blob143.found && !blob143.bytes.empty()) {
                                std::string blobName143 = "vb6_frx_oleblob_" + cIdent(ctrl.controlName);
                                if (ctrl.index >= 0) blobName143 += "_" + std::to_string(ctrl.index);
                                frxArrayDefs_.push_back(bytesToHexArray(
                                    blob143.bytes.data(), blob143.bytes.size(), blobName143));
                                h_.emitLine(bytesToHexArrayDecl(blobName143));
                                blobArr143 = blobName143;
                                blobSize143 = blobName143 + "_size";
                            }
                        }
                    }
                    std::string call143 = "vb6_OcxHost_Create((void*)hwnd, L\"" + clsid143
                              + "\", " + altArg143 + ", " + ocxArg143 + ", "
                              + std::to_string(l143 / 15) + ", " + std::to_string(t143 / 15) + ", "
                              + std::to_string(w143 / 15) + ", " + std::to_string(h143 / 15)
                              + ", L\"" + escapeWideCString(ctrl.controlName) + "\", "
                              + bagArr143 + ", " + bagCnt143 + ", "
                              + blobArr143 + ", " + blobSize143 + ")";
                    if (knownControlArrays_.count(Symbol::toLower(ctrl.controlName))) {
                        int idx143 = ctrl.index >= 0 ? ctrl.index : 0;
                        c_.emitLine("{ void* vb6_ocx_h = " + call143 + ";");
                        c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", "
                                  + std::to_string(idx143) + ", vb6_ocx_h); }  /* Fix 143: OCX 真宿主 (数组) */");
                    } else {
                        c_.emitLine("vb6_hwnd_" + cIdent(ctrl.controlName) + " = " + call143
                                  + ";  /* Fix 143: OCX 真宿主 */");
                        // 设计器 OCX 控件的事件连接点 (见 cgen_form_ctrl_registry.inc 的登记)。
                        // VB6 在控件创建后对控件的事件源接口 Advise, `<控件>_<事件>` 处理器
                        // 才收得到 (CommandBars.Execute ⇒ CommandBars_Execute 一类)。
                        // 只有登记过 (有事件源接口 + 本模块写了处理器) 的控件才发这段。
                        {
                            std::string evtCtrlLower = Symbol::toLower(ctrl.controlName);
                            auto itOcxEvt = knownWithEventsVars_.find(evtCtrlLower);
                            if (itOcxEvt != knownWithEventsVars_.end()) {
                                Symbol* evtCls = symTab_.lookup(itOcxEvt->second);
                                if (evtCls && evtCls->kind == SymbolKind::ComClass
                                    && evtCls->comHasSourceIface
                                    && !evtCls->comSourceIfaceIid.empty()) {
                                    std::string iidStr = evtCls->comSourceIfaceIid;
                                    std::string iidInit = emitGuidInitializer(iidStr);
                                    std::string evtVar = "vb6_evt_" + cIdent(ctrl.controlName);
                                    std::string hwndSlot = "vb6_hwnd_" + cIdent(ctrl.controlName);
                                    if (!iidInit.empty()) {
                                        c_.emitLine("/* 设计器控件事件连接点: " + ctrl.controlName + " */");
                                        c_.emitLine("static int " + evtVar + "_cookie = 0;");
                                        c_.emitLine("static const char* " + evtVar + "_iid = \"" + iidStr + "\";");
                                        c_.emitLine("static const IID " + evtVar + "_iid_struct = " + iidInit + ";");
                                        c_.emitLine("if (" + hwndSlot + ") {");
                                        c_.indent();
                                        if (evtCls->comSourceIfaceIsDispOnly) {
                                            std::vector<std::string> dispids;
                                            std::vector<std::string> callbacks;
                                            for (const auto& evtName : evtCls->eventNames) {
                                                if (!symTab_.lookup(ctrl.controlName + "_" + evtName)) continue;
                                                std::string evtLower = Symbol::toLower(evtName);
                                                auto itDispId = evtCls->comEventDispids.find(evtLower);
                                                int dispid = (itDispId != evtCls->comEventDispids.end()) ? itDispId->second : 0;
                                                dispids.push_back(std::to_string(dispid));
                                                callbacks.push_back(comEvtWrapperName(evtCtrlLower, evtName));
                                            }
                                            if (!dispids.empty()) {
                                                std::string dispidsInit;
                                                for (size_t di = 0; di < dispids.size(); di++) {
                                                    if (di > 0) dispidsInit += ", ";
                                                    dispidsInit += dispids[di];
                                                }
                                                std::string cbsInit;
                                                for (size_t ci = 0; ci < callbacks.size(); ci++) {
                                                    if (ci > 0) cbsInit += ", ";
                                                    cbsInit += "(void(*)(void*,VARIANT*,int,VARIANT*))" + callbacks[ci];
                                                }
                                                c_.emitLine("static int " + evtVar + "_dispids[] = {" + dispidsInit + "};");
                                                c_.emitLine("static void (*" + evtVar + "_cbs[])(void*,VARIANT*,int,VARIANT*) = {" + cbsInit + "};");
                                                c_.emitLine("void* " + evtVar + "_sink = vb6_CreateEventSink(" + evtVar + "_dispids, (void**)"
                                                          + evtVar + "_cbs, " + std::to_string(dispids.size())
                                                          + ", &" + evtVar + "_iid_struct, NULL);");
                                                c_.emitLine("vb6_ComAdvise((IUnknown*)" + hwndSlot + ", " + evtVar + "_iid, "
                                                          + evtVar + "_sink, &" + evtVar + "_cookie);");
                                            }
                                        } else {
                                            c_.emitLine("void* " + evtVar + "_sink = vb6_vsink_" + evtCtrlLower + "_create(NULL);");
                                            c_.emitLine("vb6_ComAdvise((IUnknown*)" + hwndSlot + ", " + evtVar + "_iid, "
                                                      + evtVar + "_sink, &" + evtVar + "_cookie);");
                                        }
                                        c_.dedent();
                                        c_.emitLine("}");
                                    }
                                }
                            }
                        }
                    }
                    ctrlId++;
                    continue;
                }
            }
            // 不可见控件 (Timer等) 跳过
            ctrlId++;
            continue;
        }

        // 提取控件属性
        int left = 0, top = 0, width = 1000, height = 300;
        // Fix 162c-extlist: Caption 缺省 = "" 而不是控件名 —— VB6 的 .frm 只在
        // Caption 非默认值时才写盘, Frame/Label/按钮 的持久化默认值都是空串
        // (控件名只是 IDE 插入时的初始值)。此前回落控件名, extlist 的 Frame2
        // 没写 Caption, 运行时标题栏凭空多出 "Frame2" 字样, 与 VB6 参考图不符。
        std::string ctrlCaption;  // 默认 Caption="" (Fix 162c)
        std::string ctrlText;  // TextBox的Text属性

        auto propIt = c3FindProp(ctrl.properties, "Left");
        if (propIt != ctrl.properties.end()) left = (int)propIt->second.intValue;
        propIt = c3FindProp(ctrl.properties, "Top");
        if (propIt != ctrl.properties.end()) top = (int)propIt->second.intValue;
        propIt = c3FindProp(ctrl.properties, "Width");
        if (propIt != ctrl.properties.end()) width = (int)propIt->second.intValue;
        propIt = c3FindProp(ctrl.properties, "Height");
        if (propIt != ctrl.properties.end()) height = (int)propIt->second.intValue;

        propIt = c3FindProp(ctrl.properties, "Caption");
        if (propIt != ctrl.properties.end() && propIt->second.type == FrmValueType::String) {
            std::string raw = propIt->second.rawText;
            if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                ctrlCaption = raw.substr(1, raw.size() - 2);
            }
        } else if (propIt != ctrl.properties.end()
                   && propIt->second.type == FrmValueType::FrxReference && frxLoaded) {
            // 多行 Caption 存 .frx（如 frmMain.Label1 的工作室联系信息，'$"frmMain.frx":F3E5'）。
            // 以前只认行内字符串 ⇒ 标签标题为空、窗体左下角整块空白。
            auto capTxt = FrxReader::readText(propIt->second.frxOffset);
            if (!capTxt.text.empty()) ctrlCaption = capTxt.text;
        }
        propIt = c3FindProp(ctrl.properties, "Text");
        if (propIt != ctrl.properties.end() && propIt->second.type == FrmValueType::String) {
            std::string raw = propIt->second.rawText;
            if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                ctrlText = raw.substr(1, raw.size() - 2);
            }
        }

