// cgen_form_prelude.inc - emitFormFramework 函数体片段：初始化（frx 加载、菜单ID收集）与窗体属性提取
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 54~144 行，逐行未改。

    std::string formName = frmDesc.formName;
    formName_ = formName;  // M22-Issue6: save for Form Print use

    // P24: Load .frx file if present
    bool frxLoaded = false;
    if (!frmDesc.frxFilePath.empty()) {
        frxLoaded = FrxReader::load(frmDesc.frxFilePath);
        // Fix 195: 文件在, 但读不出来 (损坏/被截断/权限) 同样会静默丢属性值。
        if (!frxLoaded) {
            diag_.warn(DiagnosticID::CodeGenFormResourceMissing, SourceLocation{},
                "无法读取二进制资源文件 " + frmDesc.frxFilePath.filename().string()
                + ": " + FrxReader::lastError()
                + "。窗体中引用该文件的属性, 其设计期取值将被忽略。");
        }
    }
    std::string clsName = "VB6_Form_" + cIdent(formName);    // Win32窗口类名
    std::string wndProc = "vb6_form_wndproc_" + cIdent(formName);  // WndProc函数名
    std::string createFn = "vb6_form_create_" + cIdent(formName);  // 控件创建函数名
    std::string showFn = "vb6_form_show_" + cIdent(formName);      // Show函数名
    int ctrlId = 0;  // P7.6: 控件ID计数器(在WM_COMMAND和CreateControls中复用)
    bool isMDIForm = (frmDesc.formControl.controlType == FrmControlType::MDIForm);  // P7.7
    // 账 #305 第三百三十四刀: MDIForm 的事件过程名是 MDIForm_Load/Resize/Unload/QueryUnload
    // (VB6 语法; 非 MDI 窗体是 Form_*)。此前全部站点只认 Form_* ⇒ MDIForm_Load 定义了
    // 却永远没人调用 (GUISample frmMain 整个初始化都在 MDIForm_Load 里 ⇒ 空白窗口)。
    const char* formEvtBase334 = isMDIForm ? "MDIForm" : "Form";
    bool isMDIChild = frmDesc.isMDIChild;  // P7.7

    // P20-36: 收集菜单项ID映射 (与emitMenuItem/emitMenuClickDispatch一致)
    {
        std::function<void(const FrmControl&, int&)> collectMenuIds;
        collectMenuIds = [&](const FrmControl& menuCtrl, int& mid) {
            for (const auto& child : menuCtrl.children) {
                std::string cap = child.controlName;
                auto capIt2 = child.properties.find("Caption");
                if (capIt2 != child.properties.end() && capIt2->second.type == FrmValueType::String) {
                    std::string raw = capIt2->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') cap = raw.substr(1, raw.size() - 2);
                }
                if (cap == "-") continue;  // separator: no ID
                if (!child.children.empty()) {
                    collectMenuIds(child, mid);  // submenu: recurse, no ID for container
                } else {
                    std::string cLower = child.controlName;
                    std::transform(cLower.begin(), cLower.end(), cLower.begin(), ::tolower);
                    // Fix <vbeclipse>: 菜单控件数组 (同名多个 Index=N 项) —— 首元素
                    // 的 id 是数组基址, 语句级 `mnuX(i).Caption = ...` 发
                    // SetMenu*(GetMenu(hwnd), 基址+i, 值) 时要用。
                    auto prevId = knownMenuIds_.find(cLower);
                    if (prevId != knownMenuIds_.end()) {
                        knownMenuArrayBaseIds_.emplace(cLower, prevId->second);
                    }
                    knownMenuIds_[cLower] = mid;
                    mid++;
                }
            }
        };
        int collId = 1000;
        knownMenuFormHwnd_ = "vb6_hwnd_" + cIdent(formName);
        // 账 §11.291: 菜单项所在的 HMENU 表达式统一到一处（窗体＝菜单栏；UC＝顶层弹出菜单槽）。
        knownMenuRootExpr_ = "(void*)GetMenu((HWND)" + knownMenuFormHwnd_ + ")";
        knownMenuItemRootExpr_.clear();
        knownMenuContainerItems_.clear();
        // C30-8: 顶层菜单项在菜单栏里的位置 (0-based) —— 顶层弹出菜单只能按位置
        // 操作 (MF_POPUP 项没有命令 ID)。与 cgen_form_frame_menu.inc 的建菜单循环
        // 同一个枚举顺序: 每个 Menu 子项 (叶子/弹出/分隔符) 都占一个位置。
        int mPos = 0;
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType != FrmControlType::Menu) continue;
            if (!ctrl.children.empty()) {
                std::string pLower = Symbol::toLower(ctrl.controlName);
                knownMenuPopupPos_[pLower] = mPos;
            }
            mPos++;
        }
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::Menu) collectMenuIds(ctrl, collId);
        }
        // 账 #305 第68刀 (b874): 给每个设计期菜单控件数组分配独立逻辑 ID 命名空间。
        // 与静态 1000+ 段分开，避免 itemOpen(4)=1005 撞 itemRemove / itemAdd 动态项。
        knownMenuArrayLogicalBaseIds_.clear();
        {
            int arrOrd = 0;
            std::unordered_set<std::string> seenArrNames;
            auto capOfMenuArr = [](const FrmControl& c) -> std::string {
                std::string cap = c.controlName;
                auto capIt = c.properties.find("Caption");
                if (capIt != c.properties.end() && capIt->second.type == FrmValueType::String) {
                    std::string raw = capIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"')
                        cap = raw.substr(1, raw.size() - 2);
                }
                return cap;
            };
            std::function<void(const FrmControl&)> assignMenuArrLogical =
                [&](const FrmControl& parent) {
                for (const auto& child : parent.children) {
                    if (capOfMenuArr(child) != "-" && child.index >= 0) {
                        std::string lower = Symbol::toLower(child.controlName);
                        if (seenArrNames.insert(lower).second) {
                            knownMenuArrayLogicalBaseIds_[lower] = 0x40000000 + arrOrd * 256;
                            arrOrd++;
                        }
                    }
                    if (!child.children.empty()) assignMenuArrLogical(child);
                }
            };
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType == FrmControlType::Menu) assignMenuArrLogical(ctrl);
            }
        }
        // 账 §11.291: `PopupMenu mnuPopup` 需要知道“这个容器子树里有哪些命令 ID”，
        // 才能在 TrackPopupMenu 返回后派发到对应的 Click 处理器。按同一编号口径再走一遍。
        {
            auto capOf291f = [](const FrmControl& c) -> std::string {
                std::string cap = c.controlName;
                auto capIt = c.properties.find("Caption");
                if (capIt != c.properties.end() && capIt->second.type == FrmValueType::String) {
                    std::string raw = capIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                        cap = raw.substr(1, raw.size() - 2);
                    }
                }
                return cap;
            };
            std::function<void(const FrmControl&, int&, const std::string&)> walk291f =
                [&](const FrmControl& parent, int& mid, const std::string& containerLower) {
                    for (const auto& child : parent.children) {
                        if (capOf291f(child) == "-") continue;
                        if (!child.children.empty()) {
                            walk291f(child, mid, containerLower);
                        } else {
                            knownMenuContainerItems_[containerLower].push_back({mid, child.controlName});
                            mid++;
                        }
                    }
                };
            int walkId291f = 1000;
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::Menu) continue;
                const std::string clf = Symbol::toLower(ctrl.controlName);
                knownMenuItemRootExpr_[clf] = knownMenuRootExpr_;
                walk291f(ctrl, walkId291f, clf);
            }
        }
    }

    // --- 提取窗体属性 ---
    // .frm 不写 Caption 时 VB6 窗体标题是空串（不是窗体名；frmSplash 无 Caption，
    // 参考产物标题为空，C3 以前默认 formName 会在 splash 上冒出 "frmSplash"）。
    std::string caption = "";
    int clientHeight = 3000;  // 默认客户区高度 (缇)
    int clientWidth = 4680;  // 默认客户区宽度 (缇)
    int startupPos = 3;  // 默认: Windows Default

    auto it = frmDesc.formControl.properties.find("Caption");
    if (it != frmDesc.formControl.properties.end() && it->second.type == FrmValueType::String) {
        // 去掉引号
        std::string raw = it->second.rawText;
        if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
            caption = raw.substr(1, raw.size() - 2);
        }
    }
    it = frmDesc.formControl.properties.find("ClientHeight");
    if (it != frmDesc.formControl.properties.end()) clientHeight = (int)it->second.intValue;
    it = frmDesc.formControl.properties.find("ClientWidth");
    if (it != frmDesc.formControl.properties.end()) clientWidth = (int)it->second.intValue;
    it = frmDesc.formControl.properties.find("StartUpPosition");
    if (it != frmDesc.formControl.properties.end()) startupPos = (int)it->second.intValue;
    // czUI fix: 窗体级 BackColor (OLE &H00BBGGRR) — 交给 RTL 做类背景刷 +
    // Ambient.BackColor, 未指定时保持 -1 (VB6 默认 BTNFACE)
    int formBackColor = -1;
    it = frmDesc.formControl.properties.find("BackColor");
    if (it != frmDesc.formControl.properties.end()) formBackColor = (int)it->second.intValue;
    // 窗体级 ForeColor (OLE 色) — Ambient.ForeColor 的唯一来源 (UserControl 的环境属性
    // = 容器前景色); 未指定时 -1, UC 侧保持原全局值不动.
    int formForeColor = -1;
    it = frmDesc.formControl.properties.find("ForeColor");
    if (it != frmDesc.formControl.properties.end()) formForeColor = (int)it->second.intValue;
    // czUI fix: BorderStyle (默认 2=Sizable)。0=None 时 RTL 创建无边框窗口,
    // 否则自绘标题栏 (BorderStyle=None 的 .ctl 窗体) 会叠在系统标题栏下面。
    int formBorderStyle = 2;
    it = frmDesc.formControl.properties.find("BorderStyle");
    if (it != frmDesc.formControl.properties.end()) formBorderStyle = (int)it->second.intValue;
    // VB6 BorderStyle=3 (Fixed Dialog) + ControlBox=False 的窗体没有标题栏，只有
    // 3px 固定边框（参考 API_Bible frmSplash: style=WS_BORDER|…, 无 WS_CAPTION,
    // 外框 450x301 = 客户区 444x295 + 6）。缺省 ControlBox=True。
    int formControlBox = 1;
    it = frmDesc.formControl.properties.find("ControlBox");
    if (it != frmDesc.formControl.properties.end()) formControlBox = (it->second.intValue != 0) ? 1 : 0;
    // b863: Form.ShowInTaskbar (缺省 True；.frm 写 0 'False 时创建阶段就去掉任务栏按钮)。
    // KafraDesk frmMain/frmPopup/frmBlurb 三个 BorderStyle=0 窗都显式 False，但 RTL
    // 以前对所有 None 窗体硬挂 WS_EX_APPWINDOW，Win11 任务栏便给每个可见顶层窗各画
    // 一个缩略图。VB6 原版参考 exe 这几扇窗无 WS_EX_APPWINDOW（且 owner 为隐藏的
    // ThunderMain），任务栏/Alt+Tab 都不出现。
    int formShowInTaskbar = 1;
    it = frmDesc.formControl.properties.find("ShowInTaskbar");
    if (it != frmDesc.formControl.properties.end()) formShowInTaskbar = (it->second.intValue != 0) ? 1 : 0;
    // 窗体级 OLEDropMode (0=无/1=Manual/2=Automatic): 设计期非 0 时, load 里把窗体
    // 注册成 OLE 放置目标 (与控件那条同一出口, 见 cgen_form_ctrl_style_apply.inc)。
    // 运行期由 `vb6_SetOLEDropMode` 切 —— Processor.bas 的
    // `FormMain.OLEDropMode = vbOLEDropNone/vbOLEDropManual` 就是这一对。
    int formOLEDropMode = 0;
    it = frmDesc.formControl.properties.find("OLEDropMode");
    if (it != frmDesc.formControl.properties.end()) formOLEDropMode = (int)it->second.intValue;

    // czUI fix: UC 事件接线 (文件作用域) — 对每个工程内 UserControl 实例:
    // 解析 .ctl 的 Public Event 声明, 若窗体代码定义了 <实例>_<事件> 处理器,
    // 则发射 处理器前向声明 + thunk + sink 表 (文件作用域, 函数体内不能定义函数),
    // attach 行存入 ucEventAttach_ 供 CreateControls 挂接。
    {
        std::string frmLowCode;
        if (designerFiles_) {
            for (const auto& kvFrm : *designerFiles_) {
                if (Symbol::toLower(kvFrm.first) == Symbol::toLower(formName)) {
                    frmLowCode = Symbol::toLower(kvFrm.second.codeSection);
                    break;
                }
            }
        }
        /* 账 #305 第五百零一刀: 嵌套在窗体容器 (如 vkFrame4) 里的工程内 UC 事件同样要在
           这一趟接线 —— 以前只遍历 formControl.children 顶层 ⇒ vkFrame4 内的 vkCommand4..11 /
           vkCheck1..4 全无 _sink/thunk，Form1.frm 里的 vkCommand5_Click 等处理器从未被调用
           (LAUNCH ME “添加 1000 条记录”点了没反应)。递归到容器子控件并保留原有顺序。 */
        auto wireUcEventsPre = [&](auto&& self, const FrmControl& child) -> void {
          do {
            const FrmFile* ucSpecEvt = findUserControlSpec(child.controlTypeName);
            if (!ucSpecEvt) break;
            // 解析 Public Event 声明 —— 账 b722 (第二十一刀): 与 `.ctl` 容器车道同问一位主人
            // (parseUcPublicEvents)。实现连同账 #222 / #259 / #305-256 的三段教训注释一起
            // 搬去 cgen_com_events.cpp, 窗体车道这里只消费答案。
            std::vector<UcEventSpec> ucEventsPre = parseUcPublicEvents(ucSpecEvt);
            if (ucEventsPre.empty()) break;
            std::string ucShort = child.controlTypeName;
            size_t dotUc = ucShort.rfind('.');
            if (dotUc != std::string::npos) ucShort = ucShort.substr(dotUc + 1);
            std::string evtPrefixType = "vb6_events_" + cIdent(ucShort);
            // 账 #222: 控件数组元素的设计期 Index 带进名字 (非数组恒空后缀) —— 以前 24 枚元素
            // 各发一套**同名**的 thunk / sink / 前向声明, 实测就是 ucProgressCircular 编不过的
            // 那 1 条 C2084 + 24 条 C2198 (Form1.c)。
            const bool isArrayElem = child.index >= 0;
            const std::string elemSfx = isArrayElem ? ("_" + std::to_string(child.index)) : std::string();
            std::string sinkVar = "_sink_" + cIdent(child.controlName) + elemSfx;
            const std::string attachKey = ctrlElemKey(child.controlName, child.index);
            bool anyHandler = false;
            std::vector<std::string> attachLines;
            for (const auto& ev : ucEventsPre) {
                std::string handlerLower = Symbol::toLower(child.controlName + "_" + ev.name);
                // Fix 160x: 精确匹配事件处理子例程 — 子串 find 会把
                // "sub vbflexgrid1_scrolltip(...)" 误判为存在 "vbflexgrid1_scroll"
                // (MainForm VBFlexGrid1 无 Scroll 处理但 c3 为其声明 thunk →
                // MainForm.c C2129 "静态函数已声明但未定义"). 匹配到 '(' 才算定义.
                // ucSegmentedControl: Form1.frm 里的 ItemMouseEnter/MouseEnter 处理器
                // 整段是**注释掉**的 ('Private Sub ...)，旧 find 仍会命中注释 ⇒ 发 thunk
                // 引用不存在的处理函数 ⇒ LNK2019。这里要求命中行首非注释、且过程名后接 '('/'  ('。
                if (!frmHasSubDefinition(frmLowCode, handlerLower)) continue;
                anyHandler = true;
                // Fix <vbeclipse> rev17: 登记"这条过程是事件处理器" —— visit(SubDecl&)
                // 据此把形参按事件 ABI (ByVal) 发, 与下面 thunk 的 arg 类型、
                // emitEventSink 的 typedef、RaiseEvent 发送侧三处对齐 (见状态区注释)。
                ucEventHandlers_.insert(handlerLower);
                // 账 #222: 登记之后**立刻**把这枚处理器的形参翻成事件 ABI (ByVal) —— 翻在
                // visit(SubDecl) 里太晚: 模块级前置声明那一趟已经按 VB 默认(ByRef)把原型发出去了,
                // 于是同一枚函数在产物里有三种形参表 (ByRef 声明 / 零形参声明 / ByVal 定义)。
                // emitFormFramework 在 decl-pass 里跑在那一趟之前 (cgen_base_generate_decl_pass.inc
                // :40 与 :46), 所以这里翻一次, 声明与定义就同源了。
                bool handlerHasIndex = prepareEventHandlerProc(module, handlerLower, ev.pbyaddr);
                std::string fnOrig = cIdent(child.controlName) + "_" + cIdent(ev.name);
                // 链接期收口 C (PD §56.65): thunk 调用的目标是处理器**声明的拼写** (见
                // handlerDeclaredName) —— `Begin ... cmdOK` 的处理器可以写成 CmdOK_Click。
                // thunk 自己的名字照旧 (只认控件 + 事件, 一枚控件一枚)。
                std::string fnTarget = handlerDeclaredName(module, handlerLower);
                fnTarget = fnTarget.empty() ? fnOrig : cIdent(fnTarget);
                std::string frmPrefix = "vb6_" + cIdent(formName) + "_";
                std::string thunkName = frmPrefix + "evtThunk_" + fnOrig + elemSfx;
                // 前向声明**不在这里发** (原来这里逐元素发一份零形参的, 既与定义不同源又自己
                // 重复 24 遍): 模块级那一趟发的才是唯一的一份。
                // 账 b722: thunk 的形参表与实参串交给唯一发射口 (emitUcEventThunk)。
                // 窗体是单例 ⇒ 处理器无 me ⇒ 首实参空串; 元素号那一枚照旧 (账 #222)。
                emitUcEventThunk(thunkName, ev, frmPrefix + fnTarget, std::string(),
                                 handlerHasIndex && isArrayElem, child.index);
                std::string evtCbType = "vb6_evt_" + cIdent(ucShort) + "_" + cIdent(ev.name) + "_cb";
                attachLines.push_back(sinkVar + ".on" + cIdent(ev.name) + " = (" + evtCbType + ")" + thunkName + ";");
                const std::string ucEvKey = attachKey + "." + Symbol::toLower(ev.name);
                ucSinkEvents_.insert(attachKey + "." + Symbol::toLower(ev.name));
                {
                    const std::string evLow = Symbol::toLower(ev.name);
                    bool nonStdEvt = false;
                    if (evLow == "mouseenter" || evLow == "mouseleave" ||
                        evLow == "mousehover" || evLow == "dblclick") {
                        nonStdEvt = !ev.ptypes.empty();
                    } else if (evLow == "mousedown" || evLow == "mouseup" ||
                               evLow == "mousemove") {
                        // 只比形参个数不够: MyMultiTextBox.MouseMove 自定义事件也是 4 参,
                        // 但表为 (Integer, Single, Single, String) != 标准 (Integer, Integer,
                        // Single, Single)。漏标后窗体同时生成按指针传参的 extender 子类派发
                        // vb6_<form>_<ctrl>_MouseMove(&button,&shift,&x,&y), 与自定义事件
                        // 按值/BSTR 的处理器同名不同 ABI; C 块作用域 extern 遮蔽不报错,
                        // 鼠标移到 UserControl 宿主上时把栈指针当 BSTR 传进
                        // BSTR_FromBSTR -> memcpy 巨长崩溃 (API_Bible mtbShowDeclare)。
                        nonStdEvt = ev.ptypes.size() != 4
                                 || ev.ptypes[0] != "int16_t"
                                 || ev.ptypes[1] != "int16_t"
                                 || ev.ptypes[2] != "float"
                                 || ev.ptypes[3] != "float";
                    }
                    if (nonStdEvt) ucSinkNonStdEvents_.insert(ucEvKey);
                }
            }
            if (anyHandler) {
                c_.emitLine("static " + evtPrefixType + " " + sinkVar + ";");
                ucEventAttach_[attachKey].lines = attachLines;
                ucEventAttach_[attachKey].sinkVar = sinkVar;
            }
          } while (false);
          for (const auto& grand : child.children) self(self, grand);
        };
        for (const auto& child : frmDesc.formControl.children) wireUcEventsPre(wireUcEventsPre, child);
    }

    // P24: Form.Icon from .frx
    // Fix 161f: 数据是否可用要在 prelude 这里判一次并记入标志; 早先 create 片段
    // 只看"Icon 属性存在 + frxLoaded"就 emit vb6_frx_icon_* 引用, 遇到 .frx 里
    // 没有真图标数据的工程 (如 extlist FLVStyles.frx 只有 12 字节属性袋) ⇒
    // readPicture 返回空 ⇒ 数组不生成而引用照发 ⇒ C2065 未声明的标识符。
    bool formIconHasData_ = false;
    {
        auto iconIt = frmDesc.formControl.properties.find("Icon");
        if (iconIt != frmDesc.formControl.properties.end() && iconIt->second.type == FrmValueType::FrxReference && frxLoaded) {
            auto pic = FrxReader::readPicture(iconIt->second.frxOffset, false);
            if (!pic.data.empty()) {
                formIconHasData_ = true;
                std::string varName = "vb6_frx_icon_" + cIdent(formName);
                frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                h_.emitLine(bytesToHexArrayDecl(varName));
                // Will be used in WM_CREATE to set window icon
                // Store a flag for later code generation
            }
        }
    }
    // P24: Form.Picture from .frx
    bool formPicHasData_ = false;
    {
        auto picIt2 = frmDesc.formControl.properties.find("Picture");
        if (picIt2 != frmDesc.formControl.properties.end() && picIt2->second.type == FrmValueType::FrxReference && frxLoaded) {
            auto pic = FrxReader::readPicture(picIt2->second.frxOffset, false);
            if (!pic.data.empty()) {
                formPicHasData_ = true;
                std::string varName = "vb6_frx_bgpic_" + cIdent(formName);
                frxArrayDefs_.push_back(bytesToHexArray(pic.data.data(), pic.data.size(), varName));
                h_.emitLine(bytesToHexArrayDecl(varName));
            }
        }
    }
