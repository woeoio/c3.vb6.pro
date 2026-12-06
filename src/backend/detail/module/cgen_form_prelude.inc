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
    std::string caption = formName;  // 默认标题=窗体名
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
        for (const auto& child : frmDesc.formControl.children) {
            const FrmFile* ucSpecEvt = findUserControlSpec(child.controlTypeName);
            if (!ucSpecEvt) continue;
            // 解析 Public Event 声明
            struct UcEvtPre {
                std::string name;
                std::string lowName;
                std::vector<std::string> ptypes;
                std::vector<char> pbyaddr;   // 账 #305 256: 每一位事件形参按不按地址递
            };
            std::vector<UcEvtPre> ucEventsPre;
            {
                std::string lowCode = Symbol::toLower(ucSpecEvt->codeSection);
                // 形参 C 类型**不在这里另立一张表**: 回调 typedef (emitEventSink) 与容器侧处理器
                // 原型都出自 mapTypeRef, 这里是第三处, 必须同源。账 #222 首版留着这张表,
                // 它缺 Variant 一档 (掉 default "int32_t"), 于是门 #350 上 charts_ucTreeMaps
                // 两档红: typedef 传 vb6_VARIANT、处理器收 vb6_VARIANT, thunk 却声明 int32_t a0
                // = C2440 + C4024。Integer 那一档同样对不上 (表给 int32_t, mapTypeRef 给 int16_t,
                // VBFlexGrid 三十多枚事件形参全在这一档上), 一并收掉。
                // 类型名从 .ctl 的 `Public Event` 文本里切出来, 现拼一枚 SimpleTypeRef 喂给
                // mapTypeRef。它顺带登记的类指针前向声明走 usedClassTypes_, 注入点在 .h 顶部
                // (#include 之后), 所以这一趟登记也来得及。
                size_t pos = 0;
                while (true) {
                    size_t e = lowCode.find("public event ", pos);
                    if (e == std::string::npos) break;
                    size_t nameStart = e + 13;
                    size_t lp = lowCode.find('(', nameStart);
                    size_t eol = lowCode.find('\n', nameStart);
                    if (lp == std::string::npos || (eol != std::string::npos && lp > eol)) { pos = nameStart; continue; }
                    UcEvtPre ev;
                    ev.name = ucSpecEvt->codeSection.substr(nameStart, lp - nameStart);
                    ev.lowName = Symbol::toLower(ev.name);
                    size_t rp = lowCode.find(')', lp);
                    // Fix 259: 上面那一句是**朴素**找 `)` —— 形参表里只要有数组形参
                    // (`ByRef State() As Boolean`), 它抓到的是 **`State()` 自己的右括号**,
                    // 于是 args 只到 `..., ByRef State(` 为止 ⇒ 少一枚形参。
                    //   实测 ComCtlsDemo MonthView.ctl:128 / DTPicker.ctl:154
                    //     Public Event GetDayBold(ByVal StartDate As Date, ByVal Count As Long,
                    //                             ByRef State() As Boolean)
                    //   ⇒ thunk 只声明/只传 2 个 (typedef 那头是 3 个: vb6_evt_*_cb
                    //     (void*, double, int32_t, vb6_SafeArray1D*)) ⇒ C2198 ×2
                    //     (MainForm.c 44/46)。按**括号深度**找配对的右括号。
                    // 注: lowCode 与 codeSection 等长 (ASCII 小写化), 索引可以直接互用。
                    {
                        int depth259 = 0;
                        size_t scan259 = lp;
                        while (scan259 < lowCode.size()) {
                            if (lowCode[scan259] == '(') depth259++;
                            else if (lowCode[scan259] == ')') {
                                depth259--;
                                if (depth259 == 0) break;
                            }
                            scan259++;
                        }
                        rp = (scan259 < lowCode.size()) ? scan259 : std::string::npos;
                    }
                    if (rp != std::string::npos && (eol == std::string::npos || rp < eol)) {
                        std::string args = ucSpecEvt->codeSection.substr(lp + 1, rp - lp - 1);
                        std::string argsLow = Symbol::toLower(args);
                        size_t pcur = 0;
                        while (true) {
                            size_t asPos = argsLow.find(" as ", pcur);
                            if (asPos == std::string::npos) break;
                            size_t tStart = asPos + 4;
                            size_t tEnd = tStart;
                            while (tEnd < args.size() && args[tEnd] != ',') tEnd++;
                            std::string ty = args.substr(tStart, tEnd - tStart);
                            while (!ty.empty() && ty.front() == ' ') ty.erase(ty.begin());
                            while (!ty.empty() && (ty.back() == ' ' || ty.back() == '\r')) ty.pop_back();
                            // Fix 259: 数组形参的 `()` 挂在**形参名**上 (在 `As` 之前),
                            // 所以类型文本 (ty) 里看不见它 —— 但它决定 C 侧是 SAFEARRAY*
                            // (typedef 那头就是这个)。截出本形参从上一个逗号到 ` as ` 的
                            // 名字段, 见 `()` 就按 mapType 的数组档定型 (与
                            // cgen_base_type.cpp:61-67 的 `vb6_SafeArray1D*` 同一答案)。
                            size_t nameFrom = pcur;
                            size_t prevComma = args.find(',', nameFrom);
                            while (prevComma != std::string::npos && prevComma < asPos) {
                                nameFrom = prevComma + 1;
                                prevComma = args.find(',', nameFrom);
                            }
                            const std::string nameSeg = argsLow.substr(
                                nameFrom, asPos > nameFrom ? asPos - nameFrom : 0);
                            const bool isArrParam259 = nameSeg.find("()") != std::string::npos;
                            // 账 #222: 与 typedef / 处理器原型同源 (见上面那段注释)。
                            SimpleTypeRef tyRefPre(SourceLocation{}, ty);
                            std::string cty = isArrParam259 ? std::string("vb6_SafeArray1D*")
                                                            : mapTypeRef(&tyRefPre);
                            ev.ptypes.push_back(cty);
                            // 账 #305 第二百五十六刀: 这一位按不按地址，问的是同一位主人
                            // (emitEventSink 的 typedef、thunk、处理器形参三处都问它)。
                            // 声明是这里从 .ctl 文本里切的，所以 ByRef 那一档也从同一段文本认。
                            ev.pbyaddr.push_back(eventParamByAddress(
                                nameSeg.find("byref") != std::string::npos, /*isByVal=*/false,
                                /*isUserControl=*/true, isArrParam259) ? 1 : 0);
                            pcur = tEnd;
                        }
                    }
                    bool dup = false;
                    for (const auto& prev : ucEventsPre)
                        if (prev.lowName == ev.lowName) { dup = true; break; }
                    if (!dup && !ev.name.empty()) ucEventsPre.push_back(ev);
                    pos = nameStart;
                }
            }
            if (ucEventsPre.empty()) continue;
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
                std::string thunkSig = "void* handler";
                for (size_t i = 0; i < ev.ptypes.size(); i++) {
                    // 账 #305 256: 按地址那一位的星号由主人挂 (与 typedef 同一句问、同一个答案)
                    const bool byAddr256 = i < ev.pbyaddr.size() && ev.pbyaddr[i] != 0;
                    thunkSig += ", " + eventParamCDecl(ev.ptypes[i], byAddr256,
                                                       "a" + std::to_string(i));
                }
                std::string callArgs = "";
                if (handlerHasIndex && isArrayElem)
                    callArgs += std::to_string(child.index);   // VB6: 数组元素的处理器第一形参是元素号
                for (size_t i = 0; i < ev.ptypes.size(); i++)
                    callArgs += (callArgs.empty() ? "" : ", ") + std::string("a") + std::to_string(i);
                c_.emitLine("static void " + thunkName + "(" + thunkSig + ") { " + frmPrefix + fnTarget + "(" + callArgs + "); }");
                std::string evtCbType = "vb6_evt_" + cIdent(ucShort) + "_" + cIdent(ev.name) + "_cb";
                attachLines.push_back(sinkVar + ".on" + cIdent(ev.name) + " = (" + evtCbType + ")" + thunkName + ";");
                ucSinkEvents_.insert(attachKey + "." + Symbol::toLower(ev.name));
            }
            if (anyHandler) {
                c_.emitLine("static " + evtPrefixType + " " + sinkVar + ";");
                ucEventAttach_[attachKey].lines = attachLines;
                ucEventAttach_[attachKey].sinkVar = sinkVar;
            }
        }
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
