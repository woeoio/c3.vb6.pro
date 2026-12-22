// cgen_form_wndproc_subclass.inc - emitFormFramework 函数体片段：.c 实现开头 —— Form_Unload trampoline 与需子类化控件的 WndProc
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 262~597 行，逐行未改。

    // --- .c文件: 实现 ---

    // Form_Unload trampoline (如果存在Form_Unload)
    {
        std::string formUnloadFn = cProcName(std::string(formEvtBase334) + "_Unload", AccessLevel::Private);
        auto* unloadSym = symTab_.lookup(std::string(formEvtBase334) + "_Unload");
        if (unloadSym) {
            c_.emitLine("// Form_Unload trampoline: bridge callback int(*)(void) to void(int16_t*)");
            c_.emitLine("static int " + formUnloadFn + "_trampoline(void) {");
            c_.indent();
            c_.emitLine("int16_t vb6_cancel = 0;");
            c_.emitLine("extern void " + formUnloadFn + "(int16_t*);");
            c_.emitLine(formUnloadFn + "(&vb6_cancel);");
            c_.emitLine("return (int)vb6_cancel;");
            c_.dedent();
            c_.emitLine("}");
            c_.emitBlank();
        }
    }
    // P18-F: 生成需要子类化的控件的 subclass WndProc
    // 需要子类化的条件: 控件有MouseEnter/MouseLeave/MouseDown/MouseUp/MouseMove/KeyPress/KeyDown/KeyUp事件处理器
    // 或者 PictureBox/Frame/Label 有 GotFocus/LostFocus 事件处理器(这些控件不通过WM_COMMAND发送焦点通知)
    {
        struct SubclassInfo {
            std::string ctrlName;      // 控件名(原始大小写)
            std::string hwndVar;       // HWND变量名
            bool hasGotFocus = false;
            bool hasLostFocus = false;
            bool hasMouseEnter = false;
            bool hasMouseLeave = false;
            bool hasMouseDown = false;
            bool hasMouseUp = false;
            bool hasMouseMove = false;
            bool hasKeyPress = false;
            bool hasKeyDown = false;
            bool hasKeyUp = false;
            bool hasDblClick = false;
            bool hasClick = false;     // C29-SL-d: 子类化那一条路补上的常规 Click
            bool hasMouseHover = false;
            bool hasValidate = false;
            bool hasPaint = false;   // Fix 185: 控件级 _Paint (PictureBox.Print/Cls 的落点)
            bool isGraphical = false; // 账 #305 第394刀: Graphical OptionButton/CheckBox → 子类自绘色块
            FrmControlType ctrlType;
            int arrayIndex = -1;     // 控件数组索引 (-1=非数组) —— GotFocus/Click 等事件
                                     // 处理器带 Index 形参时, 转发站按它实参化
        };
        std::vector<SubclassInfo> subclassCtrls;
        std::unordered_set<std::string> emitted;
        // UC 自定义事件与 VB6 标准事件同名时 (Systray.ctl 的 Public Event MouseUp(Button, ID)),
        // 该名字已由 cgen_form_prelude.inc 的自定义事件 sink 接管, 不可再按标准事件
        // 子类化转发 (会以标准 4 参签名调用户 2 参处理器 -> C2275/C2198).
        auto hasStdEvt = [&](const FrmControl& c, const char* evName) -> bool {
            if (!symTab_.lookup(c.controlName + "_" + evName)) return false;
            const std::string key = ctrlElemKey(c.controlName, c.index)
                                  + "." + Symbol::toLower(evName);
            return ucSinkEvents_.count(key) == 0;
        };
        // 账 #305 第376刀: 定义侧原来"顶层 + 容器的直接子控件"两趟手抄, 只覆盖 **1 层**
        // 嵌套; 而安装侧 cgen_form_frame_menu.inc 的 subclassContainerChildren 是**递归**
        // 多层 ⇒ 嵌套 ≥2 层的控件 (CheckBoxCombo demo: optLongestTextMode 在 Form→Frame1→
        // Picture1→Frame3→Picture5、cmdAdd 在 Form→Frame1→Picture4) 被 install 引用却没
        // 生成 vb6_ctrl_subproc_<名> 定义 → C2065。把**第二趟 (loop B) 改成递归**其深层后代
        // (容器判据 controlIsContainerType 与安装侧同一处), 第一趟 (loop A, 顶层) 原样不动
        // ⇒ ≤1 层的既有 bless 工程发码逐字节不变, 只在真有 ≥2 层子类控件时追加定义。
        // 保留两趟各自的 SubclassInfo 内联构造 = check_uc_array_event_sites E1 数的两处
        // sink-Click arm 站点 (合并成一趟会让该结构锁掉到 3, E1 红)。
        // loop A: 顶层控件
        for (const auto& ctrl : frmDesc.formControl.children) {
            std::string ctrlNameLower = ctrl.controlName;
            std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
            if (emitted.count(ctrlNameLower)) continue;
            emitted.insert(ctrlNameLower);
            if (ctrl.controlType == FrmControlType::Timer ||
                ctrl.controlType == FrmControlType::Menu ||
                ctrl.controlType == FrmControlType::CommonDialog ||
                ctrl.controlType == FrmControlType::WebBrowser) continue;
            SubclassInfo info;
            info.ctrlName = ctrl.controlName;
            info.ctrlType = ctrl.controlType;
            info.arrayIndex = ctrl.index;
            if (knownControlArrays_.count(ctrlNameLower)) {
                info.hwndVar = "(void*)vb6_arr_" + cIdent(ctrl.controlName) + ".hwnds[0]";
            } else {
                info.hwndVar = "vb6_hwnd_" + cIdent(ctrl.controlName);
            }
            if (!controlFocusFromNativeNotify(ctrl.controlType)) {
                info.hasGotFocus = symTab_.lookup(ctrl.controlName + "_GotFocus") != nullptr;
                info.hasLostFocus = symTab_.lookup(ctrl.controlName + "_LostFocus") != nullptr;
            }
            info.hasValidate = symTab_.lookup(ctrl.controlName + "_Validate") != nullptr;
            info.hasMouseEnter = hasStdEvt(ctrl, "MouseEnter");
            info.hasMouseLeave = hasStdEvt(ctrl, "MouseLeave");
            info.hasMouseDown = hasStdEvt(ctrl, "MouseDown");
            info.hasMouseUp = hasStdEvt(ctrl, "MouseUp");
            info.hasMouseMove = hasStdEvt(ctrl, "MouseMove");
            info.hasKeyPress = symTab_.lookup(ctrl.controlName + "_KeyPress") != nullptr;
            info.hasKeyDown = symTab_.lookup(ctrl.controlName + "_KeyDown") != nullptr;
            info.hasKeyUp = symTab_.lookup(ctrl.controlName + "_KeyUp") != nullptr;
            info.hasDblClick = hasStdEvt(ctrl, "DblClick");
            info.hasClick = !controlClickFromNativeNotify(ctrl.controlType) &&
                            symTab_.lookup(ctrl.controlName + "_Click") != nullptr &&
                            !ucSinkEvents_.count(ctrlElemKey(ctrl.controlName, ctrl.index) + ".click");
            info.hasMouseHover = hasStdEvt(ctrl, "MouseHover");
            info.hasPaint = (ctrl.controlType == FrmControlType::PictureBox) &&
                            (symTab_.lookup(ctrl.controlName + "_Paint") != nullptr);
            info.isGraphical = isGraphicalButtonCtrl(ctrl);  // 账 #305 第394刀
            if (controlNeedsSubclass(ctrl)) {
                subclassCtrls.push_back(std::move(info));
            }
        }
        // loop B: 容器后代, **递归** (原只 1 层 → 深层控件被 install 却漏定义, 第376刀修)
        {
            std::function<void(const FrmControl&)> walk = [&](const FrmControl& container) -> void {
                for (const auto& child : container.children) {
                    std::string childNameLower = child.controlName;
                    std::transform(childNameLower.begin(), childNameLower.end(), childNameLower.begin(), ::tolower);
                    if (emitted.count(childNameLower)) continue;
                    emitted.insert(childNameLower);
                    if (child.controlType == FrmControlType::Timer ||
                        child.controlType == FrmControlType::Menu ||
                        child.controlType == FrmControlType::CommonDialog ||
                        child.controlType == FrmControlType::WebBrowser) continue;
                    SubclassInfo info;
                    info.ctrlName = child.controlName;
                    info.ctrlType = child.controlType;
                    info.arrayIndex = child.index;
                    // 与 loop A 同口径: 数组控件走 vb6_arr_ 档
                    if (knownControlArrays_.count(childNameLower)) {
                        info.hwndVar = "(void*)vb6_arr_" + cIdent(child.controlName) + ".hwnds[0]";
                    } else {
                        info.hwndVar = "vb6_hwnd_" + cIdent(child.controlName);
                    }
                    if (!controlFocusFromNativeNotify(child.controlType)) {
                        info.hasGotFocus = symTab_.lookup(child.controlName + "_GotFocus") != nullptr;
                        info.hasLostFocus = symTab_.lookup(child.controlName + "_LostFocus") != nullptr;
                    }
                    info.hasValidate = symTab_.lookup(child.controlName + "_Validate") != nullptr;
                    info.hasMouseEnter = hasStdEvt(child, "MouseEnter");
                    info.hasMouseLeave = hasStdEvt(child, "MouseLeave");
                    info.hasMouseDown = hasStdEvt(child, "MouseDown");
                    info.hasMouseUp = hasStdEvt(child, "MouseUp");
                    info.hasMouseMove = hasStdEvt(child, "MouseMove");
                    info.hasKeyPress = symTab_.lookup(child.controlName + "_KeyPress") != nullptr;
                    info.hasKeyDown = symTab_.lookup(child.controlName + "_KeyDown") != nullptr;
                    info.hasKeyUp = symTab_.lookup(child.controlName + "_KeyUp") != nullptr;
                    info.hasDblClick = hasStdEvt(child, "DblClick");
                    info.hasClick = !controlClickFromNativeNotify(child.controlType) &&
                                    symTab_.lookup(child.controlName + "_Click") != nullptr &&
                                    !ucSinkEvents_.count(ctrlElemKey(child.controlName, child.index) + ".click");
                    info.hasMouseHover = hasStdEvt(child, "MouseHover");
                    info.hasPaint = (child.controlType == FrmControlType::PictureBox) &&
                                    (symTab_.lookup(child.controlName + "_Paint") != nullptr);
                    info.isGraphical = isGraphicalButtonCtrl(child);  // 账 #305 第394刀
                    if (controlNeedsSubclass(child)) {
                        subclassCtrls.push_back(std::move(info));
                    }
                    // 递归进更深的容器后代
                    if (!child.children.empty() && controlIsContainerType(child)) {
                        walk(child);
                    }
                }
            };
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (controlIsContainerType(ctrl)) {   // 账 #167 唯一出口 controlIsContainerType
                    walk(ctrl);
                }
            }
        }
        // 为每个需要子类化的控件生成 subclass WndProc
        for (const auto& info : subclassCtrls) {
            knownSubclassCtrls_.insert(Symbol::toLower(info.ctrlName));
            std::string subProcName = "vb6_ctrl_subproc_" + cIdent(info.ctrlName);
            c_.emitLine("// P18-F: Subclass WndProc for " + info.ctrlName);
            c_.emitLine("static LRESULT CALLBACK " + subProcName + "(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {");
            c_.indent();

            // 事件转发调用文本: 控件**数组**的事件处理器带 `Index As Integer` 首形参
            // (btnTab_GotFocus(Index As Integer), Outlook2013 pageBackstageSend:528),
            // 转发站必须把数组下标实参化 —— 此前一律 0 参调用 (C2198)。
            // 「发一次事件」的语句块 (不带 if 前缀)。控件数组且处理器写了 Index 首形参时
            // 把数组下标实参化; 否则按 0 参调用。
            auto evCallBlock = [&](const char* suffix) -> std::string {
                Symbol* evSym = symTab_.lookup(info.ctrlName + suffix);
                std::string fn = eventHandlerFn(info.ctrlName, suffix);
                if (evSym && !evSym->P().params.empty() && info.arrayIndex >= 0) {
                    // 富贵竹 FIX-009 R2b: 下标不能再取编译期常量 info.arrayIndex
                    // (40 个 Label 一律答 39)。安装侧逐元素打了 si+1, 这里读回再减 1。
                    return "{ extern void " + fn + "(int16_t*); int16_t vb6_evindex = "
                           "(int16_t)((INT_PTR)GetPropW(hwnd, L\"VB6_CtrlArrIndex\") - 1); "
                         + fn + "(&vb6_evindex); }";
                }
                return "{ extern void " + fn + "(); " + fn + "(); }";
            };
            // 富贵竹 FIX-009 R2b: MouseMove 的实参个数由处理器自己决定。
            // 控件数组 + 处理器 5 形参 (Index, Button, Shift, X, Y) 必须发 5 实参;
            // 旧发码恒按 4 实参发, MSVC /TC 只报 C4030/C4028 警告 ⇒ 运行时参数整体错位。
            // 非数组 (4 形参) 与「数组但处理器未写 Index」保持原 4 实参, 逐字不变。
            auto emitMouseMoveCall = [&]() {
                Symbol* evSym = symTab_.lookup(info.ctrlName + "_MouseMove");
                std::string fn = eventHandlerFn(info.ctrlName, "_MouseMove");
                if (info.arrayIndex >= 0 && evSym && evSym->P().params.size() >= 5) {
                    c_.emitLine("int16_t vb6_evindex = (int16_t)((INT_PTR)GetPropW(hwnd, L\"VB6_CtrlArrIndex\") - 1);");
                    c_.emitLine("extern void " + fn + "(int16_t*, int16_t*, int16_t*, float*, float*); "
                                + fn + "(&vb6_evindex, &vb6_button, &vb6_shift, &vb6_x, &vb6_y); }");
                } else {
                    c_.emitLine("extern void " + fn + "(int16_t*, int16_t*, float*, float*); "
                                + fn + "(&vb6_button, &vb6_shift, &vb6_x, &vb6_y); }");
                }
            };
            // 富贵竹 FIX-009 §7: 剩下六条转发臂 (_MouseDown/_MouseUp/_KeyPress/
            // _KeyDown/_KeyUp/_DblClick) 的控件数组 Index 与 evCallMouseMove 同口径补齐。
            // 命中判据 = 数组控件 + 处理器首形参名 Index + 形参数够"数组版完整签名"。
            // 命中时首参传运行时下标 (安装侧 SetPropW(si+1) 读回再 -1)；未命中 (非数组、
            // 或处理器没写 Index) ⇒ 发码与修前逐字相同，零回归。
            // 形参名判据是必需的: _DblClick 单形参既可能是数组的 Index，也可能是 UC/OCX
            // 的 Cancel 出参，只看 params.size() 会把 Cancel 当 Index 传成下标。
            auto evIndexArm = [&](const char* suffix, size_t arrayParamCount) {
                const Symbol* sym = symTab_.lookup(info.ctrlName + suffix);
                return info.arrayIndex >= 0 && sym
                    && sym->P().params.size() >= arrayParamCount
                    && Symbol::toLower(sym->P().params[0].name) == "index";
            };
            // decl/args 是"非数组口径"的原型形参串与实参串；withIndex 时在两者前面各补
            // 一枚 int16_t* 的运行时下标。调用方仍负责外层 { } 与局部变量声明。
            // ⚠ fn 必须由**每条臂**自己调 eventHandlerFn 取 (scripts/check_event_handler_names.ps1
            // E3 数调用点 >= 40) —— 名字口径收在权威一处, 收进 helper 会让哨兵以为有臂
            // 绕开权威现拼名字而假红。
            auto emitEvCall = [&](const std::string& fn, const char* suffix,
                                  size_t arrayParamCount,
                                  const std::string& decl, const std::string& args) {
                if (evIndexArm(suffix, arrayParamCount)) {
                    c_.emitLine("int16_t vb6_evindex = (int16_t)((INT_PTR)GetPropW(hwnd, L\"VB6_CtrlArrIndex\") - 1);");
                    c_.emitLine("extern void " + fn + "(int16_t*, " + decl + "); "
                                + fn + "(&vb6_evindex, " + args + "); }");
                } else {
                    c_.emitLine("extern void " + fn + "(" + decl + "); "
                                + fn + "(" + args + "); }");
                }
            };
            // GotFocus (WM_SETFOCUS)
            if (info.hasGotFocus) {
                c_.emitLine("if (msg == WM_SETFOCUS) " + evCallBlock("_GotFocus"));
            }
            // LostFocus (WM_KILLFOCUS)
            if (info.hasLostFocus) {
                if (info.hasValidate) {
                c_.emitLine("if (msg == WM_KILLFOCUS && !GetPropW(hwnd, L\"VB6_ValidateCancel\")) " + evCallBlock("_LostFocus"));
            } else {
                c_.emitLine("if (msg == WM_KILLFOCUS) " + evCallBlock("_LostFocus"));
            }
            }
            // P20-12: Validate event (WM_KILLFOCUS with CausesValidation + Cancel)
            // Validate fires BEFORE LostFocus when the gaining focus control has CausesValidation=True
            if (info.hasValidate) {
                std::string fn = eventHandlerFn(info.ctrlName, "_Validate");
                c_.emitLine("// Validate(Cancel As Boolean) - fires before LostFocus");
                c_.emitLine("if (msg == WM_KILLFOCUS) {");
                c_.indent();
                c_.emitLine("HWND vb6_gaining = (HWND)wp;");
                c_.emitLine("if (vb6_GetCausesValidation((void*)vb6_gaining)) {");
                c_.indent();
                c_.emitLine("int16_t vb6_vcancel = 0;");
                c_.emitLine("extern void " + fn + "(int16_t*);");
                c_.emitLine(fn + "(&vb6_vcancel);");
                c_.emitLine("if (vb6_vcancel) {");
                c_.indent();
                c_.emitLine("// Cancel=True: prevent focus transfer, restore focus");
                c_.emitLine("SetPropW(hwnd, L\"VB6_ValidateCancel\", (HANDLE)1);");
                c_.emitLine("PostMessage(hwnd, 0x7FFF, 0, 0); /* WM_VB6_RESTOREFOCUS */");
                c_.dedent();
                c_.emitLine("}");
                c_.dedent();
                c_.emitLine("}");
                c_.dedent();
                c_.emitLine("}");
            }

            // MouseEnter/MouseLeave via TrackMouseEvent
            if (info.hasMouseEnter || info.hasMouseLeave || info.hasMouseHover) {
                c_.emitLine("if (msg == WM_MOUSEMOVE) {");
                c_.indent();
                c_.emitLine("if (!GetPropW(hwnd, L\"VB6_MouseTracked\")) {");
                c_.indent();
                c_.emitLine("SetPropW(hwnd, L\"VB6_MouseTracked\", (HANDLE)1);");
                c_.emitLine("vb6_StartMouseTracking((void*)hwnd);");
                // 账 #610 第345刀: MouseEnter/MouseLeave 的派发与**定义侧**同源。
                //
                // 修前 (ucSlider_2022 实测):
                //   定义   static void vb6_ucSlider1_MouseEnter(int16_t* INDEX);   ← ByRef 指针
                //   派发   { extern void vb6_ucSlider1_MouseEnter(int16_t); vb6_ucSlider1_MouseEnter(3); }
                // 两处**两种形参表** ⇒ x86 stdcall 栈槽错位 (把整数 3 当指针解引用 ⇒ 段错误),
                // x64 下读的是垃圾地址 ⇒ 同样崩。
                // 根因: 此前那条注释的前提不成立 —— 「处理器由 prepareEventHandlerProc 翻成
                // ByVal 下标」只在 **UC 自定义事件**那一路成立; **标准鼠标事件**这条路
                // (MouseEnter/MouseLeave/…) 从不经过 applyEventHandlerAbi ⇒ 首形参保留
                // VB6 默认 ByRef ⇒ 定义侧就是指针。
                // 第二个错位: 实参取的是**编译期常量** info.arrayIndex (设计期下标) ⇒
                // 40 个 Label 一律答 39; 运行时真下标在 GetPropW(hwnd, "VB6_CtrlArrIndex")。
                // 修法 (与上面 evCallBlock / emitMouseMoveCall 同口径):
                //   · 下标从 GetPropW 读回再减 1;
                //   · 传值还是传址按**第一形参的真实 isByVal** 决定 ——
                //     判据收在权威 eventParamByAddress; 这里 isUserControl=false,
                //     因为问的是**过程那一路**(处理器定义, 读 isByVal, 与 makeParamCType
                //     同一答案), 不是 .ctl 里那枚事件声明 ⇒ byRef = !isByVal。
                //     ⇒ 用户显式写 ByVal Index 时定义侧是 int16_t ⇒ 传值;
                //       没写 (VB6 默认 ByRef) ⇒ 定义侧是 int16_t* ⇒ 传址。
                auto evCallBlockUcIndex = [&](const char* suffix) -> std::string {
                    Symbol* evSym = symTab_.lookup(info.ctrlName + suffix);
                    std::string fn = eventHandlerFn(info.ctrlName, suffix);
                    if (evSym && !evSym->P().params.empty() && info.arrayIndex >= 0) {
                        const bool byAddr = eventParamByAddress(
                            /*declaredByRef=*/false, evSym->P().params[0].isByVal,
                            /*isUserControl=*/false, /*arrayCarrier=*/false);
                        const std::string decl = byAddr ? "int16_t*" : "int16_t";
                        const std::string arg = byAddr ? "&vb6_evindex" : "vb6_evindex";
                        return "{ extern void " + fn + "(" + decl + "); int16_t vb6_evindex = "
                               "(int16_t)((INT_PTR)GetPropW(hwnd, L\"VB6_CtrlArrIndex\") - 1); "
                             + fn + "(" + arg + "); }";
                    }
                    // 账 §56.57（C2198 族）: **非数组**控件也可能声明带形参的
                    // MouseEnter/MouseLeave（PhotoDemon 的 picPreview/picInputArrows
                    // 一律 4 参 Button/Shift/x/y）。旧兜底无条件发零参
                    //   extern void fn(); fn();
                    // ⇒ C2198。这里按处理器**真实形参表**发声明与零值实参；
                    // 这些事件没有可传的坐标，零值是 VB6 语义（未触发鼠标状态）。
                    if (evSym && !evSym->P().params.empty()) {
                        std::string decl377, args377;
                        for (const auto& p : evSym->P().params) {
                            const std::string base377 = mapType(p.type);
                            const std::string pt = (!p.isByVal && !p.isParamArray)
                                                    ? base377 + "*" : base377;
                            if (!decl377.empty()) { decl377 += ", "; args377 += ", "; }
                            decl377 += pt;
                            if (p.isByVal || p.isParamArray) {
                                args377 += "(" + pt + "){0}";
                            } else {
                                args377 += "&(" + base377 + "){0}";
                            }
                        }
                        return "{ extern void " + fn + "(" + decl377 + "); "
                               + fn + "(" + args377 + "); }";
                    }
                    return "{ extern void " + fn + "(); " + fn + "(); }";
                };
                if (info.hasMouseEnter) {
                    c_.emitLine(evCallBlockUcIndex("_MouseEnter"));
                }
                c_.dedent();
                c_.emitLine("}");
                // 如果同时有MouseMove事件，也在这里分发
                if (info.hasMouseMove) {
                    c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
                    c_.emitLine("if (wp & MK_LBUTTON) vb6_button |= 1; if (wp & MK_RBUTTON) vb6_button |= 2; if (wp & MK_MBUTTON) vb6_button |= 4;");
                    c_.emitLine("if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                    c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lp); float vb6_y = (float)(int16_t)HIWORD(lp);");
                    emitMouseMoveCall();
                }
                c_.dedent();
                c_.emitLine("}");
                c_.emitLine("if (msg == WM_MOUSELEAVE) {");
                c_.indent();
                c_.emitLine("RemovePropW(hwnd, L\"VB6_MouseTracked\");");
                if (info.hasMouseLeave) {
                    c_.emitLine(evCallBlockUcIndex("_MouseLeave"));  // 控件数组: 下标按真实 ByVal/ByRef 递
                }
                c_.dedent();
                c_.emitLine("}");
                if (info.hasMouseHover) {
                    c_.emitLine("if (msg == WM_MOUSEHOVER) {");
                    c_.indent();
                    std::string hfn = eventHandlerFn(info.ctrlName, "_MouseHover");
                    c_.emitLine("{ extern void " + hfn + "(); " + hfn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            } else if (info.hasMouseMove) {
                // 只有MouseMove没有MouseEnter/Leave
                c_.emitLine("if (msg == WM_MOUSEMOVE) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
                c_.emitLine("if (wp & MK_LBUTTON) vb6_button |= 1; if (wp & MK_RBUTTON) vb6_button |= 2; if (wp & MK_MBUTTON) vb6_button |= 4;");
                c_.emitLine("if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lp); float vb6_y = (float)(int16_t)HIWORD(lp);");
                emitMouseMoveCall();
                c_.dedent();
                c_.emitLine("}");
            }

            // MouseDown
            if (info.hasMouseDown) {
                c_.emitLine("if (msg == WM_LBUTTONDOWN || msg == WM_RBUTTONDOWN || msg == WM_MBUTTONDOWN) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
                c_.emitLine("if (msg == WM_LBUTTONDOWN) vb6_button = 1;");
                c_.emitLine("else if (msg == WM_RBUTTONDOWN) vb6_button = 2;");
                c_.emitLine("else if (msg == WM_MBUTTONDOWN) vb6_button = 4;");
                c_.emitLine("if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lp); float vb6_y = (float)(int16_t)HIWORD(lp);");
                emitEvCall(eventHandlerFn(info.ctrlName, "_MouseDown"), "_MouseDown", 5, "int16_t*, int16_t*, float*, float*",
                           "&vb6_button, &vb6_shift, &vb6_x, &vb6_y");
                c_.dedent();
                c_.emitLine("}");
            }
            // MouseUp
            if (info.hasMouseUp) {
                c_.emitLine("if (msg == WM_LBUTTONUP || msg == WM_RBUTTONUP || msg == WM_MBUTTONUP) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_button = 0; int16_t vb6_shift = 0;");
                c_.emitLine("if (msg == WM_LBUTTONUP) vb6_button = 1;");
                c_.emitLine("else if (msg == WM_RBUTTONUP) vb6_button = 2;");
                c_.emitLine("else if (msg == WM_MBUTTONUP) vb6_button = 4;");
                c_.emitLine("if (wp & MK_SHIFT) vb6_shift |= 1; if (wp & MK_CONTROL) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                c_.emitLine("float vb6_x = (float)(int16_t)LOWORD(lp); float vb6_y = (float)(int16_t)HIWORD(lp);");
                emitEvCall(eventHandlerFn(info.ctrlName, "_MouseUp"), "_MouseUp", 5, "int16_t*, int16_t*, float*, float*",
                           "&vb6_button, &vb6_shift, &vb6_x, &vb6_y");
                c_.dedent();
                c_.emitLine("}");
            }

            // KeyPress (WM_CHAR)
            if (info.hasKeyPress) {
                c_.emitLine("if (msg == WM_CHAR) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_keyascii = (int16_t)(unsigned char)wp;");
                emitEvCall(eventHandlerFn(info.ctrlName, "_KeyPress"), "_KeyPress", 2, "int16_t*", "&vb6_keyascii");
                c_.dedent();
                c_.emitLine("}");
            }
            // KeyDown (WM_KEYDOWN)
            if (info.hasKeyDown) {
                c_.emitLine("if (msg == WM_KEYDOWN) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_keycode = (int16_t)wp; int16_t vb6_shift = 0;");
                c_.emitLine("if (GetKeyState(VK_SHIFT) & 0x8000) vb6_shift |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                emitEvCall(eventHandlerFn(info.ctrlName, "_KeyDown"), "_KeyDown", 3, "int16_t*, int16_t*", "&vb6_keycode, &vb6_shift");
                c_.dedent();
                c_.emitLine("}");
            }
            // KeyUp (WM_KEYUP)
            if (info.hasKeyUp) {
                c_.emitLine("if (msg == WM_KEYUP) {");
                c_.indent();
                c_.emitLine("{ int16_t vb6_keycode = (int16_t)wp; int16_t vb6_shift = 0;");
                c_.emitLine("if (GetKeyState(VK_SHIFT) & 0x8000) vb6_shift |= 1; if (GetKeyState(VK_CONTROL) & 0x8000) vb6_shift |= 2; if (GetKeyState(VK_MENU) & 0x8000) vb6_shift |= 4;");
                emitEvCall(eventHandlerFn(info.ctrlName, "_KeyUp"), "_KeyUp", 3, "int16_t*, int16_t*", "&vb6_keycode, &vb6_shift");
                c_.dedent();
                c_.emitLine("}");
            }
            // P1-13修复: DblClick (WM_LBUTTONDBLCLK)
            if (info.hasDblClick) {
                std::string fn = eventHandlerFn(info.ctrlName, "_DblClick");
                // C29-SL-n（账 #141）: VB6 的签名是 `Sub X_DblClick(Cancel As Integer)`，
                // 而这一条 arm 以前**写死无参** ⇒ 按标准签名写的处理器在产物里撞
                // `C2198: 用于调用的参数太多`（实测：声明是 `static void vb6_sldM6_DblClick(int16_t* Cancel)`，
                // arm 里却 `extern void vb6_sldM6_DblClick(); …`）。存量工程两种都见过
                // （本仓夹具就写着无参的 `sld6_DblClick()`），所以按**处理器自己声明的形参数**发。
                // 富贵竹 FIX-009 §7: 控件数组的 `_DblClick(Index As Integer)` 单形参是**下标**，
                // 不是 Cancel ⇒ 首参名判据把它与 UC/OCX 的 Cancel 分开，前者传运行时下标。
                const Symbol* symDc = symTab_.lookup(info.ctrlName + "_DblClick");
                if (evIndexArm("_DblClick", 1)) {
                    const bool withCancel = symDc->P().params.size() >= 2;
                    c_.emitLine("if (msg == WM_LBUTTONDBLCLK) { int16_t vb6_evindex = "
                                "(int16_t)((INT_PTR)GetPropW(hwnd, L\"VB6_CtrlArrIndex\") - 1);"
                                + (withCancel ? std::string(" int16_t vb6_dblcancel = 0;") : std::string())
                                + " extern void " + fn + "(int16_t*" + (withCancel ? ", int16_t*" : "") + "); "
                                + fn + "(&vb6_evindex" + (withCancel ? ", &vb6_dblcancel" : "") + "); }");
                } else if (symDc && !symDc->P().params.empty()) {
                    c_.emitLine("if (msg == WM_LBUTTONDBLCLK) { int16_t vb6_dblcancel = 0;"
                                " extern void " + fn + "(int16_t*); " + fn + "(&vb6_dblcancel); }");
                } else {
                    c_.emitLine("if (msg == WM_LBUTTONDBLCLK) { extern void " + fn + "(); " + fn + "(); }");
                }
            }
            // C29-SL-d: 常规 Click (WM_LBUTTONUP)。VB6 的 Click 是"按下并抬起"之后发的，
            // 抬起这一条就是它的原生落点（探针 .build/slprobe/slmeasure10.c 实测：真手势的
            // WM_LBUTTONDOWN / WM_LBUTTONUP 都会经过控件自己的子类过程 —— 子类化换的是
            // WNDPROC，那条 hwnd 的每条消息都先过我们这一段；而原生轨道条自己在
            // button-down 里就把焦点抢过去了，所以按键那两条 arm 不需要 WS_TABSTOP 也到得了）。
            // 只发给**没有原生 Click 来源**的控件（那批由 BN_CLICKED / *_SELCHANGE /
            // TCN_SELCHANGE 供，见 controlClickFromNativeNotify），否则一次点击双发。
            if (info.hasClick) {
                c_.emitLine("if (msg == WM_LBUTTONUP) " + evCallBlock("_Click"));
            }

            // P20-12: WM_VB6_RESTOREFOCUS - restore focus after Validate cancel
            if (info.hasValidate) {
                c_.emitLine("if (msg == 0x7FFF) { RemovePropW(hwnd, L\"VB6_ValidateCancel\"); SetFocus(hwnd); return 0; }");
            }

            // Fix 185: 控件级 _Paint 派发 (PictureBox)。DC 用窗口属性传给
            // vb6_ControlPrint/vb6_ControlCls —— VB6 的 Print 在 _Paint 里画的正是
            // 这次 BeginPaint 拿到的 DC。
            // 账 #185 把画的**序**也定在这里: 本层是最外层 (发码的 install 晚于 RTL 建窗时
            // 那趟自绘子类), 所以 BeginPaint/EndPaint 只有这一处; 先把同一个 DC 经
            // VB6_PaintDC 交给下面那层画表面 (BackColor + Picture), 再抬用户的 _Paint,
            // 用户笔画落在表面之上 —— 与 VB6 一致。反过来 (先抬 _Paint 再转调) 会被表面盖掉。
            // 必须 return 0: 尾巴上那句转调会把 WM_PAINT 第二次交给下面那层。
            if (info.hasPaint) {
                std::string fn = eventHandlerFn(info.ctrlName, "_Paint");
                c_.emitLine("if (msg == WM_PAINT) {");
                c_.indent();
                c_.emitLine("PAINTSTRUCT vb6_ps;");
                c_.emitLine("HDC vb6_hdc = BeginPaint(hwnd, &vb6_ps);");
                c_.emitLine("if (vb6_hdc) {");
                c_.indent();
                c_.emitLine("SetPropW(hwnd, L\"VB6_PaintDC\", (HANDLE)vb6_hdc);");
                c_.emitLine("{ WNDPROC vb6_below = (WNDPROC)vb6_GetOriginalWndProc((void*)hwnd);");
                c_.emitLine("  if (vb6_below) CallWindowProcW(vb6_below, hwnd, msg, wp, lp); }");
                c_.emitLine("{ extern void " + fn + "(); " + fn + "(); }");
                c_.emitLine("RemovePropW(hwnd, L\"VB6_PaintDC\");");
                c_.emitLine("EndPaint(hwnd, &vb6_ps);");
                c_.dedent();
                c_.emitLine("}");
                c_.emitLine("return 0;");
                c_.dedent();
                c_.emitLine("}");
            }

            // 账 #305 第394刀: Graphical OptionButton/CheckBox 自绘 —— 原生 push 钮主题恒灰,
            // 不读设计器 BackColor (症状③)。子类过程拦 WM_ERASEBKGND(吞掉, 免父/类刷闪一下)+
            // WM_PAINT(单一 RTL 出口 vb6_PaintGraphicalButton 填 BackColor + 按 BM_GETCHECK 画
            // 凸/凹仿选中态), 但**保留 BS_AUTORADIOBUTTON/BS_AUTOCHECKBOX 的原生分组与选中语义**
            // (只换绘制不换 style 类型位, 因 BS_OWNERDRAW 与 BS_AUTORADIOBUTTON 在 4 位类型域互斥)。
            // 只有带此位的控件发码, 无事件也会因 controlNeedsSubclass 里 isGraphicalButtonCtrl 被建子过程。
            if (info.isGraphical) {
                c_.emitLine("if (msg == WM_ERASEBKGND) return 1;  /* graphical button self-paints (blade 394) */");
                c_.emitLine("if (msg == WM_PAINT) { vb6_PaintGraphicalButton(hwnd); return 0; }");
            }

            // WM_DESTROY: 移除子类化 + 清理ValidateCancel属性
            c_.emitLine("if (msg == WM_DESTROY) { RemovePropW(hwnd, L\"VB6_ValidateCancel\"); vb6_RemoveControlSubclass((void*)hwnd); }");

            // Call original WndProc for unhandled messages
            c_.emitLine("WNDPROC vb6_orig = (WNDPROC)vb6_GetOriginalWndProc((void*)hwnd);");
            c_.emitLine("if (vb6_orig) return CallWindowProcW(vb6_orig, hwnd, msg, wp, lp);");
            c_.emitLine("return DefWindowProcW(hwnd, msg, wp, lp);");
            c_.dedent();
            c_.emitLine("}");
            c_.emitBlank();
        }

        // Store subclass controls for WM_CREATE installation (used later in CreateControls)
        // We'll emit the install calls in the createFn, after all controls are created
    }
