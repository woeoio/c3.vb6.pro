// cgen_form_wndproc_create.inc - emitFormFramework 函数体片段：WndProc 前半 —— WM_CREATE / 延迟 Form_Load / WM_COMMAND / WithEvents 派发
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 598~921 行，逐行未改。

    // WndProc
    // 控件数组的事件处理器带 `Index As Integer` 首形参 (ucTreeView Form1.frm:1271
    // `Private Sub Text1_Change(index As Integer)` / :1305 `VScroll1_Change(index)`):
    // 派发站必须把**元素下标**实参化, 一律 0 参调用是 C2198。
    // 本函数(emitFormFramework)的前后半片段共用这一枚文本生成器。
    auto vb6CtrlEvCallText = [&](const std::string& fn, bool isArr, int idx) -> std::string {
        if (!isArr) return "{ extern void " + fn + "(); " + fn + "(); }";
        const int i = idx >= 0 ? idx : 0;
        const std::string iv = "vb6_evidx_" + std::to_string(i);
        return "{ int16_t " + iv + " = " + std::to_string(i) + "; extern void " + fn
             + "(int16_t*); " + fn + "(&" + iv + "); }";
    };
    c_.emitLine("// === " + formName + " WndProc ===");
    c_.emitLine("LRESULT CALLBACK " + wndProc + "(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {");
    c_.indent();
    c_.emitLine("switch (msg) {");

    // Fix 143d: WM_PAINT — 无窗口 (windowless) OCX 控件不会自己收 WM_PAINT,
    // 必须由宿主在 BeginPaint/EndPaint 之间调用 IViewObject::Draw 让控件绘制.
    // 不生成这个 case 时, 第三方 OCX (如 NewTab01.ocx) 激活成功但窗体上空白.
    c_.indent();
    c_.emitLine("case WM_PAINT: {");
    c_.indent();
    c_.emitLine("PAINTSTRUCT _vb6_ps;");
    c_.emitLine("HDC _vb6_hdc = BeginPaint(hwnd, &_vb6_ps);");
    // Fix <vbeclipse> 2026-10-07: AutoRedraw=True 的窗体, GDI 合成 (Form.hdc) 全部落进
    // 记忆 DC, WM_PAINT 必须先把记忆位图刷上屏 (VB6 语义; 3DMenu 每 10ms 旋转合成一次
    // Me.hdc, 缺这步画面恒为零)。非 AutoRedraw 窗体无 ARDC, helper 直接 no-op。
    c_.emitLine("vb6_FormPaintBlitAutoRedraw((void*)hwnd, (void*)_vb6_hdc);  /* Fix <vbeclipse>: AutoRedraw 记忆 DC 上屏 */");    // 账 #305 第二百九十二刀: VB6 实测 z 序 —— TabStrip 永远在页控件 (Picture3 那一层)
    // 下面。C3 按创建顺序排, TabStrip 的宿主窗口压在 Picture3 上, 整页控件被白底盖掉
    // (ComCtlsDemo 第二页整块空白)。helper 每个窗体只沉一次。
    c_.emitLine("vb6_UC_SinkTabBackdrops((void*)hwnd);  /* TabStrip 沉底 (VB6 z 序) */");
    if (std::getenv("C3_OCX_NO_PAINT") == nullptr) {
        c_.emitLine("vb6_OcxHost_PaintAll((void*)hwnd, (void*)_vb6_hdc);  /* Fix 143d: 无窗口/窗口化 OCX 绘制 */");
    }
    // Form_Paint 事件 (若有) —— P20-43: 调用名取**符号真名**。此前写死
    // formName + "_Paint", 而用户写的是 `Form_Paint` → 定义是 vb6_Form_Paint,
    // 调用却发 vb6_<窗体名>_Paint → LNK2019 (与 Activate/DblClick 同一处缺陷)。
    {
        auto* paintSym43 = symTab_.lookup(formName + "_Paint");
        if (!paintSym43) paintSym43 = symTab_.lookup("Form_Paint");
        if (paintSym43) {
            std::string paintFn43 = cProcName(paintSym43->name, AccessLevel::Private);
            c_.emitLine("{ extern void " + paintFn43 + "(); " + paintFn43 + "(); }");
        }
    }
    c_.emitLine("EndPaint(hwnd, &_vb6_ps);");
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");
    c_.dedent();

    // 账 #305 第二百八十刀: 窗体顶层本人答字体那一问 —— 参考那台 ThunderRT6FormDC 答
    // -13/MS Sans Serif，我们这枚从前只有第二百七十八刀存下的那一格、没人答（探针实测
    // DefWindowProc 不记 WM_SETFONT）。答案走唯一那位只读主人，发码这边不自己读那一格。
    c_.indent();
    c_.emitLine("case WM_GETFONT:");
    c_.indent();
    c_.emitLine("return (LRESULT)(INT_PTR)vb6_FormAnswerGetFont((void*)hwnd);");
    c_.dedent();
    c_.dedent();

    // WM_CREATE: 创建控件
    c_.indent();
    c_.emitLine("case WM_CREATE: {");
    c_.indent();
    c_.emitLine("CREATESTRUCTA* cs = (CREATESTRUCTA*)lParam;");
    // 账 (TabWorkspace 刀): MDI 父窗必须在建控件**之前**就有 MDICLIENT —— CommandBars/
    // DockingPaneManager 在 WM_CREATE 里实例化时立刻问 IOleInPlaceSite::GetWindowContext,
    // 那时没有客户窗就把"非 MDI 框架"缓存下来, ShowTabWorkspace 永远回 NULL。
    if (isMDIForm) {
        c_.emitLine("vb6_MDI_CreateClientEarly((void*)hwnd, (void*)cs->hInstance);  /* MDICLIENT 先于控件 */");
    }
    c_.emitLine(createFn + "((void*)hwnd, (void*)cs->hInstance);");
    // 账 #257: 登记窗体时把 VB 模块名一起交进去。窗体自身的 `.Name` 以前两条读法都答
    // 空串（这一处恒传 NULL 登记），于是 Charts 排版器那句
    // `If oCtrl.Container.Name = oForm.Name` 是「空 = 空」的真空通过 —— 现在两边都是数。
    c_.emitLine("vb6_Forms_Register((void*)hwnd, \"" + formName + "\");");

    // Fix <vbeclipse> 2026-10-07: 窗体设计期 AutoRedraw=True 时, WM_CREATE 就建记忆 DC
    // (vb6_SetAutoRedraw 按当前客户区建 VB6_AutoRedrawDC), 之后 `.hdc` 合成才落进记忆
    // 位图、WM_PAINT 才会镜像上屏 (VB6 语义)。必须赶在下面 P24 的 bgpic → ARDC 那步之前。
    {
        auto arFrmIt = frmDesc.formControl.properties.find("AutoRedraw");
        if (arFrmIt != frmDesc.formControl.properties.end() && arFrmIt->second.intValue != 0) {
            c_.emitLine("vb6_SetAutoRedraw((void*)hwnd, -1);  /* design AutoRedraw */");
        }
    }

    // P24: Form.Icon from .frx - load and set window icon
    // Fix 161f: 判定用 prelude 算好的 formIconHasData_ (readPicture 非空),
    // 与数组生成同一判定, 避免"引用发了、数组没生成"的 C2065。
    if (formIconHasData_) {
        std::string varName = "vb6_frx_icon_" + cIdent(formName);
        c_.emitLine("{ void* vb6_icon = vb6_LoadIconFromMemory(" + varName + ", " + varName + "_size);");
        c_.emitLine("  if (vb6_icon) { SendMessageW(hwnd, WM_SETICON, ICON_BIG, (LPARAM)vb6_icon);");
        c_.emitLine("    SendMessageW(hwnd, WM_SETICON, ICON_SMALL, (LPARAM)vb6_icon); } }");
    }
    // P24: Form.Picture from .frx - load and store as window property (for WM_PAINT)
    if (formPicHasData_) {
        std::string varName = "vb6_frx_bgpic_" + cIdent(formName);
        c_.emitLine("{ void* vb6_bgpic = vb6_LoadPictureFromMemory(" + varName + ", " + varName + "_size);");
        c_.emitLine("  if (vb6_bgpic) SetPropW(hwnd, L\"VB6_Picture\", (HANDLE)vb6_bgpic);");
        // Fix <vbeclipse> 2026-10-07: AutoRedraw 窗体的背景 .Picture 也要进记忆 DC
        // (VB6: 窗体 .Picture 初始就画进 AR 位图, WM_PAINT 镜像后可见)。位图判定与
        // WM_ERASEBKGND 那条同口径 (GetObjectType==OBJ_BITMAP)。
        c_.emitLine("  { HDC vb6_ard = (HDC)GetPropW(hwnd, L\"VB6_AutoRedrawDC\");");
        c_.emitLine("    if (vb6_ard && vb6_bgpic && GetObjectType((HGDIOBJ)vb6_bgpic) == OBJ_BITMAP) {");
        c_.emitLine("      BITMAP vb6_bmBg; GetObjectW((HBITMAP)vb6_bgpic, sizeof(vb6_bmBg), &vb6_bmBg);");
        c_.emitLine("      HDC vb6_mcBg = CreateCompatibleDC(vb6_ard);");
        c_.emitLine("      HBITMAP vb6_obBg = (HBITMAP)SelectObject(vb6_mcBg, (HBITMAP)vb6_bgpic);");
        c_.emitLine("      BitBlt(vb6_ard, 0, 0, vb6_bmBg.bmWidth, vb6_bmBg.bmHeight, vb6_mcBg, 0, 0, SRCCOPY);");
        c_.emitLine("      SelectObject(vb6_mcBg, vb6_obBg); DeleteDC(vb6_mcBg);");
        c_.emitLine("    } }");
        c_.emitLine("}");
    }

    // P20-40: 从.frm属性初始化Form属性
    {
        auto kpIt = frmDesc.formControl.properties.find("KeyPreview");
        if (kpIt != frmDesc.formControl.properties.end() && kpIt->second.intValue != 0) {
            c_.emitLine("vb6_SetKeyPreview((void*)hwnd, -1);");
        }
        auto cbIt = frmDesc.formControl.properties.find("ControlBox");
        if (cbIt != frmDesc.formControl.properties.end() && cbIt->second.intValue == 0) {
            c_.emitLine("vb6_SetControlBox((void*)hwnd, 0);");
        }
        auto mbIt = frmDesc.formControl.properties.find("MaxButton");
        if (mbIt != frmDesc.formControl.properties.end() && mbIt->second.intValue == 0) {
            c_.emitLine("vb6_SetMaxButton((void*)hwnd, 0);");
        }
        auto mnIt = frmDesc.formControl.properties.find("MinButton");
        if (mnIt != frmDesc.formControl.properties.end() && mnIt->second.intValue == 0) {
            c_.emitLine("vb6_SetMinButton((void*)hwnd, 0);");
        }
        auto wsIt = frmDesc.formControl.properties.find("WindowState");
        /* 账 (MDI 布局刀): MDI 子窗的设计期 WindowState 只**登记**, 由 vb6_ShowForm
         * 在子窗上屏之后落地 —— 这一趟是 WM_CREATE, 子窗此刻还没归入 MDICLIENT
         * (WM_MDICREATE 尚未返回), ShowWindow(SW_SHOWMAXIMIZED) 只会把它变成 0×0
         * (夹具 tests/guisample/mdimax 实测)。非 MDI 窗体保持原有的建窗即发。 */
        if (isMDIChild) {
            if (wsIt != frmDesc.formControl.properties.end() && wsIt->second.intValue != 0)
                c_.emitLine("vb6_SetDesignWindowState((void*)hwnd, " + std::to_string((int)wsIt->second.intValue) + ");");
        } else if (wsIt != frmDesc.formControl.properties.end() && wsIt->second.intValue != 0) {
            c_.emitLine("vb6_SetWindowState((void*)hwnd, " + std::to_string((int)wsIt->second.intValue) + ");");
        }
        // 账 #197: 窗体自己那一档走同一个出口 —— `ScaleMode = 3  'Pixel` 的窗体里控件几何、
        // ScaleWidth、文字量纲全按这一档折算，以前恒答缇 (实测 czUI-main/frmDemo.frm:10)。
        emitDesignerScaleModeProp(frmDesc.formControl, "hwnd");
    }

    // Fix <c3-form-backcolor>: 窗体自身设计期 BackColor —— 此前两条创建路都不发到
    // 窗体 HWND 上 (只借 RegisterFormClassBg 做类背景刷, 但系统色被 `>= 0` 哨兵吞掉,
    // 见 cgen_form_show.inc). 把属性显式 Set 到窗体句柄, 与控件级 Fix 187 同口径:
    //   · Form.BackColor 可查 (vb6_GetControlBackColor(formHwnd) 不再恒答 BTNFACE);
    //   · 子控件未显式设色的, 经 vb6_GetControlBackColor(parent) 继承到表单真实底色;
    //   · 系统色 (&H800000xx, 高位置位→负) 原样下传, RTL 读取侧按 GetSysColor 翻译.
    {
        auto fbcIt = frmDesc.formControl.properties.find("BackColor");
        if (fbcIt != frmDesc.formControl.properties.end()
            && fbcIt->second.type == FrmValueType::Integer) {
            c_.emitLine("vb6_SetControlBackColor((void*)hwnd, "
                        + std::to_string(frmValueToVbLong(fbcIt->second.intValue))
                        + ");  /* design Form.BackColor */");
        }
    }

    // M22-fix: 在Form_Load之前先赋值vb6_hwnd_<Form>，这样Form_Load中
    // Me.Caption / Me.Text 等才能通过vb6_hwnd_引用到正确的HWND
    // CreateFormWindow还未返回，vb6_hwnd_尚未被赋值
    c_.emitLine("vb6_hwnd_" + cIdent(formName) + " = (void*)hwnd;  /* early assign for Form_Load */");

    // Fix 058: Form_Load 用 PostMessage 延迟执行, 避免在 WM_CREATE 中
    // 执行 COM 操作 (如 Controls.Add) 导致消息死锁
    // 调用VB6 Form_Load事件 (仅当存在时调用)
    std::string formLoadFn = cProcName(std::string(formEvtBase334) + "_Load", AccessLevel::Private);
    auto* formLoadSym = symTab_.lookup(std::string(formEvtBase334) + "_Load");
    if (formLoadSym) {
        c_.emitLine("PostMessageW(hwnd, 0x7FF0, 0, 0);  /* defer Form_Load */");
    }
    // P24-Timer: 在WM_CREATE中注册Timer (此时hwnd可用)
    for (const auto& ctrl : frmDesc.formControl.children) {
        if (ctrl.controlType == FrmControlType::Timer) {
            int interval = 1000;
            auto pIt = c3FindProp(ctrl.properties, "Interval");
            if (pIt != ctrl.properties.end()) interval = (int)pIt->second.intValue;
            int enabled = 1;
            pIt = c3FindProp(ctrl.properties, "Enabled");
            if (pIt != ctrl.properties.end()) enabled = (int)pIt->second.intValue;
            std::string timerFn = eventHandlerFn(ctrl.controlName, "_Timer");
            // C29-T: 改之前"设计期 Enabled=0 就整段不发"，于是运行期 `Timer1.Enabled = True`
            // 永远起不来（实测 tick 数 0）。现在只要有事件处理器就**照挂**，把设计期那个
            // Enabled 当参数交给 RTL 决定起不起；key 传 Timer 控件自己的不可见句柄，
            // 运行期的 Enabled/Interval 才找得回这一格。没处理器就没得派发，跳过（否则链接期
            // 会引用一个不存在的 vb6_<名>_Timer）。
            if (symTab_.lookup(ctrl.controlName + "_Timer")) {
                c_.emitLine("{ extern void " + timerFn + "(); vb6_TimerAttach((void*)hwnd, vb6_hwnd_"
                            + cIdent(ctrl.controlName) + ", " + std::to_string(interval) + ", (void*)"
                            + timerFn + ", " + (enabled ? "-1" : "0") + "); }");
            }
        }
    }
    // 账 #157: VB6 显示窗体时把焦点交给 TabIndex 最小那枚。目标在发码期算好（运行期排不出序 ——
    // 设计期的 TabIndex 从没下发到窗口），存到窗体句柄上，由 vb6_ShowForm 在激活之后应用一次。
    // 放在 Timer 那一趟之后：此时每枚控件的句柄全局已经赋完了。
    emitFormInitialFocus(frmDesc.formControl);
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // M12-FIX: Form.Picture background via WM_ERASEBKGND (single display at 0,0)
    // 刀B #111: 画法收敛到 RTL vb6_FormEraseBackground —— 旧内联只认裸 HBITMAP,
    // OleLoadPicture 的 IPicture (JPEG/GIF/EMF) GetObjectType 不中 → break 平涂;
    // 且平涂色硬编码 COLOR_BTNFACE 而非 BackColor。VB6 语义 = BackColor 铺满 +
    // Picture 原尺寸锚定 0,0 (不拉伸, 控件之下)。
    {
        // 无条件发 WM_ERASEBKGND：设计期 Picture 只占一半场景，运行期
        // `Me.Picture = LoadPicture(...)`（企业人事管理系统 MDIForm_Load 设 bg.jpg）
        // 同样要靠 RTL 按当前 BackColor + Picture 擦背景；以前只有设计期带 .frx
        // 图片的窗体才有这条，MDI 主窗因而永远画不出背景图。
        bool hasDesignPic = (frmDesc.formControl.properties.find("Picture") !=
                             frmDesc.formControl.properties.end());
        (void)hasDesignPic;
            c_.emitLine("case WM_ERASEBKGND: {");
            c_.indent();
            // Fix <vbeclipse> 2026-10-07: AutoRedraw 窗体不改页面 — 记忆 DC 是唯一真相,
            // 擦除填充会在下一次镜像前把合成内容盖白 (3DMenu 50ms 刷 Refresh 即此)。
            // VB6: AutoRedraw 窗体不做背景擦除; 必须 return 1, break 会再被类刷擦一遍。
            c_.emitLine("if (GetPropW(hwnd, L\"VB6_AutoRedrawDC\")) return 1;");
            c_.emitLine("return vb6_FormEraseBackground(hwnd, (void*)(HDC)(WPARAM)wParam);");
            c_.dedent();
            c_.emitLine("}");
    }

    // Fix 187: STATIC 类子控件 (picBackColor 等色块/Label) 通过 WM_CTLCOLORSTATIC
    // 向父窗要底色/前景刷 — 此前主窗体 WndProc 不处理, vb6_SetControlBackColor
    // 写的 VB6_BackColor 属性无人消费 → 颜色对话框 OK 后色块不变色
    // (Test.exe "颜色没有写入到颜色对话左边的控件里")。RTL 统一入口
    // vb6_ApplyCtlColorStatic 仅在子控件显式 Set 过 VB6_BackColor 时接管,
    // 其余情形 break 到 DefWindowProcW 维持原生外观。
    //
    // Fix <c3-menu3d-labelbg>: 进这道门还要多一条 —— `VB6_BackStyle0`
    // (Label.BackStyle=0 Transparent, 见 emitDesignerStyleProps)。这种 Label **必然
    // 没有** BackColor (VB6 里 BackStyle=0 时 BackColor 不参与绘制, 设计期也就不写),
    // 所以只按 VB6_BackColorSet 放行的话它永远进不来, 一路 break 到 DefWindowProcW,
    // STATIC 的类背景刷 (COLOR_WINDOW = 纯白) 把整块控件矩形刷一遍 —— 3DMenu 的
    // Label3 (241x33, 无 Caption) 就在窗体左下角留下一块白方块。
    c_.emitLine("case WM_CTLCOLORSTATIC: {");
    c_.indent();
    c_.emitLine("HWND vb6_clrchld = (HWND)lParam;");
    // Fix 187b: 放行判据移到 RTL (vb6_ApplyCtlColorStatic)。CheckBox/OptionButton
    // 要底色时走的是 **WM_CTLCOLORSTATIC**(不是 CTLCOLORBTN) 且默认 BackColor =
    // &H8000000F& 按钮面 240 —— 生成侧看不到"默认值"这件事, 只按哨兵放行会把
    // 它们全部漏掉 (ucTreeView 顶排 CheckBox 白块 255 vs 参考 240)。
    c_.emitLine("if (vb6_clrchld) {");
    c_.indent();
    c_.emitLine("LRESULT vb6_br187 = vb6_ApplyCtlColorStatic((HDC)wParam, vb6_clrchld);");
    c_.emitLine("if (vb6_br187) return vb6_br187;");
    c_.dedent();
    c_.emitLine("}");
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // Fix 162f-extlist: WM_CTLCOLORBTN —— Button 类子控件 (CheckBox/OptionButton/
    // Frame) 经这条消息向**父窗**要绘制刷子。
    //   CheckBox/OptionButton → 透明 (VB6: 文字直接坐在父窗灰底上, 不遮相邻框线);
    //   Frame(BS_GROUPBOX)    → **父窗底色的实心刷** —— 经典 groupbox 标题先
    //     FillRect 再 DrawText, 空刷会让标题后露一条**白块** (Fix 162f 实测)。
    // 统一走 RTL vb6_CtlColorBtnBrush (按子控件样式分流 + 实心刷按控件缓存)。
    c_.emitLine("case WM_CTLCOLORBTN:");
    c_.indent();
    c_.emitLine("return vb6_CtlColorBtnBrush((HWND)lParam, hwnd);  /* Fix 162f: 按钮类背景刷 */");
    c_.dedent();

    // Fix 058: 处理延迟的 Form_Load (WM_USER+0x100 = 0x7FF0)
    if (formLoadSym) {
        c_.emitLine("case 0x7FF0: {");
        c_.indent();
        // P20-43: Form_Initialize —— VB6 语义是"窗体实例创建时触发一次, 早于 Load"。
        // 我们的 Load 是 PostMessage 延迟的, 所以挂在同一条 0x7FF0 里、Load 之前,
        // 用 static 标志保证整个进程只走一次 (0x7FF0 理论上只会到一次, 保险起见)。
        {
            auto* initSym43 = symTab_.lookup(formName + "_Initialize");
            if (!initSym43) initSym43 = symTab_.lookup(std::string(formEvtBase334) + "_Initialize");
            if (initSym43) {
                std::string initFn = cProcName(initSym43->name, AccessLevel::Private);
                c_.emitLine("static int vb6_formInited_" + cIdent(formName) + " = 0;");
                c_.emitLine("if (!vb6_formInited_" + cIdent(formName) + ") {");
                c_.indent();
                c_.emitLine("vb6_formInited_" + cIdent(formName) + " = 1;");
                c_.emitLine("{ extern void " + initFn + "(); " + initFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        }
        c_.emitLine("{ /* Form_Load (deferred from WM_CREATE) */ extern void " + formLoadFn + "(); " + formLoadFn + "(); }");
        // Fix 112: Load 完成后再触发首次 Form_Resize (与 VB6 的 Load→Resize 顺序一致)
        c_.emitLine("vb6_formLoaded_" + cIdent(formName) + " = 1;");
        {
            std::string resizeFnLoad = cProcName(std::string(formEvtBase334) + "_Resize", AccessLevel::Private);
            // 守卫只认**本模块自有**的处理器 (与 show/dispatch 两处同批) ——
            // 裸名 lookup 命中跨模块注入的别家 Form_Resize ⇒ LNK2019。
            auto hasOwnResizeCr = [&](const char* nm) -> bool {
                Symbol* sCr = symTab_.lookupModule(nm);
                return sCr && !sCr->isExternal;
            };
            if (hasOwnResizeCr((formName + "_Resize").c_str()) || hasOwnResizeCr("Form_Resize")
                || hasOwnResizeCr((std::string(formEvtBase334) + "_Resize").c_str())) {
                c_.emitLine("{ extern void " + resizeFnLoad + "(); " + resizeFnLoad + "(); }");
            }
        }
        c_.emitLine("break;");
        c_.dedent();
        c_.emitLine("}");
    }
    // ⚠ **不要**在这里给"没有 Form_Load 的窗体"补置 vb6_formLoaded_ = 1。
    //   (rev28 曾这么试过, 探针实测**该代码从未执行** —— 停靠视图这类窗体由
    //    vb6_CreateFormWindowB 走自己的路径建出来, 压根不进这条 WndProc 的
    //    WM_CREATE 分支, WM_CREATE 探针零条输出即是铁证。)
    //   真正的修法在 cgen_form_wndproc_dispatch.inc 的 WM_SIZE 转发上:
    //   "等 Form_Load 完成"这个门**只对真的有 Form_Load 的窗体**存在。
    //   没有 Form_Load 的窗体, Form_Resize 由每次 WM_SIZE 直接驱动 (VB6 语义)。

    // 账 #305 第68刀 (b873/b874): VB6 顶层菜单 Click 在弹出菜单展开前触发。
    // Windows 的对应消息是 WM_INITMENUPOPUP（wParam=即将展开的 HMENU）；转发给
    // 建菜单时登记的回调，CompositionNodes 据此刻重建"打开"的 .node 文件列表。
    c_.emitLine("case WM_INITMENUPOPUP: {");
    c_.indent();
    c_.emitLine("vb6_MenuDispatchInit((void*)hwnd, (void*)wParam);");
    c_.emitLine("break;");
    c_.dedent();
    c_.emitLine("}");

    // WM_COMMAND: 按钮点击等 (P7.6: 支持控件数组Index参数)
    c_.emitLine("case WM_COMMAND: {");
    c_.indent();
    c_.emitLine("if (vb6_formLoading_" + cIdent(formName) + ") break;  /* block events during form init */");
    c_.emitLine("int id = LOWORD(wParam);");
    c_.emitLine("int code = HIWORD(wParam);");

    // 为每个CommandButton/CheckBox/OptionButton生成WM_COMMAND处理
    // Fix 142: 抽为 lambda, 顶层控件(ID 100+)与容器内子控件(ID 200+)共用同一派发逻辑
    auto emitCommandDispatch142 = [&](const FrmControl& ctrl, int cid) {
        ctrlId = cid;
        std::string ctrlNameLower = ctrl.controlName;
        std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
        bool isArrayCtrl = knownControlArrays_.count(ctrlNameLower) > 0;

        if (ctrl.controlType == FrmControlType::CommandButton ||
            ctrl.controlType == FrmControlType::CheckBox ||
            ctrl.controlType == FrmControlType::OptionButton) {
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string clickFn = eventHandlerFn(ctrl.controlName, "_Click");
                // 账 #158：**只认 BN_CLICKED=0** —— 按钮族现在挂了 `BS_NOTIFY`，同一个 id 还会
                // 携着 `code=6/7`（焦点变化）进来，不过滤就把一次焦点移动算成一次点击。
                // 账 #171（C29-FS-h）：**单选钮这一型光按 code 筛不掉** —— 实测焦点进入组内另一枚时，
                // 它替父窗发的就是 `BN_CLICKED`（号 0），而那一刻它自己并没被勾上（两头证人：`Value`
                // 与 OS 的 `BM_GETCHECK` 都答「没勾」）。VB6 的 `Click` 只在用户真选了这枚时发生
                // ⇒ 只在 OptionButton 的 arm 上多问一句来路勾没勾；口径写在 RTL 的
                // `vb6_RadioClickCounts`（唯一一处），别的型一律放行、条件也不多发（爆炸半径只管单选钮）。
                std::string guard171 = (ctrl.controlType == FrmControlType::OptionButton)
                    ? " && vb6_RadioClickCounts((void*)lParam)" : std::string();
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 0" + guard171 + ") {");
                c_.indent();
                if (isArrayCtrl) {
                    // 控件数组: 事件处理带Index参数
                    std::string idxVar = "vb6_idx_" + std::to_string(ctrl.index >= 0 ? ctrl.index : 0);
                    c_.emitLine("{ int16_t " + idxVar + " = " + std::to_string(ctrl.index >= 0 ? ctrl.index : 0) + "; extern void " + clickFn + "(int16_t*); " + clickFn + "(&" + idxVar + "); }");
                } else {
                    c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                }
                c_.dedent();
                c_.emitLine("}");
            }
        }
        else if (ctrl.controlType == FrmControlType::TextBox ||
                 ctrl.controlType == FrmControlType::MaskEdBox) {
            // P14.4.1: EN_CHANGE (code=0x0300=768) -> _Change() (仅当处理器存在时)
            // C30-3: MaskEdBox 也是 EDIT 类窗口，EN_CHANGE 同样进这条（证人：夹具 MK14-chg）。
            if (symTab_.lookup(ctrl.controlName + "_Change")) {
                std::string changeFn = eventHandlerFn(ctrl.controlName, "_Change");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 768) {");
                c_.indent();
                c_.emitLine(vb6CtrlEvCallText(changeFn, isArrayCtrl, ctrl.index));
                c_.dedent();
                c_.emitLine("}");
            }
        }
        else if (ctrl.controlType == FrmControlType::RichTextBox) {
            // C29-RT-d: RichTextBox 的 Change **不在 768 这一格** —— 上面那条是 EDIT 控件的
            // EN_CHANGE，Msftedit 一次都不发它（探针六份读数里 768 出现 0 次）。它发的是
            // EN_UPDATE(0x0400=1024)，而且**不受事件掩码管**（掩码全 0 也照发），所以这条
            // 不需要 vb6_RTB_Init 那步配合（对照：同一条 Init 里的 ENM_SELCHANGE 少一句就哑）。
            // 读数 .build\rtdprobe5_c*_s*.txt；程序化写 Text 也算"变了"，与 VB6 一致。
            // ⚠ 但**时机**与 VB6 不同：这一条要等重绘才落地 —— `Text = x` 之后得过一次消息循环
            //   才收得到（夹具里那句 DoEvents 因此是判据的一部分，不 DoEvents 计数还是旧的）。
            if (symTab_.lookup(ctrl.controlName + "_Change")) {
                std::string rtbChgFn = eventHandlerFn(ctrl.controlName, "_Change");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1024) {");
                c_.indent();
                c_.emitLine("{ extern void " + rtbChgFn + "(); " + rtbChgFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            // C29-RT-d: SelChange 的**第二条通道**（与下面 WM_NOTIFY 那一条同一个事件）。
            // 同一份产物、同一个夹具连跑三次：选区通知 1 次走 WM_NOTIFY/1794、2 次走
            // WM_COMMAND/1815（0x0717，SDK 头里没有这枚码）；裸码读数 .build\rtdmin_out\tr_*.txt。
            // 两条 arm 都接上，事件才谈得上"会来"；一条事件双发会让计数变 2 当场翻红，所以
            // 双发不可能被这两条 arm 一起放过。判据用 vb6_RTB_SimNotify 各钉一条。
            if (auto* rtbSelSym258 = symTab_.lookup(ctrl.controlName + "_SelChange")) {
                std::string rtbSelFn = eventHandlerFn(ctrl.controlName, "_SelChange");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1815) {");
                c_.indent();
                // Fix 258: 实参个数按**处理器自己的形参表**交。
                // 事件声明 (RichTextBox.ctl:332) 是三个 ByVal
                //   (ByVal SelType As Integer, ByVal SelStart As Long, ByVal SelEnd As Long),
                // 而 VB6 允许处理器**一个形参都不写** (夹具 tests/ctrlrichtextbox/RtfForm.frm:560
                // 的 `Private Sub rt3_SelChange()` 就是这一形, 且它一直是既有针的形状)。
                // 所以这里不能照事件写死 3 个 —— 以前一律 0 个, 于是 ComCtlsDemo 那枚
                // 真正声明了 3 个形参的处理器就吃 C2198 ×2 (RichTextBoxForm.c 88/97)。
                // 零参那一形逐字发回原形状 (夹具的 EMITC-SHAPE 针原样成立)。
                // 选区从 RTL 取 (vb6_RTB_GetSelStart/GetSelLength, 与 .SelStart 属性同源);
                // SelType 交 0 (原生 EN_SELCHANGE 的 seltyp 在 C 侧没有出口, VB6 常规取值即 0)。
                const size_t nSel258 = rtbSelSym258->P().params.size();
                const std::string rtbHwnd258 = isArrayCtrl
                    ? ("vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", 0)")
                    : ("vb6_hwnd_" + cIdent(ctrl.controlName));
                if (nSel258 == 0) {
                    c_.emitLine("{ extern void " + rtbSelFn + "(); " + rtbSelFn + "(); }");
                } else {
                    std::string selArgs258 = "(int16_t)0";
                    std::string selPre258;
                    if (nSel258 >= 2) {
                        selPre258 = "int32_t vb6_rtbSelS258 = vb6_RTB_GetSelStart((void*)"
                                     + rtbHwnd258 + "); ";
                        selArgs258 += ", vb6_rtbSelS258";
                    }
                    if (nSel258 >= 3) {
                        selArgs258 += ", (int32_t)(vb6_rtbSelS258 + vb6_RTB_GetSelLength((void*)"
                                      + rtbHwnd258 + "))";
                    }
                    c_.emitLine("{ extern void " + rtbSelFn + "(); " + selPre258
                                + rtbSelFn + "(" + selArgs258 + "); }");
                }
                c_.dedent();
                c_.emitLine("}");
            }
        } else if (ctrl.controlType == FrmControlType::ListBox) {
            // P14.4.1: LBN_SELCHANGE (code=1) -> _Click() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string clickFn = eventHandlerFn(ctrl.controlName, "_Click");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            // LBN_DBLCLK (code=2) -> _DblClick() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_DblClick")) {
                std::string dblClickFn = eventHandlerFn(ctrl.controlName, "_DblClick");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 2) {");
                c_.indent();
                c_.emitLine("{ extern void " + dblClickFn + "(); " + dblClickFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        } else if (ctrl.controlType == FrmControlType::DriveListBox) {
            // C29-1b: 换盘 = CBN_SELCHANGE(1) → Drive1_Change；VB6 同一条通知也发 Click，
            // 所以两个处理器各自挂一次（有哪个就发哪个，缺一不报错）。
            if (symTab_.lookup(ctrl.controlName + "_Change")) {
                std::string drvChgFn = eventHandlerFn(ctrl.controlName, "_Change");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + drvChgFn + "(); " + drvChgFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string drvClkFn = eventHandlerFn(ctrl.controlName, "_Click");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + drvClkFn + "(); " + drvClkFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        } else if (ctrl.controlType == FrmControlType::DirListBox) {
            // C29-1b: 双击列表项 = 下钻一层。VB6 的 Dir1_Change 是"Path 真的变了"才发,
            // 所以先让 RTL 试下钻、返回 1 才调处理器 —— 双击卷标行/空项不惊动事件。
            if (symTab_.lookup(ctrl.controlName + "_Change")) {
                std::string dirChgFn = eventHandlerFn(ctrl.controlName, "_Change");
                std::string dirHwnd = ctrlHwndExprForInit(ctrl);
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 2) {");
                c_.indent();
                c_.emitLine("if (vb6_DirListBoxDescendSelected((void*)" + dirHwnd + ")) {");
                c_.indent();
                c_.emitLine("{ extern void " + dirChgFn + "(); " + dirChgFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
                c_.dedent();
                c_.emitLine("}");
            }
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string dirClkFn = eventHandlerFn(ctrl.controlName, "_Click");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + dirClkFn + "(); " + dirClkFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        } else if (ctrl.controlType == FrmControlType::FileListBox) {
            // C29-1b: 选中文件 = LBN_SELCHANGE(1) → Click；双击 = LBN_DBLCLK(2) → DblClick
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string fileClkFn = eventHandlerFn(ctrl.controlName, "_Click");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + fileClkFn + "(); " + fileClkFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            if (symTab_.lookup(ctrl.controlName + "_DblClick")) {
                std::string fileDblFn = eventHandlerFn(ctrl.controlName, "_DblClick");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 2) {");
                c_.indent();
                c_.emitLine("{ extern void " + fileDblFn + "(); " + fileDblFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        } else if (ctrl.controlType == FrmControlType::ImageCombo) {
            // ImageCombo 事件由内嵌 combo 的 WM_COMMAND 经 RTL 容器转发上来 (LOWORD=控件 ID):
            //   CBN_SELCHANGE(1) -> Click + Change (VB6 选中项变化两者都发)
            //   CBN_EDITCHANGE(5) -> Change
            //   CBN_DROPDOWN(7) -> Dropdown
            {
                std::string clickFn = eventHandlerFn(ctrl.controlName, "_Click");
                if (!clickFn.empty()) {
                    c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
                std::string changeFn = eventHandlerFn(ctrl.controlName, "_Change");
                if (!changeFn.empty()) {
                    c_.emitLine("if (id == " + std::to_string(ctrlId) + " && (code == 1 || code == 5)) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + changeFn + "(); " + changeFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
                std::string dropFn = eventHandlerFn(ctrl.controlName, "_Dropdown");
                if (!dropFn.empty()) {
                    c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 7) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + dropFn + "(); " + dropFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
        } else if (ctrl.controlType == FrmControlType::ComboBox) {
            // P14.4.1: CBN_SELCHANGE (code=1) -> _Click() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_Click")) {
                std::string clickFn = eventHandlerFn(ctrl.controlName, "_Click");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 1) {");
                c_.indent();
                c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            // CBN_EDITCHANGE (code=5) -> _Change() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_Change")) {
                std::string changeFn = eventHandlerFn(ctrl.controlName, "_Change");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 5) {");
                c_.indent();
                c_.emitLine("{ extern void " + changeFn + "(); " + changeFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            // CBN_DROPDOWN (code=7) -> _DropDown() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_DropDown")) {
                std::string dropDownFn = eventHandlerFn(ctrl.controlName, "_DropDown");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 7) {");
                c_.indent();
                c_.emitLine("{ extern void " + dropDownFn + "(); " + dropDownFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
            // CBN_CLOSEUP (code=8) -> _CloseUp() (仅当处理器存在时)
            if (symTab_.lookup(ctrl.controlName + "_CloseUp")) {
                std::string closeUpFn = eventHandlerFn(ctrl.controlName, "_CloseUp");
                c_.emitLine("if (id == " + std::to_string(ctrlId) + " && code == 8) {");
                c_.indent();
                c_.emitLine("{ extern void " + closeUpFn + "(); " + closeUpFn + "(); }");
                c_.dedent();
                c_.emitLine("}");
            }
        }
    };

    ctrlId = 100;
    for (const auto& ctrl : frmDesc.formControl.children) {
        emitCommandDispatch142(ctrl, ctrlId);
        ctrlId++;
    }
    // Fix 142: 容器(Frame/PictureBox)内子控件 — ID 从 200 起, DFS 顺序与
    // cgen_form_frame_menu.inc 的创建循环完全一致 (跳过 Menu 与无 Win32 类控件).
    //
    // 账 #305 第三百六刀 (第二格): 这一趟的「谁算容器 / 谁占一个号」必须与创建那一趟
    // **逐格对齐**, 否则 id 会错位、UC 容器里的按钮干脆没有派发。实测 ComCtlsDemo
    // MainForm 的 CoolBar1 是**工程内 UserControl 容器**, 里面的原生按钮 Command4
    // ("Pager Demo") 由创建侧照常给了 id=201, 而这里原来只认 Frame/PictureBox/SSTab
    // ⇒ 既不进 CoolBar1, 也不给 UC 子控件占号 ⇒ Command4_Click 定义了却无人调用,
    // 点下去什么也不发生 (参考那台弹 "Pager Demo")。
    // 口径与创建侧同源 (账 #167 那条): 容器 = controlIsContainerType || findUserControlSpec;
    // 占号 = UC 子控件也占 (创建侧同样 childCtrlId++)。
    {
        auto isContainerLike306 = [&](const FrmControl& c) {
            return controlIsContainerType(c) || findUserControlSpec(c.controlTypeName) != nullptr;
        };
        int childCmdId142 = 200;
        auto walkCmdChildren142 = [&](auto&& self, const FrmControl& container) -> void {
            for (const auto& child : container.children) {
                if (child.controlType == FrmControlType::Menu) continue;
                // 工程内 UserControl 子控件: 创建侧占号, 事件走 UC 自己那条 sink。
                if (findUserControlSpec(child.controlTypeName)) {
                    childCmdId142++;
                    if (!child.children.empty()) self(self, child);
                    continue;
                }
                const char* childClass142 = FrmParser::controlTypeToWin32Class(child.controlType);
                if (!childClass142) continue;
                emitCommandDispatch142(child, childCmdId142);
                childCmdId142++;
                if (!child.children.empty() && isContainerLike306(child)) {   // 账 #167: 原来少认 SSTab
                    self(self, child);
                }
            }
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (!ctrl.children.empty() && isContainerLike306(ctrl)) {   // 账 #167/#305-306: 含 UC 容器
                walkCmdChildren142(walkCmdChildren142, ctrl);
            }
        }
    }

    // C29-5c: Toolbar 的 ButtonClick —— 原生工具栏报按钮点击**不走 WM_NOTIFY**，而是按
    // 标准做法给父窗发 WM_COMMAND: LOWORD(wParam)=按钮的 idCommand (5a 写的是"槽号+1")、
    // HIWORD=0、lParam=工具栏自己的 HWND。所以按 lParam 认来源、按 id 取按钮，两条都来自
    // 同一个 idCommand ⇒ 派发与表错位会当场翻红:
    //   Sub Toolbar1_ButtonClick(ByVal Button As Button)
    // (_ButtonMenuClick 才走 WM_NOTIFY 的 TBN_DROPDOWN，见 cgen_form_wndproc_dispatch.inc。)
    for (const auto& ctrl : frmDesc.formControl.children) {
        if (ctrl.controlType != FrmControlType::Toolbar) continue;
        if (!symTab_.lookup(ctrl.controlName + "_ButtonClick")) continue;
        std::string tbFn5c = eventHandlerFn(ctrl.controlName, "_ButtonClick");
        std::string tbSrc5c = ctrlHwndExprForInit(ctrl);
        c_.emitLine("{");
        c_.indent();
        c_.emitLine("HWND vb6_tbSrc5c = (HWND)" + tbSrc5c + ";");
        c_.emitLine("if (code == 0 && (HWND)lParam == vb6_tbSrc5c) {");
        c_.indent();
        c_.emitLine("void* vb6_tbBtn5c = vb6_Toolbar_ButtonAt((void*)vb6_tbSrc5c, id);");
        c_.emitLine("if (vb6_tbBtn5c) { extern void " + tbFn5c + "(void*); " + tbFn5c + "(vb6_tbBtn5c); }");
        c_.dedent();
        c_.emitLine("}");
        c_.dedent();
        c_.emitLine("}");
    }

    // P16: WithEvents控件事件分发 (按HWND匹配, 在标准命名handler之后)
    // 对于每个WithEvents控件变量, 检查其HWND是否匹配lParam, 是则调用对应handler
    if (!knownWithEventsCtrlVars_.empty()) {
        c_.emitLine("if ((HWND)lParam != NULL) {");
        c_.indent();
        c_.emitLine("HWND hCtrlWE = (HWND)lParam;");
        for (const auto& we : knownWithEventsCtrlVars_) {
            std::string varLower = we.first;
            FrmControlType ctrlType = we.second;
            std::string varName = knownWithEventsCtrlOrigNames_.count(varLower) ? knownWithEventsCtrlOrigNames_[varLower] : cIdent(varLower);  // 用原始大小写变量名
            // 根据控件类型生成不同的事件分发
            if (ctrlType == FrmControlType::CommandButton ||
                ctrlType == FrmControlType::CheckBox ||
                ctrlType == FrmControlType::OptionButton) {
                // BN_CLICKED (code=0) → _Click()
                auto* clickSym = symTab_.lookup(varLower + "_click");
                if (clickSym) {
                    std::string clickFn = cProcName(clickSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 0 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            } else if (ctrlType == FrmControlType::TextBox ||
                       ctrlType == FrmControlType::MaskEdBox) {
                // EN_CHANGE (code=768) → _Change()（C30-3: MaskEdBox 同属 EDIT 类；
                // 容器内那一趟的证人同样是夹具 MK14-chg）
                auto* changeSym = symTab_.lookup(varLower + "_change");
                if (changeSym) {
                    std::string changeFn = cProcName(changeSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 768 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + changeFn + "(); " + changeFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            } else if (ctrlType == FrmControlType::ListBox) {
                // LBN_SELCHANGE (code=1) → _Click()
                auto* clickSym = symTab_.lookup(varLower + "_click");
                if (clickSym) {
                    std::string clickFn = cProcName(clickSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 1 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
                // LBN_DBLCLK (code=2) → _DblClick()
                auto* dblClickSym = symTab_.lookup(varLower + "_dblclick");
                if (dblClickSym) {
                    std::string dblClickFn = cProcName(dblClickSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 2 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + dblClickFn + "(); " + dblClickFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            } else if (ctrlType == FrmControlType::ImageCombo) {
                // 与 ComboBox 同型: 选择/编辑/下拉通知都已由 RTL 容器按控件 ID 转发上来。
                {
                    auto* clickSym = symTab_.lookup(varLower + "_click");
                    if (clickSym) {
                        std::string clickFn = cProcName(clickSym->name, AccessLevel::Private);
                        c_.emitLine("if (code == 1 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                        c_.indent();
                        c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                        c_.dedent();
                        c_.emitLine("}");
                    }
                    auto* changeSym = symTab_.lookup(varLower + "_change");
                    if (changeSym) {
                        std::string changeFn = cProcName(changeSym->name, AccessLevel::Private);
                        c_.emitLine("if ((code == 1 || code == 5) && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                        c_.indent();
                        c_.emitLine("{ extern void " + changeFn + "(); " + changeFn + "(); }");
                        c_.dedent();
                        c_.emitLine("}");
                    }
                    auto* dropSym = symTab_.lookup(varLower + "_dropdown");
                    if (dropSym) {
                        std::string dropFn = cProcName(dropSym->name, AccessLevel::Private);
                        c_.emitLine("if (code == 7 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                        c_.indent();
                        c_.emitLine("{ extern void " + dropFn + "(); " + dropFn + "(); }");
                        c_.dedent();
                        c_.emitLine("}");
                    }
                }
            } else if (ctrlType == FrmControlType::ComboBox) {
                // CBN_SELCHANGE (code=1) → _Click()
                auto* clickSym = symTab_.lookup(varLower + "_click");
                if (clickSym) {
                    std::string clickFn = cProcName(clickSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 1 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
                // CBN_EDITCHANGE (code=5) → _Change()
                auto* changeSym = symTab_.lookup(varLower + "_change");
                if (changeSym) {
                    std::string changeFn = cProcName(changeSym->name, AccessLevel::Private);
                    c_.emitLine("if (code == 5 && " + varName + " != NULL && " + varName + " == hCtrlWE) {");
                    c_.indent();
                    c_.emitLine("{ extern void " + changeFn + "(); " + changeFn + "(); }");
                    c_.dedent();
                    c_.emitLine("}");
                }
            }
            // P24-Timer: WM_TIMER由WndProc分发 (不再由消息循环拦截)
            // HScrollBar/VScrollBar: 在WM_HSCROLL/WM_VSCROLL中处理(下方)
        }
        c_.dedent();
        c_.emitLine("}");  /* close if ((HWND)lParam != NULL) */
    }
    // P7.8: 菜单项点击事件派发 (Menu控件ID从1000开始)
    {
        int menuId = 1000;
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::Menu) {
                emitMenuClickDispatch(ctrl, menuId);
            }
        }
    }
    // 账 #305 第68刀 (b874): 菜单控件数组运行期 Load 出来的动态元素使用 RTL 分配的
    // 0x8000+ 真实命令 ID（避免与后续静态菜单项撞号），按 logical base 反查 index
    // 再路由到同一个 `<数组>_Click(Index)` 处理器（如 itemOpen_Click 加载 .node）。
    {
        std::unordered_set<std::string> seenDynMenuArrays;
        std::function<void(const FrmControl&)> emitDynMenuDispatch =
            [&](const FrmControl& mc) {
            std::string mLower = Symbol::toLower(mc.controlName);
            if (mc.index >= 0 && knownControlArrays_.count(mLower)
                    && seenDynMenuArrays.insert(mLower).second) {
                Symbol* clickSym = symTab_.lookupModule(mc.controlName + "_Click");
                if (clickSym && (clickSym->kind == SymbolKind::Sub
                        || clickSym->kind == SymbolKind::Function)) {
                    int baseId = -1;
                    auto itLogB = knownMenuArrayLogicalBaseIds_.find(mLower);
                    if (itLogB != knownMenuArrayLogicalBaseIds_.end()) baseId = itLogB->second;
                    else {
                        auto itBase = knownMenuArrayBaseIds_.find(mLower);
                        if (itBase != knownMenuArrayBaseIds_.end()) baseId = itBase->second;
                        else {
                            auto itId = knownMenuIds_.find(mLower);
                            if (itId != knownMenuIds_.end()) baseId = itId->second;
                        }
                    }
                    if (baseId >= 0) {
                        std::string clickFn = eventHandlerFn(mc.controlName, "_Click");
                        c_.emitLine("{");
                        c_.indent();
                        c_.emitLine("int vb6_dyn_menu_idx = vb6_MenuDynamicIndex((void*)GetMenu((HWND)hwnd), "
                                  + std::to_string(baseId) + ", id);");
                        c_.emitLine("if (vb6_dyn_menu_idx >= 0) {");
                        c_.indent();
                        if (!clickSym->P().params.empty()) {
                            const ParameterInfo& p0 = clickSym->P().params[0];
                            std::string cty = mapType(p0.type);
                            if (p0.isByVal) {
                                c_.emitLine("{ extern void " + clickFn + "(" + cty + "); " + clickFn
                                          + "((" + cty + ")vb6_dyn_menu_idx); }");
                            } else {
                                c_.emitLine("{ " + cty + " vb6_dyn_menu_arg = (" + cty
                                          + ")vb6_dyn_menu_idx; extern void " + clickFn + "(" + cty
                                          + "*); " + clickFn + "(&vb6_dyn_menu_arg); }");
                            }
                        } else {
                            c_.emitLine("{ extern void " + clickFn + "(); " + clickFn + "(); }");
                        }
                        c_.dedent();
                        c_.emitLine("}");
                        c_.dedent();
                        c_.emitLine("}");
                    }
                }
            }
            for (const auto& ch : mc.children) emitDynMenuDispatch(ch);
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::Menu) emitDynMenuDispatch(ctrl);
        }
    }
