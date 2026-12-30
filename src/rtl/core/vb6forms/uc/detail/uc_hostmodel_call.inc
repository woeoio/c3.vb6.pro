// vb6forms_uc 拆分片段 uc_hostmodel_call (函数体)
// 内容 = 拆分前 vb6forms_uc.c 第 1424~1493 行，逐行未改
// 在函数体内 #include；路径一律用 basename

    obj = vb6_UC_UnwrapHost(obj);  // czUI fix: 包装器透明解包
    vb6_VARIANT* out = (vb6_VARIANT*)outV;
    (void)argc;
    if (!obj || !name) return 0;
    vb6_ho_setVariantEmpty(out);
    if (IsWindow((HWND)obj) && vb6_FormPublicCall(obj, name, argc, argv, out)) return 1;
    /* 账 #305 第二百七十三刀: 这一臂以前对**任何**方法名一律答 Empty 且提前返回,
     * 而位置在文件末尾那枚护栏之前 ⇒ 靶工程 13 发 `Font.Clone` 静默空转。
     * 现在认得的方法按 stdole2.tlb 那一档答 (Clone 走 [out] 实参写回), 认不出的报数。
     * 刻意**不**往下落到 HWND / 集合那几臂 —— 伪字体不是窗口, 误当窗口会打飞。 */
    if (vb6_UC_IsFont(obj)) {
        if (vb6_ho_fontMethod(obj, name, argc, argv)) return 1;
        vb6_ho_reportUnknown(L"Call", name, obj);
        return 1;
    }
    if (vb6_uc_isColl(obj)) {   // Fix 112c: Collection 方法
        /* 第一百一十五刀 (§11.97): 真机 probe113 读数把这一臂的三个洞一次量齐 ——
           Q2  `v = col.Count`          = v=[1] err=0 VarType=3(VT_I4);
           Q2b `v = col.Item(1)`        = v=[5] err=0;
           Q2c `v = col.NoSuchProperty` = v=[111] err=438;
           Q1  `Set v = col.NoSuchProperty` 对照 = 438 (getprop 那臂 §11.95/§11.96 已收口)。
           改前这一臂三格全答错: Count 没有一条分支 ⇒ 落到末尾 return 1, out 还是 Empty,
           宿主那枚 VT_I4 根本没被生出来 (`v = col.Count` 读成 Empty/VarType=0);
           空名字没按默认成员走 (`With h(0): .Prop(1)` 发的是 vb6_ComCall(..., L"", …),
           于是 `.Prop(1)` 同样 Empty —— 与 Q2 同一个出口, 所以两处一起修);
           未知名也 return 1 (静默答「已处理」) ⇒ Q2c 读到 err=0 且目标被写成空。 */
        const wchar_t* cname = (name && name[0]) ? name : L"Item";  // VB6: 空名 = 默认成员
        if (_wcsicmp(cname, L"Add") == 0 && argc >= 1) {
            BSTR k = (argc >= 2) ? vb6_ho_variantToBstr((vb6_VARIANT*)argv[1]) : NULL;
            /* Fix 134: VB6 Add(Item[, Key, Before, After]) 的位置插入 */
            if (argc >= 3 && argv[2]) {
                vb6_VARIANT* b = (vb6_VARIANT*)argv[2];
                if (b->vt != vb6_vtEmpty) {
                    int32_t pos = vb6_ho_variantToLong(b);
                    if (k) { vb6_Collection_AddKeyedAt(obj, argv[0], k, pos); }
                    else   { vb6_Collection_AddAt(obj, argv[0], pos); }
                    return 1;
                }
            }
            if (argc >= 4 && argv[3]) {
                vb6_VARIANT* a = (vb6_VARIANT*)argv[3];
                if (a->vt != vb6_vtEmpty) {
                    int32_t pos = vb6_ho_variantToLong(a) + 1;
                    if (k) { vb6_Collection_AddKeyedAt(obj, argv[0], k, pos); }
                    else   { vb6_Collection_AddAt(obj, argv[0], pos); }
                    return 1;
                }
            }
            if (k) vb6_Collection_AddKeyed(obj, argv[0], k);
            else   vb6_Collection_Add(obj, argv[0]);
        } else if (_wcsicmp(cname, L"Item") == 0 && argc >= 1) {
            vb6_VARIANT* a = (vb6_VARIANT*)argv[0];
            BSTR k = vb6_ho_variantToBstr(a);
            if (k) vb6_Collection_ItemByKey(obj, k, out);
            else   vb6_Collection_Item(obj, vb6_ho_variantToLong(a), out);
        } else if (_wcsicmp(cname, L"Remove") == 0 && argc >= 1) {
            vb6_VARIANT* a = (vb6_VARIANT*)argv[0];
            BSTR k = vb6_ho_variantToBstr(a);
            if (k) vb6_Collection_RemoveByKey(obj, k);
            else   vb6_Collection_Remove(obj, vb6_ho_variantToLong(a));
        } else if (_wcsicmp(cname, L"Count") == 0) {
            /* 与 GetProp 那臂问同一个主人 (vb6_Collection_Count): 计数只有一个来源。 */
            vb6_ho_setVariantLong(out, vb6_Collection_Count(obj));
        } else {
            /* 与 GetProp 尾巴同口径 (§11.95/§11.96): 未知名不是「答了但没答」, 是成员不存在。
               返回 -1 由 vb6_ComCallRcv 的宿主分支按 VB6 语义抛 438, 目标保持不动。 */
            vb6_ho_report438(L"Call", cname, obj);
            return -1;
        }
        return 1;
    }
    /* VB6: 对象.PaintPicture picture, x, y[, width, height, ...] —— 窗体/控件内建方法。
       账 <438>: 此前 RTL 完全没有这一臂, cgen 发 vb6_ComGetObjectProp(hwnd, L"PaintPicture")
       拿不到成员 ⇒ 运行期 Run-time error '438' 打断 ucSegmentedControl11_ItemClick
       (Solid/Transparent 的背景图与 BackColorOpacity 全部没执行)。 */
    if (_wcsicmp(name, L"PaintPicture") == 0 && argc >= 1) {
        vb6_FormPaintPictureAt(obj, argc, argv);
        return 1;
    }
    /* 账 <438>: `Me.Picture = Me.Image` —— Image 是窗体 AutoRedraw 记忆位图的
       StdPicture 视图 (VB6 语义)。cgen 对 Me.Image 发 vb6_ComCall(hwnd, L"Image"),
       以前这里不认这个名字 ⇒ 第二次 438 (PaintPicture 之后语句继续不下去)。 */
    if (_wcsicmp(name, L"Image") == 0 && IsWindow((HWND)obj)) {
        void* pImg = vb6_FormGetImagePicture(obj);
        if (pImg) vb6_ho_setVariantObject(out, pImg);
        return 1;
    }
    if (vb6_uc_isControls(obj)) {
        // Fix <vbeclipse> rev14: UserControl.Controls 的真实集合语义。
        // 后端的裸 `Controls.Item/Add/Remove` 会被发射成 vb6_ComCall*(vb6_UC_Controls(), ...),
        // 运行期落到这里。Item/Add 返回**实例指针** (项目类直调需要), 标准控件无实例时
        // 回落 HWND (宿主分派即可应答)。详见 uc_controls.c 的 vb6_UC_ControlsItemObj 注释。
        if (_wcsicmp(name, L"Item") == 0 && argc >= 1) {
            vb6_VARIANT* a = (vb6_VARIANT*)argv[0];
            BSTR key = vb6_ho_variantToBstr(a);
            void* it = key ? vb6_UC_ControlsItemObjByName(obj, key)
                           : vb6_UC_ControlsItemObj(obj, vb6_ho_variantToLong(a));
            vb6_ho_setVariantObject(out, it);
        } else if (_wcsicmp(name, L"Add") == 0 && argc >= 2) {
            // VB6 Controls.Add(progId, name[, left, top, width, height])
            BSTR progId = vb6_ho_variantToBstr((vb6_VARIANT*)argv[0]);
            BSTR cname  = vb6_ho_variantToBstr((vb6_VARIANT*)argv[1]);
            vb6_ho_setVariantObject(out, vb6_UC_ControlsAdd(obj, progId, cname));
        } else if (_wcsicmp(name, L"Remove") == 0 && argc >= 1) {
            vb6_VARIANT* a = (vb6_VARIANT*)argv[0];
            if (a && a->vt == vb6_vtDispatch && a->pdispVal) {
                vb6_UC_ControlsRemove(obj, a->pdispVal, NULL);   // 按对象
            } else {
                vb6_UC_ControlsRemove(obj, NULL, vb6_ho_variantToBstr(a));  // 按名
            }
        } else if (_wcsicmp(name, L"Count") == 0) {
            vb6_ho_setVariantLong(out, vb6_UC_ControlsCount(obj));
        }
        return 1;
    }
    // Fix <vbeclipse> rev21: UC **自有 Public Sub** 的按名桥。
    // 必须挂在下面那条"实例归一成 HWND"**之前** —— 归一后 obj 已是 HWND, 虽仍能
    // 查到 rec, 但那样就再也拿不到"这是哪个实例"的语义了; 而 vb6_UC_OwnMethodCall
    // 两种形态都收 (它自己先 findByInstance 再 findByHwnd)。
    // 为什么必须在**内建链之前**: 名字撞车时 VB6 语义是"自定义成员遮蔽内建"吗?—— 不是。
    // `Refresh` 同时是 Win32 内建重绘**和** .ctl 里自己写的 Public Sub (ucFolder/
    // ucTab/ucSplitBar 都有), 真 VB6 里 `obj.Refresh` 走的是**用户写的**那个
    // (它通常负责重排子控件, 内建重绘只是它顺带做的)。所以这里刻意排在 Refresh
    // 之前; 未命中才继续往内建链走 (缺席 = 旧行为, 逐字节一致)。
    // 实证 play78: 5 处 `vb6_ComCall(ucFolder实例, L"ShowView", …)` 全落空 ⇒
    // ucFolder.ShowView 里 `l_View.View.Visible = True` 从未执行 ⇒ 所有视图窗体
    // 永远不可见 ⇒ ViewArea_Resize 的 Move 闸门永闭 ⇒ 子面板停在 0x0 空白。
    if (vb6_UC_OwnMethodCall(obj, name, argc, (const void**)argv, out)) return 1;

    // Fix <vbeclipse> rev18: UC **实例指针**归一成宿主 HWND。
    // 晚绑定调用点 (`Dim x As Variant: Set x = Controls.Item(id)`) 传进来的是
    // `vb6_cls_X*`, 而下面整条内建成员链 (与那道"三条都不匹配就 return 0"的闸门)
    // 只认 HWND ⇒ 以前对 UC 实例的每一个成员调用都被静默丢弃。
    // 实证 play78: ucPerspective.Refresh 的 `l_ucFolder.Move/Refresh` 全落空,
    // 7 个 ucFolder 宿主停在设计期 569x441 重叠。
    { void* h18 = vb6_UC_HwndOf(obj); if (h18) obj = h18; }

    if (!vb6_ho_find(obj) && !vb6_uc_findByHwnd(obj) && !IsWindow((HWND)obj)) return 0;

    if (_wcsicmp(name, L"Refresh") == 0) {
        InvalidateRect((HWND)obj, NULL, TRUE); UpdateWindow((HWND)obj);
        return 1;
    }
    if (_wcsicmp(name, L"Cls") == 0) {
        // AutoRedraw 控件的 Cls 必须清**记忆位图** (VB6 语义; RagButton2.ctl 的
        // DrawBG 第一句就是 picButtonMain.Cls, 清屏幕 DC 不会清掉 ARDC 里的旧底).
        if (GetPropW((HWND)obj, L"VB6_AutoRedrawDC")) { vb6_ControlCls(obj); return 1; }
        HDC dc = GetDC((HWND)obj);
        if (dc) { RECT rc; GetClientRect((HWND)obj, &rc);
                  HBRUSH b = CreateSolidBrush(RGB(255,255,255));
                  FillRect(dc, &rc, b); DeleteObject(b); ReleaseDC((HWND)obj, dc); }
        return 1;
    }
    if (_wcsicmp(name, L"SetFocus") == 0) { SetFocus((HWND)obj); return 1; }
    /* Fix 143: 原生列表控件经 COM 晚绑定调用 AddItem/RemoveItem/Clear.
     * VB6 里 ComboBox/ListBox 的 AddItem 是方法, cgen 生成
     * vb6_ComCall(vb6_hwnd_cboThemes, L"AddItem", args, 1), 而 HWND 不是 IDispatch.
     * 此前这些名字落进 line "未知方法一律空实现" → 调用被静默丢弃:
     * NewTab 示例 frmMain 的 `cboThemes.AddItem iTheme.Name` 一条都没进来,
     * 主题下拉框只剩创建时那 1 个空条目. */
    if (_wcsicmp(name, L"AddItem") == 0 && argc >= 1) {
        BSTR s = vb6_ho_variantToBstr((vb6_VARIANT*)argv[0]);
        if (GetEnvironmentVariableW(L"C3_OCX_TRACE", NULL, 0) > 0)
            fprintf(stderr, "[C3_HOST] AddItem hwnd=%p text='%ls'\n", obj, s ? s : L"(null)");
        vb6_AddItem(obj, s);
        return 1;
    }
    if (_wcsicmp(name, L"RemoveItem") == 0 && argc >= 1) {
        vb6_RemoveItem(obj, vb6_ho_variantToLong((vb6_VARIANT*)argv[0]));
        return 1;
    }
    if (_wcsicmp(name, L"Clear") == 0) { vb6_ClearList(obj); return 1; }
    /* Fix <vbeclipse> rev18: `Move` 以前和 ZOrder/Print/Line 一起被当空实现丢掉 ——
     * 而 VB6 里 UserControl/控件的 Move 是**真摆位**, 停靠布局完全靠它:
     *   ucPerspective.Refresh 的 `l_ucFolder.Move .LeftPos, .TopPos,
     *   .RightPos - .LeftPos, .BottomPos - .TopPos`。
     * 丢掉 ⇒ 7 个 ucFolder 宿主永远停在设计期尺寸重叠在左上角。
     * 单位是**缇** (调用点发的是 Folder/ucFolder 的位置计算值, 与
     * vb6_UserControl_ScaleWidth 同族), 换算复用 vb6_ControlMove (它内部走
     * vb6_TwipToX/Y, 且对 WS_CHILD 会先把屏幕坐标换回父客户区)。
     * VB6 允许 Move 只给 left/top (宽高不变) 或给 3 个 (高度不变)。 */
    if (_wcsicmp(name, L"Move") == 0) {
        double L18 = 0, T18 = 0, W18 = 0, H18 = 0;
        int mask18 = 0;
        if (argc >= 1 && argv[0]) { L18 = vb6_VariantToDouble(*(vb6_VARIANT*)argv[0]); mask18 |= 1; }
        if (argc >= 2 && argv[1]) { T18 = vb6_VariantToDouble(*(vb6_VARIANT*)argv[1]); mask18 |= 2; }
        if (argc >= 3 && argv[2]) { W18 = vb6_VariantToDouble(*(vb6_VARIANT*)argv[2]); mask18 |= 4; }
        if (argc >= 4 && argv[3]) { H18 = vb6_VariantToDouble(*(vb6_VARIANT*)argv[3]); mask18 |= 8; }
        if (mask18) vb6_ControlMove(obj, L18, T18, W18, H18, mask18);
        return 1;
    }
    /* 账 #xxx: 窗体的 `Show` 不是裸 ShowWindow —— VB6 里它还要排 Form_Load、
     * 激活、置前, MDI 子窗体更要把自己置为**活动子窗体** (ActiveForm 随即指向它)。
     * 实测 (IdChild: `Set c = New IdChild` + `c.Show` 走晚绑定这一臂) 只 ShowWindow
     * ⇒ 子窗体可见、标题可读, 但 WM_MDIGETACTIVE 恒 0、ActiveForm 静默 Empty。
     * 过窗体的 Show 一律交给 vb6_ShowForm (与生成代码 vb6_form_show_X 同一个出口)。 */
    if (_wcsicmp(name, L"Show") == 0) {
        /* 第十九刀 (b720): Show 的 modality / owner 两枚实参以前被整段丢掉 ——
         * modality 硬编码 0 (vbModeless)、owner 根本不接。VB6 的
         * `Form.Show [modal] [, owner]`: modal=vbModal(1) 要进模态循环并禁用所有者,
         * owner 决定 GW_OWNER —— vb6_ShowForm 的模态臂正是问 GetWindow(GW_OWNER)
         * 取所有者 (vb6forms.c:1968)。PhotoDemon Interface.bas:1246
         * `dialogForm.Show dialogModality, FormMain` 两枚都递了, 以前全丢 ⇒
         * 模态对话框变非模态、主窗不被禁用。b716 把 `FormMain.Show vbModeless`
         * 路由到通用 COM 调用这一站, 但这一站当时没读实参, 故两形一起在此接住。
         * 读法与邻近 Move/ZOrder 同一位主人 (vb6_ho_variantToLong); 对象实参解包
         * 与 setprop 的 Font 那一格同形 (vt 9/13 → vb6_UC_UnwrapHost, 对裸 HWND
         * 原样返回, 安全)。 */
        int32_t showModal720 = (argc >= 1 && argv[0])
                    ? vb6_ho_variantToLong((vb6_VARIANT*)argv[0]) : 0;
        void* showOwner720 = NULL;
        if (argc >= 2 && argv[1]) {
            vb6_VARIANT* ov720 = (vb6_VARIANT*)argv[1];
            if (ov720->vt == 9 || ov720->vt == 13)
                showOwner720 = vb6_UC_UnwrapHost((void*)ov720->pdispVal);
        }
        vb6_HostObjRec* hShowA = vb6_ho_find((void*)obj);
        if (hShowA && hShowA->isForm) {
            /* owner 先落到 Win32 的 GW_OWNER, vb6_ShowForm 的模态臂才取得到。
             * 刻意收窄: 只在本窗**尚无所有者**、不是子窗 (MDI 子窗体的父是 MDI
             * 客户区, 改它会破坏 MDI)、且递来的确是另一扇真窗时才写 —— 不覆盖
             * 既有所有者, 不动今天已经对的那些形。 */
            if (showOwner720 && IsWindow((HWND)showOwner720)
                && (HWND)showOwner720 != (HWND)obj
                && !(GetWindowLongW((HWND)obj, GWL_STYLE) & WS_CHILD)
                && !GetWindow((HWND)obj, GW_OWNER)) {
                SetWindowLongPtrW((HWND)obj, GWLP_HWNDPARENT, (LONG_PTR)showOwner720);
            }
            vb6_ShowForm((void*)obj, showModal720 ? 1 : 0);
            return 1;
        }
        ShowWindow((HWND)obj, SW_SHOW); return 1;
    }
    if (_wcsicmp(name, L"Hide") == 0) { ShowWindow((HWND)obj, SW_HIDE); return 1; }
    /* 账 #305 第三百五十一刀: ZOrder 真重排 (position 0=前, 1=后)。
       relative 那枚本刀不接 —— GUISample 只出现 0/1 两档, 留到下一批。 */
    if (_wcsicmp(name, L"ZOrder") == 0) {
        int32_t pos = (argc >= 1 && argv[0])
                    ? vb6_ho_variantToLong((vb6_VARIANT*)argv[0]) : 0;
        SetWindowPos((HWND)obj, pos ? HWND_BOTTOM : HWND_TOP, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        return 1;
    }
    /* 账 #305 第六十七刀 (CompositionNodes 画布): 晚绑定/ByRef PictureBox 形参上的
       Line / Circle / Print / Point / TextWidth / TextHeight 以前在这里是 no-op（Circle
       甚至落到末尾 438）⇒ moduleLayout.layout_draw 画在 imageDisplay 上的整幅网格、
       节点框、连接线全都不落笔。它们与窗体/控件绘图同源，转发到既有 vb6forms_draw.c
       (vb6_Form_*) 与 vb6forms_ctrl.c (vb6_ControlPrint/Text*) 的唯一实现。 */
    if (_wcsicmp(name, L"Line") == 0 && IsWindow((HWND)obj) && argc >= 4) {
        double x1 = argv[0] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[0]) : 0.0;
        double y1 = argv[1] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[1]) : 0.0;
        double x2 = argv[2] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[2]) : 0.0;
        double y2 = argv[3] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[3]) : 0.0;
        int32_t hasColor = (argc >= 5 && argv[4]) ? 1 : 0;
        int32_t color = hasColor ? vb6_ho_variantToLong((vb6_VARIANT*)argv[4]) : 0;
        int32_t style = (argc >= 6 && argv[5]) ? vb6_ho_variantToLong((vb6_VARIANT*)argv[5]) : 0;
        vb6_Form_Line(obj, 0, 1, x1, y1, 0, 1, x2, y2, hasColor, color, style);
        return 1;
    }
    if (_wcsicmp(name, L"Circle") == 0 && IsWindow((HWND)obj) && argc >= 3) {
        double x = argv[0] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[0]) : 0.0;
        double y = argv[1] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[1]) : 0.0;
        double radius = argv[2] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[2]) : 0.0;
        int32_t hasColor = (argc >= 4 && argv[3]) ? 1 : 0;
        int32_t color = hasColor ? vb6_ho_variantToLong((vb6_VARIANT*)argv[3]) : 0;
        int32_t hasStart = (argc >= 5 && argv[4]) ? 1 : 0;
        double startAngle = hasStart ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[4]) : 0.0;
        int32_t hasEnd = (argc >= 6 && argv[5]) ? 1 : 0;
        double endAngle = hasEnd ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[5]) : 0.0;
        int32_t hasAspect = (argc >= 7 && argv[6]) ? 1 : 0;
        double aspect = hasAspect ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[6]) : 1.0;
        vb6_Form_Circle(obj, 0, 1, x, y, radius,
                        hasColor, color, hasStart, startAngle,
                        hasEnd, endAngle, hasAspect, aspect);
        return 1;
    }
    if (_wcsicmp(name, L"Print") == 0 && IsWindow((HWND)obj)) {
        BSTR s = (argc >= 1 && argv[0]) ? vb6_ho_variantToBstr((vb6_VARIANT*)argv[0]) : NULL;
        vb6_Form_Print(obj, (void*)s);
        return 1;
    }
    if (_wcsicmp(name, L"Point") == 0 && IsWindow((HWND)obj) && argc >= 2) {
        double x = argv[0] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[0]) : 0.0;
        double y = argv[1] ? vb6_ho_variantToDouble((vb6_VARIANT*)argv[1]) : 0.0;
        vb6_ho_setVariantLong(out, vb6_Form_Point(obj, x, y));
        return 1;
    }
    if (_wcsicmp(name, L"TextWidth") == 0 && IsWindow((HWND)obj)) {
        BSTR s = (argc >= 1 && argv[0]) ? vb6_ho_variantToBstr((vb6_VARIANT*)argv[0]) : NULL;
        vb6_ho_setVariantSingle(out, vb6_ControlTextWidth(obj, (void*)s));
        return 1;
    }
    if (_wcsicmp(name, L"TextHeight") == 0 && IsWindow((HWND)obj)) {
        BSTR s = (argc >= 1 && argv[0]) ? vb6_ho_variantToBstr((vb6_VARIANT*)argv[0]) : NULL;
        vb6_ho_setVariantSingle(out, vb6_ControlTextHeight(obj, (void*)s));
        return 1;
    }
    /* 账 (b727): 窗体标准属性 **WindowState** —— 晚绑定**读**这一门。
     *
     * cgen 对**接收者类型已知**的属性读发 GetProp 站 (`vb6_ComGetProp`)，对
     * `As Object` 接收者则发 Call 站（见 vb6com_invoke.c 的 438 语义刀注）⇒
     * 同一个窗体属性有**两个门**，两边都得答，否则换一个写法就又 438。
     * 本臂与 getprop 那臂同一处权威 (vb6_GetWindowState / vb6_SetWindowState)，
     * 与发码侧 kFormPseudoRows 的 windowstate 那一行同源。
     *
     * PhotoDemon 现场: pdWindowManager.SaveWindowLocation(ByRef frmReference As Form)
     * 的实参是 `UserControl.Parent`（As Object）⇒ 形参运行期是 Object ⇒
     * `frmReference.WindowState` 走晚绑定 ⇒ 宿主模型不认这个名字 ⇒ 438 ⇒
     * 而 pdCommandBarMini.HandleOKButton 的 `On Error GoTo ParentUnloadedAlready`
     * 在 .ctl:255（第 240 行那发之后）⇒ 闸没开 ⇒ 错误外传 ⇒ 那次冒烟就死在这里。
     *
     * 零参读按「取一个值」答；带参调用（VB6 里 WindowState 不可带参）不接，
     * 仍走末尾那道 438 护栏。 */
    if (_wcsicmp(name, L"WindowState") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantLong(out, vb6_GetWindowState(obj));
        return 1;
    }
    /* 账 (b733): 窗体标准属性 **ScaleLeft / ScaleTop / CurrentX / CurrentY / DrawWidth**
     * —— **As Object 接收者**走的那一门 (与 b727 那一枚 WindowState 同款理由:
     * 同一个窗体属性有**两个门** —— 接收者类型已知走 GetProp 站、As Object 走 Call 站,
     * 两边都得答, 否则换一个写法就又 438。b727 那一枚正是栽在这条上:
     * PD 的 `pdWindowManager.SaveWindowLocation(ByRef frmReference As Form, …)`
     * 实参是 `UserControl.Parent` (As Object) ⇒ 形参运行期是 Object ⇒ 走 Call 站。
     *
     * 零参读按「取一个值」答; 带参调用不接 (这 5 枚在 VB6 里都不可带参),
     * 仍走末尾那道 438 护栏。读侧的权威与发码侧同一处 (kFormPseudoRows 那 5 行的 readFn)。 */
    /* 账 (b735 第三十四刀): ScaleLeft / ScaleTop 的**出口型别**翻成 float ⇒ 答 **Single**
     * (与 getprop 那一臂、与强类型那一路**同档** —— 同一个事实只能有一个答复)。
     * 权威与形状一律不动: 还是 vb6_GetScaleLeft / vb6_GetScaleTop, 零参读 + IsWindow。 */
    if (_wcsicmp(name, L"ScaleLeft") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetScaleLeft(obj)); return 1;
    }
    if (_wcsicmp(name, L"ScaleTop") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetScaleTop(obj)); return 1;
    }
    if (_wcsicmp(name, L"CurrentX") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetCurrentX(obj)); return 1;
    }
    if (_wcsicmp(name, L"CurrentY") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetCurrentY(obj)); return 1;
    }
    if (_wcsicmp(name, L"DrawWidth") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantLong(out, vb6_Form_DrawGetWidth(obj)); return 1;
    }
    /* 账 (b734 第三十三刀): 窗体标准属性 **ScaleWidth / ScaleHeight** —— **As Object
     * 接收者**走的那一门 (与 b733 那 5 枚同款理由: 同一个窗体属性有**两个门** ——
     * 接收者类型已知走 GetProp 站、As Object 走 Call 站, 两边都得答, 否则换一个
     * 写法就又 438)。改前这一门**根本没有**这一臂 ⇒ 晚绑定读 `对象.ScaleWidth`
     * 落到末尾 vb6_ho_report438 ⇒ 抛 VB6 原生 438。
     *
     * 权威与型别与 getprop 那一臂**逐字同款**: 问 vb6_GetScaleWidth /
     * vb6_GetScaleHeight (强类型那一路的同一处出口), 答 **Single** (VB6 里这两枚
     * 是 Single)。零参读按「取一个值」答; 带参调用不接 (VB6 里不可带参),
     * 仍走末尾那道 438 护栏。 */
    if (_wcsicmp(name, L"ScaleWidth") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetScaleWidth(obj)); return 1;
    }
    if (_wcsicmp(name, L"ScaleHeight") == 0 && argc == 0 && IsWindow((HWND)obj)) {
        vb6_ho_setVariantSingle(out, vb6_GetScaleHeight(obj)); return 1;
    }
    /* 账 #305 第二百六十二刀 (丙): 走到这里 = 宿主模型**不认识**这个成员。
       以前直接 return 1 (静默答「已处理」) ⇒ 调用方拿到 Empty, 看不出漏了谁。
       现在单独报一行 [C3_HOST_438] (与真缺口另计)。
       账 (438 语义刀): 返回值改答 **-1 = 成员不存在** (与 getprop 同口径), 由
       vb6_ComCallRcv 的宿主分支按 VB6 语义抛 438, 交 On Error Resume Next 吞掉。
       认得的成员仍在上面各臂 return 1, 行为不变。 */
    /* C30-10: 内置 TChart 的方法面（AddSeries / Repaint / RemoveAllSeries）。 */
#ifndef C3_RTL_NO_TEECHART
    {
        extern int32_t vb6_TChart_HostCall(void*, const wchar_t*, int32_t, void**, void*);
        if (vb6_TChart_HostCall(obj, name, argc, argv, out)) return 1;
    }
#endif
    /* DataGrid 方法面（RowContaining / ColContaining / RowBookmark / ClearFields / Columns(...) 等）。 */
    {
        extern int32_t vb6_DataGrid_HostCall(void*, const wchar_t*, int32_t, void**, void*);
        if (vb6_DataGrid_HostCall(obj, name, argc, argv, out)) return 1;
    }
    /* `Form.Controls(name)` / `Form.Controls(index)` —— VB6 的 Controls 默认成员就是 Item,
       对窗体/容器**直接下标** = 按名/按序取控件。PhotoDemon VB_Hacks.bas:239 的
         `InControlArray = Not Ctl.Parent.Controls(Ctl.Name) Is Ctl`
       正是这一形; 改前宿主模型不认这个名字 ⇒ 438 ⇒ FormMain_Load 中止
       (smoke 47828248676: FormMain_Load #438, 之后 Form_Resize 链上 AV)。
       身份口径按 VB6 oracle: 名字命中**当前 UC 上下文那一枚**时交回
       `vb6_UserControl_Extender` (与 `Ctl` 同一个对象 ⇒ `Is Ctl` 真 ⇒ 非数组);
       控件数组里按名查回的是 0 号元素, 与当前 Extender 不同 ⇒ `Is Ctl` 假 ⇒
       调用方接着读 `.Index` 拿到真下标 (与 VB6 实测一致)。 */
    if (_wcsicmp(name, L"Controls") == 0 && argc >= 1 && IsWindow((HWND)obj)) {
        vb6_UCControls tmp;
        vb6_VARIANT* a = (vb6_VARIANT*)argv[0];
        void* found = NULL;
        tmp.tag = VB6_UC_CONTROLS_TAG;
        tmp.formHwnd = obj;
        /* VB 调用点 `Parent.Controls(myRsrc)` 的实参是 ByRef String ⇒ 递进来的是
           VT_BYREF|VT_BSTR (vb6_ComPackBSTRRef)。以前只认按值 BSTR, 结果掉进
           数值下标分支取回 0 ⇒ 查不到控件、报 438, 控件皮肤资源整批丢。 */
        BSTR itemName = a ? vb6_ho_variantToBstr(a) : NULL;
        if (itemName)
            found = vb6_UC_ControlsItemByName(&tmp, itemName, -1);
        else if (a)
            found = vb6_UC_ControlsItem(&tmp, vb6_ho_variantToLong(a));
        if (found) {
            if (vb6_uc_findByHwnd(found) && found == (void*)vb6_UserControl_hWnd)
                vb6_ho_setVariantObject(out, (void*)&vb6_UserControl_Extender);
            else
                vb6_ho_setVariantObject(out, found);
            return 1;
        }
        /* 名字查不到: 不在这里另起一个 report438 站点, 落到下面的统一护栏 (com_latebind_guard 哨兵)。 */
    }
    /* b934: 晚绑定 **控件数组成员** —— `Parent.Scroll(Label6)`（As Object 的窗体
       接收者 + 嵌套容器里的控件数组）。VB6 把 .frm/.ctl 里声明的每一枚控件（哪怕
       authored 在 PictureBox/Frame 内层容器）都作为窗体模块成员暴露，`Frm.Scroll(2)`
       直接命中该数组元素；此前宿主 Call 表只认窗体标准方法/属性名，这一发落 438
       被 On Error Resume Next 吞掉，iScroll 拖动时滑块动了但 Scroll(2).Top 不滚。
       按登记表 (vb6_ucHo) 找 name 相同、index 相同、属于该窗体子树的那枚窗口。
       索引实参可能是数值也可能是字符串（`Label6.Caption` 默认属性给 BSTR "2"）。 */
    if (argc == 1 && argv[0] && IsWindow((HWND)obj) && name && name[0]) {
        vb6_VARIANT* a0 = (vb6_VARIANT*)argv[0];
        int32_t wantIdx = -1;
        int32_t haveIdx = 0;
        if (a0 && (a0->vt == vb6_vtBSTR || a0->vt == (vb6_vartype)(VT_BSTR | VT_BYREF))) {
            BSTR s = vb6_ho_variantToBstr(a0);
            if (s) { wantIdx = _wtoi(s); haveIdx = 1; SysFreeString(s); }
        } else if (a0) {
            wantIdx = vb6_ho_variantToLong(a0);
            haveIdx = 1;
        }
        if (haveIdx && wantIdx >= 0) {
            for (int32_t i = 0; i < vb6_ucHoCount; i++) {
                vb6_HostObjRec* r = &vb6_ucHo[i];
                if (!r->hwnd || r->isForm || r->index != wantIdx) continue;
                if (_wcsicmp(r->name, name) != 0) continue;
                HWND h = (HWND)r->hwnd;
                if (!IsWindow(h)) continue;
                if (GetAncestor(h, GA_ROOT) != (HWND)obj && !IsChild((HWND)obj, h)) continue;
                vb6_ho_setVariantObject(out, r->hwnd);
                return 1;
            }
        }
    }
    /* 零参调用形属性读：cgen 对晚绑定 `Frm.Caption` / `Frm.Height` 等会发
       vb6_ComCall(Frm, L"Caption", NULL, 0)（与调用同形），宿主 Call 表只接方法名，
       属性名在这里回落到 GetProp，避免误报 438（综合测试 CWVBDX9Initialization 的
       `Frm.Caption = Frm.Caption` / `Frm.hWnd` / `.Show` 后读几何属性）。 */
    if (argc == 0 && IsWindow((HWND)obj) && vb6_Host_GetProp(obj, name, out)) return 1;
    vb6_ho_report438(L"Call", name, obj);
    return -1;  // 宿主对象: 成员不存在 (调用方按 VB6 语义抛 438)
