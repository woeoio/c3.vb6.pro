// vb6forms_uc 拆分片段 uc_hostmodel_setprop (函数体)
// 内容 = 拆分前 vb6forms_uc.c 第 1392~1419 行，逐行未改
// 在函数体内 #include；路径一律用 basename

    obj = vb6_UC_UnwrapHost(obj);  // czUI fix: 包装器透明解包
    const vb6_VARIANT* v = (const vb6_VARIANT*)inV;
    if (!obj || !name) return 0;
    if (IsWindow((HWND)obj) && vb6_FormPublicSetProp(obj, name, v)) return 1;
    if (vb6_UC_IsFont(obj)) {
        /* 账 #305 第二百七十六刀: 与读侧同一口径 —— 认得就写、认不出先报数再答
           (「写入被忽略」这件事本身与改前一字不差, 只是从此响亮)。
           `Font.hFont = x` 到不了这里: 它在 vb6com_invoke.c 那条 kind 5 臂就被按
           **只读**处理了 (stdole2.tlb 里 hFont 只有 propget, VB6 里那句是编译错误)。 */
        if (vb6_ho_putFontMember(obj, name, v)) return 1;
        vb6_ho_reportUnknown(L"SetProp", name, obj);
        return 1;
    }
    if (vb6_uc_isControls(obj)) return 1;
    if (vb6_uc_isColl(obj)) return 1;   // Fix 112c: Collection 只读容器

    // Fix <vbeclipse> rev18: UC 实例指针 → 宿主 HWND (与 getprop / call 同口径)
    { void* h18 = vb6_UC_HwndOf(obj); if (h18) obj = h18; }

    if (!vb6_ho_find(obj) && !vb6_uc_findByHwnd(obj) && !IsWindow((HWND)obj)) return 0;

    /* 账 #305 第三百五十二刀: 控件 `Font` 属性 —— `Set Text1.Font = Me.Font`
       (StdFont 对象赋值)。以前没有这一臂 ⇒ 认成未知属性、写入被忽略
       (C3_HOST_MEMBER_MISS site=SetProp name="Font"), 设计面的量字盒停在
       设计期默认字体。
       真 VB6 oracle (Proyecto1 参考 exe, Form3, 120dpi):
         UC 宿主窗口 WM_GETFONT = -16|w700|cs0|q0|Segoe UI
         Text1(隐藏)  WM_GETFONT = -16|w700|cs0|q0|Segoe UI  (逐字相同)
       ⇒ 字面/字号/字重/字符集一起跟随, 质量档 DEFAULT (q0);
       `Me.Font` 是 UC 自己的 Font 属性 (Form3.frx 里那枚设计期字体),
       不是窗体 Ambient (Form3 自己是 MS Sans Serif 8.25/-13)。
       质量档用 HostWindow 那一版(DEFAULT_QUALITY), 与 oracle 的 q0 对齐。 */
    if (_wcsicmp(name, L"Font") == 0) {
        void* fobj = NULL;
        if (v && (v->vt == 9 || v->vt == 13)) fobj = vb6_UC_UnwrapHost((void*)v->pdispVal);
        vb6_ComIface_Font* f = vb6_uc_fontOf(fobj);
        if (f) { vb6_UC_ApplyFontToHostWindow((void*)obj, f); return 1; }
    }
    /* 第三百六十一刀（写侧）: 交叉窗体写字体标量 —— `Form2.Label1.FontSize = 14`
       以前落 `[C3_HOST_MEMBER_MISS] site=SetProp name="FontSize"`, 值**不落盘**
       (探针 `.temp/probe_fontx/f3`: set14 后读回仍是 8.25, 而 `Font.Size = 20` 能落)。
       四个布尔走同一批主人, `FontName` 一份 BSTR。Weight/Charset 没有单档 setter,
       维持 `Font` 对象那条 (整块发一次)。 */
    if (_wcsicmp(name, L"FontSize") == 0 || _wcsicmp(name, L"FontName") == 0
        || _wcsicmp(name, L"FontBold") == 0 || _wcsicmp(name, L"FontItalic") == 0
        || _wcsicmp(name, L"FontUnderline") == 0 || _wcsicmp(name, L"FontStrikethrough") == 0) {
        if (_wcsicmp(name, L"FontSize") == 0) {
            vb6_SetControlFontSize((void*)obj, (float)vb6_ho_variantToDouble(v)); return 1;
        }
        if (_wcsicmp(name, L"FontName") == 0) {
            vb6_SetControlFontName((void*)obj, vb6_ho_variantToBstr(v)); return 1;
        }
        {
            int16_t on = (int16_t)(vb6_ho_variantToLong(v) ? -1 : 0);
            if (_wcsicmp(name, L"FontBold") == 0)               vb6_SetControlFontBold((void*)obj, on);
            else if (_wcsicmp(name, L"FontItalic") == 0)        vb6_SetControlFontItalic((void*)obj, on);
            else if (_wcsicmp(name, L"FontUnderline") == 0)     vb6_SetControlFontUnderline((void*)obj, on);
            else                                                 vb6_SetControlFontStrikethrough((void*)obj, on);
            return 1;
        }
    }
    /* 账 #305 第65刀: 交叉窗体写 ListBox/ComboBox 的 ListIndex (`frmX.lst.ListIndex = n`)。
       与读侧同一批主人: vb6_SetListIndex (含程序化赋值也发 Click 的 VB6 语义)。 */
    {
        wchar_t clsLstS[64] = {0};
        if (IsWindow((HWND)obj)) GetClassNameW((HWND)obj, clsLstS, 63);
        if (_wcsicmp(clsLstS, L"ListBox") == 0 || _wcsicmp(clsLstS, L"ComboBox") == 0) {
            if (_wcsicmp(name, L"ListIndex") == 0) {
                vb6_SetListIndex(obj, (int)vb6_ho_variantToLong(v));
                return 1;
            }
        }
    }
    if (_wcsicmp(name, L"Caption") == 0 || _wcsicmp(name, L"Text") == 0) {
        BSTR s = vb6_ho_variantToBstr(v);
        /* 账 b951: TabDlg.SSTab 的 `.Caption = s` 写的是当前页标签 (与读侧同一处权威);
           SysTabControl32 的窗口文本不是标签文字, 原先 SetWindowTextW 改不到标签。 */
        if (_wcsicmp(name, L"Caption") == 0 && IsWindow((HWND)obj)) {
            wchar_t clsCapS[64] = {0};
            GetClassNameW((HWND)obj, clsCapS, 63);
            if (_wcsicmp(clsCapS, L"SysTabControl32") == 0) {
                vb6_SSTab_SetTabCaption(obj, vb6_SSTab_GetTab(obj), (void*)s);
                return 1;
            }
        }
        if (s) SetWindowTextW((HWND)obj, s);
        InvalidateRect((HWND)obj, NULL, TRUE);
        return 1;
    }
    /* 账 #305 第三百五十一刀: Tag —— 与 cgen 的直接路径共用**同一份存储**
       (vb6forms_style.c 的 VB6_Tag 窗口属性)。以前晚绑定走宿主模型 ⇒ 落到
       reportUnknown, 而直接路径 `控件.Tag` 早就写得进; 两条路读同一枚控件得到
       两个答案。这里只把那条存储接进来, 不另立第二份表。 */
    if (_wcsicmp(name, L"Tag") == 0) {
        vb6_SetControlTag(obj, (void*)vb6_ho_variantToBstr(v));
        return 1;
    }
    if (_wcsicmp(name, L"Visible") == 0) { ShowWindow((HWND)obj, vb6_ho_variantToLong(v) ? SW_SHOW : SW_HIDE); return 1; }
    /* FIX-010 (富贵竹): Timer 控件的晚绑定 Enabled / Interval。
       `Dim t As Object : Set t = Timer1 : t.Enabled = True` 生成
       vb6_ComSetProp(t, L"Enabled", ...)，t 就是 VB6_TIMER 身份窗 (vb6_hwnd_Timer1)。
       以前落到下面那句 EnableWindow() —— 而计时器真实状态在 vb6forms.c 的 g_timerTable
       (按这枚身份窗找回那一格)，EnableWindow 不会 SetTimer ⇒ 一条 WM_TIMER 都发不出来。
       这里走**当前 dev 的 Timer 属性出口** vb6_SetTimerEnabled / vb6_SetTimerInterval：
       它们既写 VB6_TimerEnabled / VB6_TimerInterval 窗口属性又启停定时器，与裸名写法
       (cgen_util_ctrl.cpp 的 Control Property 表) 和读侧 vb6_GetTimerEnabled/
       GetTimerInterval 共用同一份状态；富贵竹原补丁裸调 vb6_TimerSetEnabled/
       SetPeriod 会漏写那两枚属性。分派必须排在通用 Enabled 分支之前。 */
    if (IsWindow((HWND)obj)) {
        wchar_t vb6_cls10[32] = {0};
        if (GetClassNameW((HWND)obj, vb6_cls10, 32) > 0 &&
            wcscmp(vb6_cls10, L"VB6_TIMER") == 0) {
            if (_wcsicmp(name, L"Enabled") == 0) {
                vb6_SetTimerEnabled(obj, vb6_ho_variantToLong(v) ? 1 : 0); return 1;
            }
            if (_wcsicmp(name, L"Interval") == 0) {
                vb6_SetTimerInterval(obj, (int)vb6_ho_variantToLong(v)); return 1;
            }
        }
    }
    /* 与读侧 (getprop.inc `ScaleMode`) 成对: CornerFormShape 等会在运行期写
       `Form.ScaleMode = vbPixels`, 以前写侧不认这个名字只记 MISS, 落不到权威。 */
    if (_wcsicmp(name, L"ScaleMode") == 0) { vb6_SetScaleMode(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"BorderStyle") == 0) { vb6_SetBorderStyle(obj, (int)vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"Enabled") == 0) { EnableWindow((HWND)obj, vb6_ho_variantToLong(v) ? TRUE : FALSE); return 1; }
    if (_wcsicmp(name, L"Style") == 0) { vb6_SetButtonStyle(obj, vb6_ho_variantToLong(v)); return 1; }
    // 账 #247: 与读侧同一个出口 —— 四档各写自己那一档 (单位 = 所在容器的 ScaleMode,
    // 并把写进去的数存进 VB 侧读数缓存)。以前这一支把四档一起读成缇、再整体 MoveWindow:
    // 写 .Left 会把 Top/Width/Height 也按缇重算一遍推回窗口, 而且谁都不存, 于是同一句
    // `对象.Width = 7222` 走这里读回 7215, 走发码读回 7222。
    if (_wcsicmp(name, L"Left") == 0)   { vb6_SetControlLeft(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"Top") == 0)    { vb6_SetControlTop(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"Width") == 0)  { vb6_SetControlWidth(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"Height") == 0) { vb6_SetControlHeight(obj, vb6_ho_variantToLong(v)); return 1; }
    /* 账 <438>: 窗体 AutoRedraw / Picture —— 此前整条内建档里没有这两个名字,
       `Me.AutoRedraw = True` 与 `Me.Picture = Me.Image` 都被静默吞掉 (sink 返回 0 前
       不报 438 是因为写侧本来就忽略未知属性), 于是 AutoRedraw 记忆位图从未建立,
       PaintPicture 无处可画。 */
    if (_wcsicmp(name, L"AutoRedraw") == 0) { vb6_FormSetAutoRedraw(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"Picture") == 0) {
        if (VB6_UC_OWN_SET(obj, name, v)) return 1;
        vb6_FormSetPictureProp(obj, v); return 1;
    }
    /* 账 (b727): 窗体标准属性 **WindowState** 的写侧 —— 与读侧同一处权威
     * (vb6_SetWindowState / vb6_GetWindowState), 与发码侧 kFormPseudoRows 那一行同源。
     * 以前宿主模型的写侧不认这个名字 ⇒ 晚绑定写 `对象.WindowState = vbMaximized` 静默
     * 被忽略 (写侧的未知属性本来就不报 438) ⇒ 窗口状态压根没落下去。
     * vb6_SetWindowState 自带 MDI 那一档的处理 (子窗不能直接 ShowWindow 最大化),
     * 所以这里只交值, 不另写一套。 */
    if (_wcsicmp(name, L"WindowState") == 0) { vb6_SetWindowState(obj, vb6_ho_variantToLong(v)); return 1; }
    /* 账 (b733): **CurrentX / CurrentY / DrawWidth** 的写侧 —— 与读侧同一处权威
     * (vb6_SetCurrentX / vb6_SetCurrentY / vb6_Form_DrawSetWidth), 照 b727 那一枚
     * WindowState 的先例: 读侧与写侧必须成对, 否则同一个属性「读得到、写不进」。
     * 以前宿主模型的写侧不认这些名字 ⇒ 晚绑定写 `对象.CurrentX = 100` 静默被忽略
     * (写侧的未知属性本来就不报 438) ⇒ **笔位 / 线宽压根没落下去**。
     *
     * **ScaleLeft / ScaleTop / ScaleWidth / ScaleHeight**: b733 曾据「VB6 里运行时只读」
     * 刻意不接 —— 该前提在 b740 被真 VB6 6.00.9782 **分档一手实测推翻**(见 VB6_SCALE_PROBE §十一):
     * 默认 / Twips / vbUser / Scale 之后再写 四种前置, 四枚**全是 read/write、保小数、互独立**。
     * ⇒ b741 接上写侧, 走与读侧同一条权威 vb6_SetScale*(读-改-写 vb6_UserScaleOf, 未挂坐标系按
     * 派生值), **不伪造** —— b733「接错比没接更糟」的告诫仍立, 故 setter 语义必须与读侧同主。 */
    if (_wcsicmp(name, L"CurrentX") == 0)  { vb6_SetCurrentX(obj, (float)vb6_ho_variantToDouble(v)); return 1; }
    if (_wcsicmp(name, L"CurrentY") == 0)  { vb6_SetCurrentY(obj, (float)vb6_ho_variantToDouble(v)); return 1; }
    if (_wcsicmp(name, L"DrawWidth") == 0) { vb6_Form_DrawSetWidth(obj, vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"ScaleLeft") == 0)  { vb6_SetScaleLeft(obj,  (float)vb6_ho_variantToDouble(v)); return 1; }
    if (_wcsicmp(name, L"ScaleTop") == 0)   { vb6_SetScaleTop(obj,   (float)vb6_ho_variantToDouble(v)); return 1; }
    if (_wcsicmp(name, L"ScaleWidth") == 0) { vb6_SetScaleWidth(obj, (float)vb6_ho_variantToDouble(v)); return 1; }
    if (_wcsicmp(name, L"ScaleHeight") == 0){ vb6_SetScaleHeight(obj,(float)vb6_ho_variantToDouble(v)); return 1; }
    /* 账 (b748): 窗体/容器 paint 类标准属性 **写侧** —— 与读侧(uc_hostmodel_getprop.inc
     * L371-375 `BackColor`/`ForeColor` 走 vb6_GetControl*Color)同一份存储、同一权威
     * (vb6forms_ctrl.c 那对 Set/Get), 也与发码强类型路 getControlPropWriteFn 的
     * forecolor/backcolor/mousepointer/mouseicon 四条同源。此前宿主模型写侧不认这几个名字,
     * 晚绑定 `对象.BackColor = c` 只落 reportUnknown ⇒ 值不写 + UnknownMemberCount 刷屏
     * (不污染运行, 但读得到写不进)。BackColor/ForeColor/MousePointer 是纯数值属性, 直接交
     * 既有 setter(与读侧成对, 单位/换算同主)。 */
    if (_wcsicmp(name, L"BackColor") == 0)    { if (VB6_UC_OWN_SET(obj, name, v)) return 1; vb6_SetControlBackColor((void*)obj, (int)vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"ForeColor") == 0)    { if (VB6_UC_OWN_SET(obj, name, v)) return 1; vb6_SetControlForeColor((void*)obj, (int)vb6_ho_variantToLong(v)); return 1; }
    if (_wcsicmp(name, L"MousePointer") == 0) { vb6_SetMousePointer((void*)obj, (int)vb6_ho_variantToLong(v)); return 1; }
    /* 账 (b748 收下 / b750 落地): Icon / MouseIcon 是 IPictureDisp 对象属性。b748 先按
     * kTvKnown 手法显式收下(不伪造、不 reportUnknown); b750 接上 picture->handle 真写:
     * vb6_FormSetIconProp / vb6_FormSetMouseIconProp (vb6forms_picture_prop.c), 与
     * vb6_FormSetPictureProp 同一 QI-临时引用+末尾 Release 所有权。Nothing -> 清(WM_SETICON
     * NULL / vb6_SetMouseIcon NULL), 与 VB6 `Form.Icon = Nothing` 一致; 真 picture 取其 HICON。 */
    if (_wcsicmp(name, L"Icon") == 0)     { vb6_FormSetIconProp(obj, v); return 1; }
    if (_wcsicmp(name, L"MouseIcon") == 0){ vb6_FormSetMouseIconProp(obj, v); return 1; }
    /* 账 #305 第三百五十一刀: RichTextBox.RightMargin (VB6 侧缇)。
       RichEdit 的 EM_SETMARGINS 以缇计右边距; 标准 Edit 没有 VB6 这一格,
       所以只认 RICHEDIT 类。同值重写也返回 1 (与样式位那批同一口径)。 */
    if (_wcsicmp(name, L"RightMargin") == 0) {
        wchar_t rcls[64] = {0};
        GetClassNameW((HWND)obj, rcls, 63);
        if (_wcsnicmp(rcls, L"RICHEDIT", 8) == 0) {
            int32_t tw = vb6_ho_variantToLong(v);
            if (tw < 0) tw = 0;
            SendMessageW((HWND)obj, EM_SETMARGINS, EC_RIGHTMARGIN,
                         (LPARAM)(((LPARAM)tw & 0xFFFF) << 16));
            return 1;
        }
    }
    // Fix <vbeclipse> rev18: 内建成员都没命中 → 写**本 UserControl 的自有 Property**
    // (ucFolder.LeftPos = … 这类)。注意必须放在内建档之后: `Visible`/`Caption` 等同名
    // 内建属性仍是窗口层语义。
#ifndef TVS_HASLINES
#define TVS_HASLINES    0x0002
#endif
#ifndef TVS_LINESATROOT
#define TVS_LINESATROOT 0x0004
#endif
#ifndef TVS_EDITLABELS
#define TVS_EDITLABELS  0x0008
#endif
    /* 账 #305 第三百五十一刀: 原生 **TreeView** 的外观属性写。
       ShowLines / LineStyle / LabelEdit / ShowBorder -> GWL_STYLE 真样式位;
       Appearance -> GWL_EXSTYLE 的 WS_EX_CLIENTEDGE (3D 凹边);
       CheckBoxes/HotTracking/HideSelection/Indentation 转 RTL 的既有 setter,
       不再"收下不响"。Icons 走 vb6_TreeView_SetIcons: OCX 不交 HIMAGELIST,
       按命令号 GetImage/Handle 取 HICON 自建图列 (见 vb6forms_treeview.c)。 */
    {
        wchar_t cls350[64] = {0};
        GetClassNameW((HWND)obj, cls350, 63);
        if (_wcsicmp(cls350, L"SysTreeView32") == 0) {
            int32_t lv = vb6_ho_variantToLong(v);
            LONG st = GetWindowLongW((HWND)obj, GWL_STYLE);
            LONG ex = GetWindowLongW((HWND)obj, GWL_EXSTYLE);
            LONG nv = st, nex = ex;
            int handled = 0;
            if (_wcsicmp(name, L"ShowLines") == 0) {
                nv = lv ? (st | TVS_HASLINES) : (st & ~TVS_HASLINES);
                handled = 1;
            } else if (_wcsicmp(name, L"LineStyle") == 0) {
                /* 与 vb6_TreeView_SetLineStyle 同一口径: 两种取值都立 HASLINES,
                   LINESATROOT 只在非 0 时立住 (以前这里写反了)。 */
                nv = lv ? (st | TVS_HASLINES | TVS_LINESATROOT)
                        : ((st | TVS_HASLINES) & ~TVS_LINESATROOT);
                handled = 1;
            } else if (_wcsicmp(name, L"LabelEdit") == 0) {
                nv = (lv == 0) ? (st | TVS_EDITLABELS) : (st & ~TVS_EDITLABELS);
                handled = 1;
            } else if (_wcsicmp(name, L"ShowBorder") == 0) {
                nv = lv ? (st | WS_BORDER) : (st & ~WS_BORDER);
                handled = 1;
            } else if (_wcsicmp(name, L"Appearance") == 0) {
                nex = lv ? (ex | WS_EX_CLIENTEDGE) : (ex & ~WS_EX_CLIENTEDGE);
                handled = 1;
            } else if (_wcsicmp(name, L"CheckBoxes") == 0) {
                vb6_TreeView_SetCheckBoxes(obj, lv); handled = 1;
            } else if (_wcsicmp(name, L"HotTracking") == 0) {
                vb6_TreeView_SetHotTracking(obj, lv); handled = 1;
            } else if (_wcsicmp(name, L"HideSelection") == 0) {
                vb6_TreeView_SetHideSelection(obj, lv); handled = 1;
            } else if (_wcsicmp(name, L"Indentation") == 0) {
                vb6_TreeView_SetIndentation(obj, lv); handled = 1;
            } else if (_wcsicmp(name, L"Icons") == 0) {
                /* vt 9 = VT_DISPATCH / 13 = VT_UNKNOWN, 两者联合槽都是 pdispVal。 */
                void* pIcons = (v->vt == 9 || v->vt == 13) ? v->pdispVal : NULL;
                vb6_TreeView_SetIcons(obj, pIcons); handled = 1;
            }
            if (handled) {
                /* 同值重写也必须认账: 以前只在样式位有变化时 return 1,
                   `ShowLines` 值已等于当前状态就掉进 reportUnknown 误报 miss。 */
                if (nv != st) SetWindowLongW((HWND)obj, GWL_STYLE, nv);
                if (nex != ex) SetWindowLongW((HWND)obj, GWL_EXSTYLE, nex);
                if (nv != st || nex != ex) {
                    SetWindowPos((HWND)obj, NULL, 0, 0, 0, 0,
                                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER
                                 | SWP_FRAMECHANGED);
                    InvalidateRect((HWND)obj, NULL, TRUE);
                }
                return 1;
            }
            /* 树见过但本刀还没实现的名字, 先保持原样收下; Icons 刻意不在其中。 */
            static const wchar_t* const kTvKnown[] = {
                L"Sorted", L"SingleSel", L"FullRowSelect", L"Scroll", NULL };
            for (const wchar_t* const* k = kTvKnown; *k; ++k)
                if (_wcsicmp(name, *k) == 0) return 1;
        }
    }
    /* ListView.Arrange (lvwAutoLeft/lvwAutoTop): 设计期/运行期排列风格。
       KafraDesk frmPopup ShowItems 每次重建图标都写一次, 以前落进 unknown 只记 MISS。 */
    {
        wchar_t clsLv[64] = {0};
        GetClassNameW((HWND)obj, clsLv, 63);
        if (_wcsicmp(clsLv, L"SysListView32") == 0 && _wcsicmp(name, L"Arrange") == 0) {
            vb6_ListView_SetArrange(obj, vb6_ho_variantToLong(v));
            return 1;
        }
    }
    if (VB6_UC_OWN_SET(obj, name, v)) return 1;

    /* C30-10: 内置 TChart 的写面（目前只 HeaderText）。 */
#ifndef C3_RTL_NO_TEECHART
    {
        extern int32_t vb6_TChart_HostSetProp(void*, const wchar_t*, const void*);
        if (vb6_TChart_HostSetProp(obj, name, v)) return 1;
    }
#endif
    /* DataGrid 写面（Bookmark / DataSource / 列数 / 滚动条等）。 */
    {
        extern int32_t vb6_DataGrid_HostSetProp(void*, const wchar_t*, const void*);
        if (vb6_DataGrid_HostSetProp(obj, name, v)) return 1;
    }

    /* 账 #305 第二百六十二刀 (丙): 同 Call 那条 —— 不认识的属性名以前静默忽略。 */
    vb6_ho_reportUnknown(L"SetProp", name, obj);
    return 1;   // 宿主对象: 未知属性写入一律忽略
