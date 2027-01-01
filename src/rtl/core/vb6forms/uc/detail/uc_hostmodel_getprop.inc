// vb6forms_uc 拆分片段 uc_hostmodel_getprop (函数体)
// 内容 = 拆分前 vb6forms_uc.c 第 1304~1387 行，逐行未改
// 在函数体内 #include；路径一律用 basename

#ifndef TVS_HASLINES
#define TVS_HASLINES    0x0002
#endif
    obj = vb6_UC_UnwrapHost(obj);  // czUI fix: 包装器透明解包
    vb6_VARIANT* out = (vb6_VARIANT*)outV;
    if (!obj || !name) return 0;
    vb6_ho_setVariantEmpty(out);
    if (IsWindow((HWND)obj) && vb6_FormPublicGetProp(obj, name, out)) return 1;

    if (vb6_uc_isControls(obj)) {
        if (_wcsicmp(name, L"Count") == 0) { vb6_ho_setVariantLong(out, vb6_UC_ControlsCount(obj)); return 1; }
        return 1;  // 其它成员当作无值, 避免 C 崩溃
    }
    if (vb6_uc_isColl(obj)) {   // Fix 112c: RTL Collection
        if (_wcsicmp(name, L"Count") == 0) { vb6_ho_setVariantLong(out, vb6_Collection_Count(obj)); return 1; }
        /* 第一百一十三刀 (§11.95): 真机 probe112「P3 `Set v = col.NoSuchProperty`」= `v=[111] err=438`，
           本机这一格本该回 **-1**（= 成员不存在，由 vb6_ComGetPropRcv 的 `hgot < 0` 那条收口抛 438）。
           实测切不动：改成 -1 之后 Charts2020 的 GUI 格当场红（exit=438）。根因不在这一格，而在
           生成码：`With <UDT>: .Prop.Add …`（`Prop As Collection`）当前发成
              vb6_ComCall(vb6_ComGetObjectProp(_vb6_with_N->Prop, L"Prop"), L"Add", …)
           —— 多出来的一层 `ComGetObjectProp(……, L"Prop")` 拿 Collection 问它自己叫不叫 Prop。
           以前这一层被这里的宽容吞掉（接收者变 NULL，那一串 Add 全是空转），§11.95 让它报 438 之后
           就变成进程级错误。即：**这一格是那处发错误的勒索对象**（冤）—— 先把发错误修好
           （第一百一十四刀，复现器 `.temp/k113/wuc2.bas`，五行），再把这里改回 -1。 */
        /* 第一百一十四刀已把发错误修好（With-UDT 对象字段不再多解一层; `.Prop.Add args` 走
           晚绑定 ComCall; `.Prop(args)` 名字交空走默认成员）。本格照真机回 **-1**。
           谁要是再看到 Charts2020 这类 GUI 格冒 438, 先查发码侧是不是又拼出了
           `vb6_ComGetObjectProp(<字段>, L"<字段名>")` 这种「拿对象问它自己叫不叫自己」。 */
        return -1;
    }
    if (vb6_UC_IsFont(obj)) {
        /* 账 #305 第二百七十六刀: 认得就答、认不出**先报数** —— 第二百七十三刀给方法
           那一臂装的那位主人, 属性这一臂当时没跟着接 (第二百七十五刀点出的那格洞:
           靶工程 34 发 `name=hFont` 在 C3_HOST_MEMBER_MISS 名册里一条也没有)。
           行为一字不改: 认不出仍是「答了但没答」—— 出口那格早被上面的
           vb6_ho_setVariantEmpty 清零, 调用方拿到的还是同一个空值。 */
        if (vb6_ho_getFontMember(obj, name, out)) return 1;
        vb6_ho_reportUnknown(L"GetProp", name, obj);
        return 1;
    }

    /* PD-Parent 语义刀: `内层控件.Parent` 交回的是 **UserControl 对象本身**
       (真 VB6 6.00.9782 实测 `Label1.Parent Is Me` = True), 不是宿主窗口。
       对那枚对象问 `.Name`, VB6 答的是**设计器类名** ("UCProbe" = TypeName), 而不是
       实例名 ("ucP1" —— 后者是 Extender.Name / 宿主侧 `ucP1.Name` 的答案)。
       这一档必须排在下面 :35 的归一之前: 一旦实例指针被换成宿主 HWND, 这两问就再也
       分不开了 (同一个 HWND 既代表"宿主侧那枚控件"也代表"UC 对象")。
       只认**有窗**的实例 (rn->hwnd): 无窗宿主 (InvisibleAtRuntime) 的槽变量里存的
       就是实例指针, 那一路的 `.Name` 仍是 Extender 语义, 不能被本档抢走。 */
    if (_wcsicmp(name, L"Name") == 0) {
        vb6_UCRec* rn = vb6_uc_findByInstance(obj);
        if (rn && rn->hwnd && !IsWindow((HWND)obj)
            && rn->desc && rn->desc->typeName) {
            const char* cn = rn->desc->typeName;
            const char* dot = strrchr(cn, '.');
            if (dot) cn = dot + 1;
            wchar_t wn[VB6_UC_NAME_LEN];
            size_t wi = 0;
            for (; cn[wi] && wi < VB6_UC_NAME_LEN - 1; wi++)
                wn[wi] = (wchar_t)(unsigned char)cn[wi];
            wn[wi] = 0;
            vb6_ho_setVariantBstr(out, vb6_BSTR_FromStr(wn));
            return 1;
        }
    }

    // Fix <vbeclipse> rev18: UC **实例指针**归一成宿主 HWND —— 晚绑定属性读
    // (`Dim x As Variant: Set x = Controls.Item(id)` 之后 `x.LeftPos`) 传进来的是
    // `vb6_cls_X*`, 而下面整条内建链只认 HWND, 以前一律落到末尾返回 Empty。
    { void* h18 = vb6_UC_HwndOf(obj); if (h18) obj = h18; }

    /* 账 <438>: 窗体 Image —— AutoRedraw 记忆位图的 StdPicture 视图 (VB6 语义)。
       以前这一臂不存在 ⇒ `Me.Picture = Me.Image` 在 PaintPicture 之后又抛一次 438。 */
    if (_wcsicmp(name, L"Image") == 0 && IsWindow((HWND)obj)) {
        void* pImg = vb6_FormGetImagePicture(obj);
        if (pImg) { vb6_ho_setVariantObject(out, pImg); return 1; }
        return 1;
    }
    /* 账 (KafraDesk 运行期): 窗体 Picture —— 读侧与 vb6_FormSetPictureProp (setprop.inc)
       的存储成对。以前只接了写侧, `frmMain.Picture = LoadResPicture(...)` 之后再读回
       `frmMain.Picture` 抛 438。交回窗口上缓存的 IPictureDisp 视图 (新加一枚引用,
       归调用方的 VARIANT 所有)。 */
    if (_wcsicmp(name, L"Picture") == 0 && IsWindow((HWND)obj)) {
        void* pPic = vb6_GetControlPicture(obj);
        if (pPic) {
            ((IUnknown*)pPic)->lpVtbl->AddRef((IUnknown*)pPic);
            vb6_ho_setVariantObject(out, pPic);
        }
        return 1;
    }

    vb6_UCRec* r = vb6_uc_findByHwnd(obj);
    vb6_HostObjRec* h = vb6_ho_find(obj);
    /* 账 #305 第二百八十二刀: 无窗宿主 (第二百五十八刀那户 InvisibleAtRuntime) 递进来的
       接收者**就是实例指针**, 上面那两把按 hwnd 的钥匙都开不了它的门 ⇒ 以前在这一行
       `return 0` 早退, 连 :189 那位「自有 Property」出口都走不到 (实测靶工程
       `ControlEnum.hImageList` 一条都不发 —— ImageList1/2/3 全挂在无窗那一档)。
       这一档只补「认得接收者是谁」, 已有的取值一律不动: 窗口类的伪成员 (Visible/Enabled/
       Container/Parent 那些按 HWND 问的) 对无效句柄只会答 0/NULL, 与改前「答 Empty」同形。 */
    if (!r && !h && !IsWindow((HWND)obj)) {
        h = vb6_ho_findInstance(obj);
        if (h) r = vb6_uc_findByInstance(h->instance);
    }
    if (!r && !h && !IsWindow((HWND)obj)) {
        /* 账 (438 语义刀续): UC 的 Public Function 无参取值 —— 必须排在下面那句
           “认不出接收者就 return 0” 之前。实测 PhotoDemon 启动：
             Main.bas:553 Zoom.PopulateZoomDropdown FormMain.MainCanvas(0).GetZoomDropDownReference
           pdCanvas.ctl:971 `Public Function GetZoomDropDownReference() As pdDropDown`。
           本文件以前只查 Property 表，方法只由 Call 站查 ⇒ 值语境落 438。
           口径与 Call 站同一个出口 (vb6_UC_OwnMethodCall)，未命中照旧走下面三条。 */
        if (vb6_UC_OwnMethodCall(obj, name, 0, NULL, out)) return 1;
    }
    if (!r && !h && !IsWindow((HWND)obj)) return 0;

    int32_t scaleMode = r ? (r->desc ? r->desc->scaleMode : 1) : 1;

    if (_wcsicmp(name, L"hwnd") == 0 || _wcsicmp(name, L"hWnd") == 0) {
        /* b990: 句柄走指针宽 VT_I8 (x64), 不许截成 int32。 */
        vb6_ho_setVariantLongPtr(out, obj); return 1;
    }
    /* 账 #271: `hWndUserControl` 是 Krool/ComCtls 那一族 UserControl 的**通行属性**
       (Animation/CheckBoxW/ComboBoxW/CommandButtonW … 每个 .ctl 都写
       `Public Property Get hWndUserControl() As LongPtr: hWndUserControl = UserControl.hWnd`)。
       CoolBar.ctl:2028 用「先问它、问不到(Err)再问 .hWnd」来区分 UC 与内建控件:
         Handle = GetWindowFromObject(Value.Object)
         If Handle = NULL_PTR Then
             On Error Resume Next: Handle = Value.hWndUserControl
             If Err.Number <> 0 Then Handle = Value.hWnd
         …  If ControlIsValid(Value) = True And Handle <> NULL_PTR Then … Else Err.Raise 380
       本 RTL 的宿主模型对**认不得的成员一律交 Empty 且不报错** (刻意如此, 见文件末尾),
       于是 `Value.hWndUserControl` 不报错 ⇒ `Err.Number = 0` ⇒ 不会退到 `.hWnd`
       ⇒ Handle 停在 0 ⇒ 第二十六层的 `Err.Raise 380`。
       VB6 里 `UserControl.hWnd` 与本模型的 `hWnd` 是**同一个窗口**, 这里按同一口径
       交回 obj 即可 (对 UC 与非 UC 控件都一样 ⇒ 与 VB6 那条 fallback 殊途同归)。 */
    if (_wcsicmp(name, L"hWndUserControl") == 0) {
        vb6_ho_setVariantLongPtr(out, obj); return 1;
    }
    if (_wcsicmp(name, L"Name") == 0) {
        vb6_ho_setVariantBstr(out, vb6_BSTR_FromStr(h && h->name[0] ? h->name : (r && r->ctrlName[0] ? r->ctrlName : L"")));
        return 1;
    }
    if (_wcsicmp(name, L"Index") == 0) {
        vb6_ho_setVariantLong(out, h ? h->index : (r ? r->index : -1)); return 1;
    }
    /* 账 #305 第三百五十一刀: Tag 与写侧同一份存储 (VB6_Tag 窗口属性),
       所以晚绑定读、cgen 直接读 (`控件.Tag`) 得到的是同一个串。 */
    if (_wcsicmp(name, L"Tag") == 0) {
        vb6_ho_setVariantBstr(out, vb6_GetControlTag(obj)); return 1;
    }
    if (_wcsicmp(name, L"ScaleMode") == 0) { vb6_ho_setVariantLong(out, scaleMode); return 1; }
    if (_wcsicmp(name, L"BorderStyle") == 0) { vb6_ho_setVariantLong(out, vb6_GetBorderStyle(obj)); return 1; }
    /* 账 #247: Left/Top/Width/Height 在这一层**没有第二份实现** —— 读写都问
       vb6forms_ctrl.c 那四个出口 (容器 ScaleMode 的单位 + VB 侧读数缓存)。
       以前这一支自己量窗口矩形 + 硬编码缇, 于是同一句
       `对象.Width = 7222` 走发码 (vb6_SetControlWidth: 存下 7222) 与走 IDispatch
       (宿主模型: 换算到像素就丢, 且不存) 给两种答案 —— 探针实测两条路都读回 7215。 */
    if (_wcsicmp(name, L"Left") == 0)   { vb6_ho_setVariantLong(out, vb6_GetControlLeft(obj));  return 1; }
    if (_wcsicmp(name, L"Top") == 0)    { vb6_ho_setVariantLong(out, vb6_GetControlTop(obj));   return 1; }
    if (_wcsicmp(name, L"Width") == 0)  { vb6_ho_setVariantLong(out, vb6_GetControlWidth(obj)); return 1; }
    if (_wcsicmp(name, L"Height") == 0) { vb6_ho_setVariantLong(out, vb6_GetControlHeight(obj)); return 1; }
    /* 账 (b734 第三十三刀): 窗体标准属性 **ScaleWidth / ScaleHeight** —— 晚绑定**读**这一门。
     *
     * 改前这一臂是**另一套实现**: `vb6_ho_clientTwips` (恒按缇量客户区) + scaleMode==3
     * 时再折像素 ⇒ 答 Long。两个坏处:
     *   ① **型别**: VB6 里 ScaleWidth / ScaleHeight 是 **Single** (同族的 ScaleLeft /
     *      ScaleTop 也是), 晚绑定答 Long ⇒ 同一个事实两个答复;
     *   ② **值源**: 客户区缇 与发码侧那一路 (`vb6_GetScaleWidth` / `vb6_GetScaleHeight`)
     *      不是同一处权威 ⇒ 挂了 vbUser 用户坐标系 (`Me.Scale 10,20,100,100`) 之后,
     *      两路给**不同的数** (那一路答 90 / 80, 这一路答客户区缇)。
     *
     * 本刀把值源换成与强类型那一路**同一处**权威, 型别答 **Single**
     * (`vb6_ho_setVariantSingle`), 与 VB6 对齐 (b733 §四 同一族的纪律)。
     *
     * 写侧**刻意不接** (见 uc_hostmodel_setprop.inc): VB6 里这两枚是运行时只读属性,
     * RTL 侧也确实没有 setter ⇒ 不摆一个假的 setter (账 #305: 「没接」与「接错」症状不同)。 */
    if (_wcsicmp(name, L"ScaleWidth") == 0)  { vb6_ho_setVariantSingle(out, vb6_GetScaleWidth(obj));  return 1; }
    if (_wcsicmp(name, L"ScaleHeight") == 0) { vb6_ho_setVariantSingle(out, vb6_GetScaleHeight(obj)); return 1; }
    // Fix <vbeclipse>: `Visible` 必须读**自身 WS_VISIBLE 位**, 不能用 IsWindowVisible。
    // IsWindowVisible 是 Win32 的**链式**语义 —— 自身可见但任一祖先不可见就返回 0。
    // 而 VB6 的 `对象.Visible` 只反映该对象自身的 Visible 属性, 与祖先无关。
    // 混用会让停靠面板全空: ucFolder.ViewArea_Resize 里
    // `If View.View.Visible Then View.View.Move ...` 是布局的唯一驱动, 而它
    // 全部发生在 frmMain Form_Load 期间 —— 那时 frmMain 自己还没 ShowWindow,
    // 链上层层 IsWindowVisible=0 ⇒ Move 永不执行 ⇒ 视图窗体停在 0x0。
    // (实测 play78: [VR] enter x32, 每轮每项 vis=0; 同轮 [ST] 显示
    //  ShowView 已把视图 style 由 460B0040 写成 560B0040, WS_VISIBLE=1。)
    // 顺带这也修了拖动/最小化期间的误判: 祖先临时隐藏时对象自身 Visible 不变。
    if (_wcsicmp(name, L"Visible") == 0)  {
        LONG st = GetWindowLongW((HWND)obj, GWL_STYLE);
        vb6_ho_setVariantLong(out, (st & WS_VISIBLE) ? -1 : 0); return 1;
    }
    if (_wcsicmp(name, L"Enabled") == 0)  { vb6_ho_setVariantLong(out, IsWindowEnabled((HWND)obj) ? -1 : 0); return 1; }
    /* 账 (b727): 窗体标准属性 **WindowState** —— 宿主模型这一格以前没有这一臂。
     *
     * 发码侧早就有它 (src/common/form_pseudo.hpp 的 kFormPseudoRows: windowstate →
     * vb6_GetWindowState, formOnly), 所以**强类型**的读 (`FormMain.WindowState`) 一直
     * 答得对; 缺的是**晚绑定**那一路 —— 宿主模型 (IDispatch/Object) 不认这个名字 ⇒
     * 落到末尾 vb6_ho_report438 ⇒ 抛 VB6 原生 438。
     *
     * 那一格为什么会在 PhotoDemon 上当真: `pdWindowManager.SaveWindowLocation(ByRef
     * frmReference As Form, …)` 的实参是 `UserControl.Parent` —— 那是 **As Object**
     * ⇒ 形参在运行期拿到的是 Object ⇒ `frmReference.WindowState` 走晚绑定 ⇒ 438。
     * (pdCommandBarMini.ctl:240 的 `g_WindowManager.SaveWindowLocation UserControl.Parent,
     * False` 就是那一发。) 而 pdCommandBarMini.HandleOKButton 的 `On Error GoTo
     * ParentUnloadedAlready` 在 .ctl:255 —— **在第 240 行那发之后** ⇒ 报错时本过程的
     * 闸还没开 ⇒ 按 VB6 语义错误外传 ⇒ 跨出模态消息循环 ⇒ 那次冒烟就死在这里。
     *
     * 读侧的权威与发码侧同一处: vb6_GetWindowState (WINDOWPLACEMENT 的 showCmd:
     * 0=vbNormal / 1=vbMinimized / 2=vbMaximized)。 */
    if (_wcsicmp(name, L"WindowState") == 0) { vb6_ho_setVariantLong(out, vb6_GetWindowState(obj)); return 1; }
    /* 账 (b733): 窗体标准属性 **ScaleLeft / ScaleTop / CurrentX / CurrentY / DrawWidth**
     * —— b727 补完 WindowState 之后**亲手挂下**的那 5 枚 (handoff b727 §八 与 b732 §九 都点了名)。
     *
     * 这 5 枚的 **RTL 实现早就在**: vb6forms_widget.c 的 vb6_GetScaleLeft / vb6_GetScaleTop、
     * vb6forms_widget_prop.c 的 vb6_Get/SetCurrentX / vb6_Get/SetCurrentY、
     * vb6forms_draw.c 的 vb6_Form_DrawGetWidth / vb6_Form_DrawSetWidth;
     * 发码侧也早就在 src/common/form_pseudo.hpp 的 kFormPseudoRows 里登记 (formOnly 段)
     * ⇒ **强类型**的读 (`FormMain.ScaleLeft`) 一直答得对。
     * 缺的是**晚绑定**这一路 —— 宿主模型不认这些名字 ⇒ 落到末尾 vb6_ho_report438
     * ⇒ 抛 VB6 原生 438。
     *
     * 那枚 438 在 PD 现场真出现过 (b728 探针读数: site=GetProp name="ScaleLeft"
     * cls=VB6_Form_Form2) —— b727 §八 明确写下「这五个晚绑定读一样会抛 438
     * ⇒ **同一族的崩随时可能再出现**」。b732 之后 438 不再直接杀死宿主进程
     * (交回宿主让应用继续), 但**功能仍然缺** —— 读到的是 438 而不是那个数。
     *
     * 读侧的权威与发码侧**同一处** (kFormPseudoRows 那 5 行的 readFn), 照 b727
     * 那一枚的先例: 宿主模型不另摆一套实现。
     *   DrawWidth 的 RTL 出口是 int32_t ⇒ 答 Long;
     *   CurrentX / CurrentY 的 RTL 出口是 float ⇒ 答 **Single** (VT_R4),
     *   与强类型那一路同型 (否则同一个事实两个答复);
     *   ScaleLeft / ScaleTop 的出口在 b735 翻成 float ⇒ 也答 **Single** (VB6 里它们是 Single)。 */
    /* 账 (b735 第三十四刀): ScaleLeft / ScaleTop 的**出口型别**从 int32_t 翻成 float
     * (vb6forms_widget.c / vb6forms_prop_form.h) ⇒ 强类型那一路 (`vb6_VariantFromValue`
     * 按 C 类型分派) 装进 Variant 已是 Single ⇒ 晚绑定这一臂必须**同档**, 否则同一个
     * 事实两个答复 (b733 §四 同一族的纪律, b734 同款)。
     * 权威**本来就是**同一处 (vb6_GetScaleLeft / vb6_GetScaleTop —— 与强类型那一路同款),
     * 值也早就是同一个数 ⇒ 本刀只改**型别**, 不改值。 */
    if (_wcsicmp(name, L"ScaleLeft") == 0) { vb6_ho_setVariantSingle(out, vb6_GetScaleLeft(obj)); return 1; }
    if (_wcsicmp(name, L"ScaleTop") == 0)  { vb6_ho_setVariantSingle(out, vb6_GetScaleTop(obj));  return 1; }
    if (_wcsicmp(name, L"CurrentX") == 0)  { vb6_ho_setVariantSingle(out, vb6_GetCurrentX(obj)); return 1; }
    if (_wcsicmp(name, L"CurrentY") == 0)  { vb6_ho_setVariantSingle(out, vb6_GetCurrentY(obj)); return 1; }
    if (_wcsicmp(name, L"DrawWidth") == 0) { vb6_ho_setVariantLong(out, vb6_Form_DrawGetWidth(obj)); return 1; }
    /* 账 #305 第三百五十一刀: TreeView / RichTextBox 的读侧与写侧同问**窗口本身**。
       ShowLines / ShowBorder 读 GWL_STYLE 的位, Appearance 读 GWL_EXSTYLE 的
       WS_EX_CLIENTEDGE, RightMargin 读 EM_GETMARGINS —— 不另存第二份表,
       所以"读回对"就等于"窗口真变成那样", 不是表里自洽。 */
    {
        wchar_t cls351[64] = {0};
        GetClassNameW((HWND)obj, cls351, 63);
        if (_wcsicmp(cls351, L"SysTreeView32") == 0) {
            LONG st351 = GetWindowLongW((HWND)obj, GWL_STYLE);
            LONG ex351 = GetWindowLongW((HWND)obj, GWL_EXSTYLE);
            if (_wcsicmp(name, L"ShowLines") == 0) {
                vb6_ho_setVariantLong(out, (st351 & TVS_HASLINES) ? -1 : 0); return 1;
            }
            if (_wcsicmp(name, L"ShowBorder") == 0) {
                vb6_ho_setVariantLong(out, (st351 & WS_BORDER) ? -1 : 0); return 1;
            }
            if (_wcsicmp(name, L"Appearance") == 0) {
                vb6_ho_setVariantLong(out, (ex351 & WS_EX_CLIENTEDGE) ? 1 : 0); return 1;
            }
        }
        if (_wcsicmp(name, L"RightMargin") == 0 &&
            _wcsnicmp(cls351, L"RICHEDIT", 8) == 0) {
            LRESULT mg = SendMessageW((HWND)obj, EM_GETMARGINS, 0, 0);
            vb6_ho_setVariantLong(out, (int32_t)((mg >> 16) & 0xFFFF)); return 1;
        }
    }
    if (_wcsicmp(name, L"hDC") == 0)      { vb6_ho_setVariantLongPtr(out, (void*)GetDC((HWND)obj)); return 1; }
    /* ListView.Arrange 读侧与 setprop.inc 的写侧成对。 */
    if (_wcsicmp(name, L"Arrange") == 0 && IsWindow((HWND)obj)) {
        wchar_t clsLvG[64] = {0};
        GetClassNameW((HWND)obj, clsLvG, 63);
        if (_wcsicmp(clsLvG, L"SysListView32") == 0) {
            vb6_ho_setVariantLong(out, vb6_ListView_GetArrange(obj));
            return 1;
        }
    }
    /* KafraDesk 运行期验收 (frmTray.Form_Load: `.hIcon = Me.Icon`):
       窗体 Icon 读侧取 WM_SETICON 挂在窗口上的大/小图标句柄 (frm 的 WM_CREATE 已由
       vb6_frx_icon_<Form> 装好), 退一步问窗口类的 GCLP_HICON。以前宿主模型不认
       Icon ⇒ 晚绑定 GetProp 落 C3_HOST_438 ⇒ 未捕获错误 438 终止启动。 */
    if (_wcsicmp(name, L"Icon") == 0) {
        HICON vb6_iconH = (HICON)SendMessageW((HWND)obj, WM_GETICON, ICON_BIG, 0);
        if (!vb6_iconH) vb6_iconH = (HICON)SendMessageW((HWND)obj, WM_GETICON, ICON_SMALL, 0);
        if (!vb6_iconH) vb6_iconH = (HICON)GetClassLongPtrW((HWND)obj, GCLP_HICON);
        vb6_ho_setVariantLongPtr(out, (void*)vb6_iconH);
        return 1;
    }
    /* 账 #254: VB6 的 `Form.Count` = 这枚窗体上的子控件枚数，与 `Controls.Count` 同一件事，
       所以数法转调集合那一条出口，不在这里填常数。以前这一档硬填 0 —— #250 把 Controls
       集合接通之后 Charts 的 ClsResizer 第一次有了流量，它 `ReDim Rects(oForm.Count - 1)`
       铺出来的格子是空的，`For Each` 第一格写 `Rects(0)` 就是错误 9（下标越界），
       启动期整个进程退出（CI 把它报成「窗口 5s 内没出现」）。 */
    if (_wcsicmp(name, L"Count") == 0)    { vb6_ho_setVariantLong(out, vb6_UC_ControlsCountOf(obj)); return 1; }
    /* 账 #257: ParentControls = **容器**的控件集合 —— 不是本 UserControl 自己的子控件。
       ComCtlsDemo 里的用法全是 UC 去**父容器**上枚举兄弟控件(找 ImageList / 判可停靠):
         CheckBoxW.ctl:1267  For Each ControlEnum In UserControl.ParentControls
         CoolBar.ctl:689     If UserControl.ParentControls.Count = 0 Then CoolBarAlignable = False
       所以取样口径必须与下面 `Container` / `Parent` 那一档**同一条关系**(GetParent),
       否则「oCtrl 属于 X.Controls」与「oCtrl.Container = X」会给出两套互相矛盾的答案。
       ComCtlsDemo StatusBar UC 初始化时读它拿到 NULL ⇒ 宿主初始化中断
       ⇒ MainForm.Show 静默失败(CI 报「窗口 5s 内没出现」)。
       顶层窗体自己没有父 ⇒ 交回空值, 与 Container 那一档同口径。 */
    if (_wcsicmp(name, L"ParentControls") == 0) {
        void* pcHost = (void*)GetParent((HWND)obj);
        if (!pcHost) { vb6_ho_setVariantEmpty(out); return 1; }
        vb6_UCControls* cpc = vb6_uc_newControls(pcHost);
        vb6_ho_setVariantObject(out, cpc); return 1;
    }
    /* 账 #305 第三百四十三刀: MDIForm 的 ActiveForm —— MDI 活动子窗体 (对象)。
     * GUISample 的 CommandBars_Update/Execute 每一发都问它 (Is Nothing /
     * TypeName / .rtfText 链), 此前宿主模型不认 => Empty 刷屏 (C3_HOST_MEMBER_MISS
     * 上千发) 且 `fMainForm.ActiveForm.RefreshColors` 永远空转。口径:
     *   接收者是登记过的**窗体** 且挂了 MDI client => WM_MDIGETACTIVE 的子窗体 HWND;
     *   没有 MDI client (普通窗体) => Empty (VB6 里 ActiveForm 只在 MDIForm 上有)。
     * 交对象走 #250 立的唯一出口 vb6_ho_setVariantObject (HWND 由宿主模型认得)。 */
    if (_wcsicmp(name, L"ActiveForm") == 0) {
        if (h && h->isForm) {
            HWND hClient = (HWND)vb6_GetMDIClient(obj);
            if (hClient) {
                HWND hChild = (HWND)SendMessageW(hClient, WM_MDIGETACTIVE, 0, 0);
                if (hChild && IsWindow(hChild)) {
                    vb6_ho_setVariantObject(out, (void*)hChild); return 1;
                }
            }
            vb6_ho_setVariantEmpty(out); return 1;
        }
    }
    if (_wcsicmp(name, L"Controls") == 0) {
        /* 账 #250: 这一档以前用的是 setVariantDispatch —— 那一枚**刻意**只交 Empty
           (让字体代理那一路继续走 Nothing 分支, 见 uc_hostmodel.c 的注释)。
           rev14 给"真交对象"另立了出口 setVariantObject, 但只把 `Item` / `Add` 两个
           调用点改过去, `Controls` 这一档漏了 ⇒ 上层拿到 NULL, 下游三条
           (Controls.Count / Item / For Each，都在 vb6com_foreach.c 里备好了集合分支)
           一条也进不去: 实测窗体上 `Me.Controls.Count`=0、`For Each` 零条,
           Charts 的 ClsResizer (`For Each oCtrl In oForm.Controls`) 因此静默不做。
           释放侧安全: 集合指针由 vb6_Host_IsHostObject 认得, 且 vb6_ComIsDispatchable
           守卫不会对它调 Release —— 与 Item 那一档同一个口径。 */
        vb6_UCControls* c = vb6_uc_newControls(obj);
        vb6_ho_setVariantObject(out, c); return 1;
    }
    /* 账 #257: `Container` / `Parent` 这一档以前**压根没有** ⇒ `oCtrl.Container` 交回空值，
       `oCtrl.Container.Name` 交回空串。实测（探针 probe255 模式 P）Charts 的 ClsResizer
       保存循环第一句 `If oCtrl.Container.Name = oForm.Name Then` 因此靠「空 = 空」真空通过
       （窗体自己的 `.Name` 也是空，两边一起才是那个假通过；名字那一半在同一批补）。
       口径**不是新决定**：容器成员资格在 uc_controls.c 的 `vb6_uc_collectChildren` 里本来
       就是「GetParent(控件) == 容器」，这一档问同一条关系 ⇒ 「oCtrl.Container.Name = X.Name」
       与「oCtrl 属于 X.Controls」从此是同一件事，不会两套答案互相矛盾（PictureBox 有自己的
       Controls 集合、里面的 Label 不在窗体集合里，实测 n=5，与此口径一致）。
       交对象走 #250 立的那条唯一出口 `vb6_ho_setVariantObject`，不开第二份；
       顶层窗体自己没有父 ⇒ 交回空值（VB6 里 Form 无 Container）。
       另一层同名答案记下：`vb6forms_axcontainer.c:195` 那档是 OCX 扩展器对象（自己一套
       合成 IDispatch，记录里只有 hwndForm），问的不是这一条链，本刀刻意不动它。 */
    if (_wcsicmp(name, L"Container") == 0) {
        void* parentHwnd = (void*)GetParent((HWND)obj);
        if (!parentHwnd) { vb6_ho_setVariantEmpty(out); return 1; }
        /* 账 #271: **父是 UserControl** 时, VB6 的 Container 交回的是**该 UserControl
           的 Extender**, 不是宿主窗口 —— 这条「同一性」在 VB6 里是真的, 而且是
           Krool/NewTab 那一族控件唯一的"这个控件确实摆在我身上"判据:
             ComCtlsDemo CoolBar.ctl:3173 `Set Container = Control.Container`
                 → `CBool(Err.Number = 0 And Not Control Is Extender And Container Is Extender)`
             NewTab ctlNewTab.ctl:12401 `If iContainer_Prev.Container Is UserControl.Extender Then`
           以前一律交回父窗口 HWND ⇒ 上面两处的 `Is Extender` **恒假** ⇒
           CoolBar 的 ControlIsValid 永远 False ⇒ `Err.Raise 380`
           (ComCtlsDemo 启动即未处理错误 380 退出, 验收位"窗口 5s 内出现"因此红)。
           父是**窗体**时维持原口径 —— Charts ClsResizer 的
           `oCtrl.Container.Name = oForm.Name` 问的就是那一档 (Extender 没有 Name)。 */
        if (vb6_uc_findByHwnd(parentHwnd)) {
            vb6_ho_setVariantObject(out, (void*)&vb6_UserControl_Extender);
            return 1;
        }
        vb6_ho_setVariantObject(out, parentHwnd); return 1;
    }
    /* PD-Parent 语义刀 (真 VB6 6.00.9782 探针钉死, 与"直接父容器"的直觉相反):
         · 普通控件 / 容器控件 / UC Extender 的 `Parent` 一律是**顶层窗体** ——
           摆在 Frame1 里的 Command1, `Command1.Parent.Name` = "Form1"
           (`Command1.Parent Is Frame1` = False), PictureBox 里的控件同理;
           "直接父容器"那一问在 VB6 里叫 **Container**, 是上面那一臂。
         · UserControl **内层控件**的 `Parent` 是**该 UserControl 对象本身** ——
           `Label1.Parent Is Me` = True, `.Name` = 设计器类名 ("UCProbe")。
           所以这里先问"父窗口是不是一枚 UC 宿主": 是就交 `r->me`;
           否则一律交顶层窗体 (GA_ROOT), 不是 GetParent 的那一格。
         · 窗体自己没有 Parent ⇒ Nothing (VB6: `Form1.Parent` 抛 91, 即 Nothing)。
       交对象仍走 #250 立的那条唯一出口; `Is Me` 那头拿到的就是 `r->me` 本身
       (vb6_ComObjectUnbox 对非包装器原样交回)。 */
    if (_wcsicmp(name, L"Parent") == 0) {
        if (h && h->isForm) { vb6_ho_setVariantEmpty(out); return 1; }
        if (!IsWindow((HWND)obj)) { vb6_ho_setVariantEmpty(out); return 1; }
        HWND parentW = GetParent((HWND)obj);
        if (!parentW) { vb6_ho_setVariantEmpty(out); return 1; }
        vb6_UCRec* rp = vb6_uc_findByHwnd((void*)parentW);
        if (rp && rp->me) { vb6_ho_setVariantObject(out, rp->me); return 1; }
        HWND rootW = GetAncestor((HWND)obj, GA_ROOT);
        vb6_ho_setVariantObject(out, (void*)(rootW ? rootW : parentW));
        return 1;
    }
    /* PD-Parent 语义刀: `Parent.BackColor` / `Parent.ForeColor` (以及任何宿主对象
       的这两档) —— VB6 的对象属性面里它们一直都在, 而宿主模型以前不认 ⇒ 438。
       与 cgen 直发路径共用同一份存储 (vb6forms_ctrl.c 那一对出入口), 不另立第二份。 */
    if (_wcsicmp(name, L"BackColor") == 0) {
        vb6_ho_setVariantLong(out, vb6_GetControlBackColor(obj)); return 1;
    }
    if (_wcsicmp(name, L"ForeColor") == 0) {
        vb6_ho_setVariantLong(out, vb6_GetControlForeColor(obj)); return 1;
    }
    if (_wcsicmp(name, L"Caption") == 0 || _wcsicmp(name, L"Text") == 0) {
        // Fix 190: 窗口层是 Unicode —— 必须 GetWindowTextW。旧代码用 GetWindowTextA
        // 再逐字节提升为 wchar_t (= 按 Latin-1 解码 ACP 字节), 中文读回来就是乱码,
        // UserControl 里 `Parent.Caption` 一类的读取全受影响。
        /* 账 b951: TabDlg.SSTab 的 `.Caption` = **当前页的标签文字** (TABCTL32 语义),
           不是窗口标题。SSTab 复刻是 SysTabControl32 且窗口文本恒为空 ⇒ 以前
           `Me.SSTab1.Caption` 晚绑定读回 ""，frmXTSZ 切页后 txtXM 与 addLIST 的
           项目键全成空串、下方列表清空。答案与强类型 `TabCaption(i)` 同一处权威
           (vb6_SSTab_GetTabCaption; 返回新 BSTR，交给 setVariantBstr 接管)。 */
        if (_wcsicmp(name, L"Caption") == 0) {
            wchar_t clsCap[64] = {0};
            GetClassNameW((HWND)obj, clsCap, 63);
            if (_wcsicmp(clsCap, L"SysTabControl32") == 0) {
                BSTR cap = (BSTR)vb6_SSTab_GetTabCaption(obj, vb6_SSTab_GetTab(obj));
                vb6_ho_setVariantBstr(out, cap ? cap : SysAllocString(L""));
                return 1;
            }
        }
        wchar_t wbuf[512] = {0};
        GetWindowTextW((HWND)obj, wbuf, 511);
        vb6_ho_setVariantBstr(out, vb6_BSTR_FromStr(wbuf)); return 1;
    }
    /* 第362刀: Button/CheckBox/OptionButton 的 **Style** 属性 (0=Standard, 1=Graphical)。
       SetupVisualStylesFixes 遍历控件时晚绑定读 `.Style`——以前落 438。
       答案与强类型路径同一主人 (vb6_GetButtonStyle / vb6forms_widget_prop.c)。 */
    if (_wcsicmp(name, L"Style") == 0) {
        vb6_ho_setVariantLong(out, vb6_GetButtonStyle(obj)); return 1;
    }
    /* 第三百六十一刀: 交叉窗体读字体标量 —— `Form2.Label1.FontSize` 以前整条落 438。
       探针 `.temp/probe_fontx/f2`（Form1 里 `Load Form2` 后读 `Form2.Label1.FontSize`）:
         `[C3_HOST_438 #1] site=GetProp name="FontSize" obj=0016052C isWin=1 cls=Static parent=VB6_Form_Form2`
       宿主 GetProp 表里只有 `Font` 对象那一档, 没有这四+两个标量 ⇒ 调用方当“没这个成员”。
       答案与静态路径 (`ctl.FontSize`) 是同一批主人 (vb6_GetControlFont*), 不另立第二份。 */
    if (_wcsicmp(name, L"FontSize") == 0 || _wcsicmp(name, L"FontName") == 0
        || _wcsicmp(name, L"FontBold") == 0 || _wcsicmp(name, L"FontItalic") == 0
        || _wcsicmp(name, L"FontUnderline") == 0 || _wcsicmp(name, L"FontStrikethrough") == 0) {
        void* win = IsWindow((HWND)obj) ? obj : (h ? h->hwnd : NULL);
        if (!win) { vb6_ho_setVariantEmpty(out); return 1; }
        if (_wcsicmp(name, L"FontSize") == 0) {
            vb6_ho_setVariantDouble(out, (double)vb6_GetControlFontSize(win)); return 1;
        }
        if (_wcsicmp(name, L"FontName") == 0) {
            /* 这位主人交回的是一枚**新** BSTR (uc_controls.c 的 SyncFromOwner 直接接管并
               在替换时 SysFreeString 旧的), 所以所有权随 Variant 交出去。 */
            BSTR nm = (BSTR)vb6_GetControlFontName(win);
            if (nm) { vb6_ho_setVariantBstr(out, nm); return 1; }
            vb6_ho_setVariantEmpty(out); return 1;
        }
        {
            int32_t v = (_wcsicmp(name, L"FontBold") == 0)          ? vb6_GetControlFontBold(win)
                      : (_wcsicmp(name, L"FontItalic") == 0)        ? vb6_GetControlFontItalic(win)
                      : (_wcsicmp(name, L"FontUnderline") == 0)     ? vb6_GetControlFontUnderline(win)
                      :                                               vb6_GetControlFontStrikethrough(win);
            vb6_ho_setVariantBool(out, v);
            return 1;
        }
    }
    // 字体属性 (Font / TitleFont / *Font) → 返回 Font 代理
    {
        size_t ln = wcslen(name);
        if (_wcsicmp(name, L"Font") == 0 ||
            (ln > 4 && _wcsicmp(name + ln - 4, L"Font") == 0)) {
            /* 第一百一十六刀 (§11.98): 这一格以前走 vb6_ho_setVariantDispatch ⇒ 恒 Empty
               (那个出口的契约是「交 Empty 走 Nothing 分支」, 防 VariantClear 对伪对象调
               Release)。于是 `CallByName(oCtrl, "Font", VbGet).Size` 的接收者是 NULL。
               字体代理与 Controls.Item 那族一样是**宿主伪对象**: 交 VT_DISPATCH 裸指针是
               安全的 —— vb6_ReleaseObject / vb6_ComAddRefDispatch 只用
               vb6_ComIsDispatchable 判据, 首字段是 BSTR 的伪对象一律跳过。
               第一百一十七刀 (§11.99): 不再现造一枚默认档孤儿 —— 每个宿主对象只发一枚
               (存在登记记录的 fontProxy), owner 交给 vb6_Get/SetControlFont* 那六位主人:
               读回控件设计期字号, 写回落盘到窗口。
               见 uc_controls.c 的 vb6_UC_NewFontForWindow / FontSyncFromOwner / FontCommit。 */
            if (h) {
                if (!h->fontProxy) {
                    void* win = IsWindow((HWND)obj) ? obj : h->hwnd;
                    h->fontProxy = win ? vb6_UC_NewFontForWindow(win) : vb6_UC_NewFont();
                }
                if (h->fontProxy) { vb6_ho_setVariantObject(out, h->fontProxy); return 1; }
            }
            {   /* 没有登记记录的裸窗口：照旧答一枚（没有挂载点就不缓存） */
                void* win = IsWindow((HWND)obj) ? obj : NULL;
                void* fp = win ? vb6_UC_NewFontForWindow(win) : vb6_UC_NewFont();
                if (fp) { vb6_ho_setVariantObject(out, fp); return 1; }
            }
        }
    }
    // Fix <vbeclipse> rev18: 内建成员都没命中 → 试**本 UserControl 的自有 Property**
    // (ucFolder.LeftPos/TopPos/RightPos/BottomPos 这类)。cgen 为每个 .ctl 发的
    // vb6_UcPropDesc 表就是为这一档准备的 —— 没有它, ucPerspective.Refresh 的
    // `l_ucFolder.Move .LeftPos, .TopPos, …` 会读到 0, 停靠区就摆不出来。
    if (vb6_UC_OwnPropGet(obj, name, out)) return 1;
    /* 账 #305 第293刀: 递进来的常常是**宿主包装器** 或句柄, 不是 .ctl 实例本身;
       自有属性表 (vb6_UcPropDesc) 是按实例查的 ⇒ 再用记录里的实例试一次。
       实测 (ComCtlsDemo 下拉图标): `ControlEnum.hImageList` 两把钥匙都开不了门,
       一路答 Empty ⇒ CBEM_SETIMAGELIST 收 0, 条目有字无图。 */
    if (r && r->me && r->me != obj && vb6_UC_OwnPropGet(r->me, name, out)) return 1;

    /* 账 (438 语义刀): 不认识的属性名以前静默答 Empty (return 1) —— 调用方
       (vb6_ComGetPropRcv 的宿主分支) 分不出「认得但没值」与「根本没有这个成员」,
       于是 VB6 里该抛 438 的 `frmDocument.rtfText` 变成一条 Empty, 再让链上的
       `.SelLength` 落成 [C3_LATEBIND_MISS] (GUISample 实测 274 条噪声)。
       这里改答 **-1 = 成员不存在**: 宿主模型的出口按 VB6 语义抛 error 438, 由
       `On Error Resume Next` 吞掉。已知成员仍走上面的 return 1 (行为不变)。 */
    /* 账 #305 第65刀: 交叉窗体读 ListBox/ComboBox 的列表标量 —— `frmMain.lstEffect.ListIndex`
       (AnimationForm frmTest.Form_Load/Form_Unload) 此前宿主 GetProp 表没有这三枚 ⇒ 438。
       答案与强类型路径同一批主人 (vb6_GetListIndex / vb6_GetListCount / vb6_GetNewIndex),
       只对 ListBox/ComboBox 窗口认 (别的控件问 ListIndex 仍按 VB6 抛 438)。 */
    {
        wchar_t clsLstN[64] = {0};
        if (IsWindow((HWND)obj)) GetClassNameW((HWND)obj, clsLstN, 63);
        if (_wcsicmp(clsLstN, L"ListBox") == 0 || _wcsicmp(clsLstN, L"ComboBox") == 0) {
            if (_wcsicmp(name, L"ListIndex") == 0) { vb6_ho_setVariantLong(out, vb6_GetListIndex(obj)); return 1; }
            if (_wcsicmp(name, L"ListCount") == 0) { vb6_ho_setVariantLong(out, vb6_GetListCount(obj)); return 1; }
            if (_wcsicmp(name, L"NewIndex") == 0)  { vb6_ho_setVariantLong(out, vb6_GetNewIndex(obj)); return 1; }
        }
    }
    /* C30-10: 内置 TChart 的成员面（Series 集合 / Series / AddSeries）。
       认不出返回 0 ⇒ 继续往下走原来的 438 分支，别的控件行为不变。 */
#ifndef C3_RTL_NO_TEECHART
    {
        extern int32_t vb6_TChart_HostGetProp(void*, const wchar_t*, void*);
        if (vb6_TChart_HostGetProp(obj, name, out)) return 1;
    }
#endif
    /* DataGrid 的成员面（Columns / SelBookmarks / Bookmark / VisibleRows / 数据源绑定）。 */
    {
        extern int32_t vb6_DataGrid_HostGetProp(void*, const wchar_t*, void*);
        if (vb6_DataGrid_HostGetProp(obj, name, out)) return 1;
    }
    /* 账 (438 语义刀续): UC 的 **Public Function 无参取值**。VB6 里 `ctrl.Foo`（Foo 是
       .ctl 里的 Public Function 且零参）就是一次函数调用；本文件以前只查 Property 表，
       方法只由 Call 站 (vb6_UC_OwnMethodCall 在 uc_hostmodel_call.inc) 查 ⇒ 值语境
       一律落 438。实测 PhotoDemon 启动：
         Main.bas:553  Zoom.PopulateZoomDropdown FormMain.MainCanvas(0).GetZoomDropDownReference
       其中 pdCanvas.ctl:971 `Public Function GetZoomDropDownReference() As pdDropDown` ⇒
       [C3_HOST_438 #1] site=GetProp name="GetZoomDropDownReference" …
       ⇒ FormMain_Load 整个中止 (#438)。
       口径与 Call 站**同一个出口** (不另立第二份)：实参个数须与声明相符（这里 argc=0），
       未命中依旧下落到下面的 438 分支，其他控件的既有行为一字不改。 */
    if (vb6_UC_OwnMethodCall(obj, name, 0, NULL, out)) return 1;
    if (r && r->me && r->me != obj && vb6_UC_OwnMethodCall(r->me, name, 0, NULL, out)) return 1;
    vb6_ho_report438(L"GetProp", name, obj);
    return -1;   // 宿主对象: 成员不存在 (调用方按 VB6 语义抛 438)
