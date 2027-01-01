// cgen_assign_host_pseudo.inc - visit(AssignmentStmt&) 函数体片段：宿主伪对象 / 内建 Parent 的成员写入
// 由 src/backend/stmt/cgen_assign.cpp 拆出（2026-09-29），在函数体内被 #include，非独立编译单元。
//
// Fix <vbeclipse>（VbEclipse.vbp 定向 C 错误清零）：接住两类在 VbEclipse 里大量出现、
// 但此前没有任何通道的 LHS 形态。二者共同点是**限定符不是工程内的类**：
//
//   ① `UserControl.BackColor() = v` / `Ambient.ForeColor = v`
//      VB6 里"带默认参数/索引的属性"写成就带空括号 —— ucButton.ctl 的
//      `Public Property Let BackColor(ByVal New_BackColor As OLE_COLOR)` 体内就是
//      `UserControl.BackColor() = New_BackColor`（源码原文，非笔误）。
//      P6.7 的属性写分派只认 target 是 MemberAccessExpr 的形态（cgen_assign_prop_write.inc:7），
//      空括号形态（IndexOrCallExpr 包裹、零实参）落到通用调用分支 → 发出
//      `vb6_UserControl_BackColor() = New_BackColor;` → C2063 "不是一个函数"
//      （ucButton.c:269 BackColor / :297 Enabled）。RTL 里这些宿主成员是
//      **全局变量**（vb6rtl_userctl.h: extern int32_t vb6_UserControl_BackColor），
//      直接按左值赋值即可。
//
//   ② `Parent.Active = True`
//      `Parent` 是 VB6 内建的 As Object 属性（宿主对象），其成员访问是 IDispatch
//      后期绑定；而 UserControl 的设计器元数据里**没有**宿主类型，
//      `Parent` 既不在 knownClassVars_ 也不在工程类表里 → 落到 class_module.inc
//      优先级3 的"模块名.成员"回退 → `vb6_Parent_Active = (-1);` C2065
//      （ucTabStrip.c:198，源 ucTabStrip.ctl:199）。走
//      `vb6_ComSetProp(vb6_UC_ParentObject(), L"Active", ...)` 后期绑定。
//
// 说明：同名真实局部变量优先（VB6 里局部遮蔽内建名），故先查 knownLocalVars_。

    {
        const MemberAccessExpr* maHp = nullptr;
        if (node.target && node.target->kind == ASTNodeKind::MemberAccessExpr) {
            maHp = static_cast<const MemberAccessExpr*>(node.target.get());
        } else if (node.target && node.target->kind == ASTNodeKind::IndexOrCallExpr) {
            // 空括号形态：`UserControl.BackColor() = v`
            const auto& icHp = static_cast<const IndexOrCallExpr&>(*node.target);
            if (icHp.positional.empty() && icHp.named.empty() && icHp.callee
                && icHp.callee->kind == ASTNodeKind::MemberAccessExpr) {
                maHp = static_cast<const MemberAccessExpr*>(icHp.callee.get());
            }
        }
        if (maHp && maHp->object
            && (maHp->object->kind == ASTNodeKind::IdentifierExpr
                || maHp->object->kind == ASTNodeKind::MemberAccessExpr)
            && isDesignerModule_) {
            std::string objNameHp;
            if (maHp->object->kind == ASTNodeKind::IdentifierExpr) {
                objNameHp = static_cast<const IdentifierExpr&>(*maHp->object).name;
            } else {
                // 限定写法 `UserControl.Parent.<成员> = v` —— 与裸 `Parent.<成员> = v`
                // 同一口径（Parent 静态类型 Object、真值顶层窗体、宿主模型按名答）。
                // 以前这一形落通用赋值，发成 `vb6_UC_ParentObject().Visible = 0;`
                // （对 void* 取字段，C2224；整编 pdCommandBar*.c）。
                auto& innerHp = static_cast<const MemberAccessExpr&>(*maHp->object);
                if (innerHp.object && innerHp.object->kind == ASTNodeKind::IdentifierExpr
                    && Symbol::toLower(
                           static_cast<const IdentifierExpr&>(*innerHp.object).name) == "usercontrol") {
                    const std::string innerMemHp = Symbol::toLower(innerHp.memberName);
                    if (innerMemHp == "parent" && !knownLocalVars_.count("parent")) {
                        objNameHp = "parent";
                    } else if (innerMemHp == "ambient" && !knownLocalVars_.count("ambient")) {
                        objNameHp = "ambient";
                    } else if (innerMemHp == "extender" && !knownLocalVars_.count("extender")) {
                        objNameHp = "extender";
                    }
                }
            }
            const std::string objLowerHp = Symbol::toLower(objNameHp);
            const bool isParentHp = (objLowerHp == "parent");
            // 账 #278 §B120: 这一问由那张表答 (抄了五份的那一份就在这)。
            const bool isHostPseudoHp = hostPseudoIsObject(objLowerHp);
            if ((isParentHp || isHostPseudoHp) && !knownLocalVars_.count(objLowerHp)) {
                emitExpr(*node.value);
                std::string valHp = std::move(lastExpr_);
                std::string packFnHp = comPackExpr(*node.value);
                // 账 #260: 这一份 hint 表与写侧另两处同源，收进 comMarkerValueForWrite
                // （取值顺序与改前一致: 先摘 lastExpr_、再算 packer、最后才消费标记）。
                // 它原来把「其余 packer」一律按 Variant 解封，其中 Boolean 那一档会发出
                // vb6_ComPackBool(vb6_VARIANT 结构体) —— 现在跟着同一张表走 Long 档
                // (与 resolveComMarkerForPack 对 Boolean 的答案一致)。
                valHp = comMarkerValueForWrite(packFnHp, valHp);
                if (isParentHp) {
                    // Parent.<prop> = v → 宿主对象上的 IDispatch 后期绑定写
                    c_.emitLine("vb6_ComSetProp(vb6_UC_ParentObject(), L\""
                                + escapeWideCString(maHp->memberName) + "\", "
                                + packFnHp + "(" + valHp + "));  /* Parent.<prop> = v */");
                    return;
                }
                // 宿主伪对象成员 = RTL 全局变量（vb6rtl_userctl.h），直接赋值。
                // 成员名按 RTL 约定规范化、对象名取表里那一列，装配只经 hostPseudoRtlSymbol（§B120）。
                const std::string tgtHp = hostPseudoRtlSymbol(objNameHp, maHp->memberName);
                // 账 #159: 要不要拆数值由那张表答 (目标槽是整数才拆; 句柄/对象/字符串
                // 成员按原样直传)。此前这里是又一份成员名清单 kNumericHostMembers。
                if (isVariantSlot(valHp, nullptr) && hostPseudoIsNumeric(objLowerHp, maHp->memberName)) {  // P1.3: ast 不可得 (valHp 距 emitExpr 超 5 行)
                    valHp = "vb6_VariantToLong(" + valHp + ")";
                }
                // 账 <font-color>: 右值可能是 late-bound COM 方法调用 (`PropBag.ReadProperty`
                // → vb6_ComCall，返回堆上 VARIANT*)。此前直接 `(int32_t)(intptr_t)` 截指针低位
                // 当颜色/数值：ForeColor 从白色 0xFFFFFF 变成堆地址低位 ⇒ 重绘字色青绿。
                // 目标槽是数值时先按 VARIANT 取 Long，与 isVariantSlot 同一条口径。
                if (valHp.compare(0, 12, "vb6_ComCall(") == 0
                    && hostPseudoIsNumeric(objLowerHp, maHp->memberName)) {
                    valHp = "vb6_VariantToLong(vb6_VariantFromComResult(" + valHp + "))";
                }
                /* Fix 294 / 3a: 目标是 vb6_Extender_* 全局时换通道, 别发裸赋值。
                   通道(vb6_UC_ExtenderField)已改指 vb6_UCRec.ext*, 裸写 vb6_Extender_X = v
                   进不去 => 用户代码改 Extender.Height/Width/Left/Top 静默不生效。
                   实测生成码里这种裸写 ToolBar 9 / MonthView 7 / ComboBoxW 7 处。
                   判据用发射出去的符号名, 不用 hostPseudoBareName(它不覆盖 Extender 成员)。 */
                if (tgtHp.rfind("vb6_Extender_", 0) == 0) {
                    std::string a3 = valHp;
                    // ucSegmentedControl.ctl 的 `Property Let Tag(ByVal New_Value As Variant)`
                    // 体内是 `Extender.Tag = New_Value`：目标槽是 BSTR (kind 0)，而 valHp 是
                    // vb6_VARIANT 结构体 ⇒ `(void*)(intptr_t)New_Value` = C2440。字符串成员
                    // 先按 VB6 隐式转换取 BSTR，再搬指针。
                    Vb6Type extType3 = Vb6Type::Unknown;
                    if (hostPseudoValueType("Extender", maHp->memberName, extType3, false)
                        && extType3 == Vb6Type::String
                        && (isVariantType(node.value.get())
                            || isVariantSlot(a3, nullptr)
                            || a3 == "vb6_VariantEmpty()"
                            || a3 == "vb6_VariantNull()")) {
                        a3 = "vb6_VariantToString(" + a3 + ")";
                    }
                    if (hostPseudoIsNumeric("Extender", maHp->memberName) && isVariantSlot(a3, nullptr)) {  // P1.3: ast 不可得 (a3 为 valHp 局部副本)
                        a3 = "vb6_VariantToLong(" + a3 + ")";
                    }
                    c_.emitLine("vb6_UC_SetExtenderMember(L\"" +
                                escapeWideCString(maHp->memberName) + "\", (void*)(intptr_t)" + a3 + ");"
                                "  /* Extender.<prop> = v (per-instance) */");
                    return;
                }
                /* 账 #305 第二百九十二刀: AutoRedraw 要建/拆常驻离屏表面, 不是单纯写全局。
                   与 Extender 那条通道同一个理由 —— 裸写全局进不去 vb6_UCRec。*/
                if (tgtHp == "vb6_UserControl_AutoRedraw") {
                    c_.emitLine("vb6_UC_SetAutoRedraw((void*)(intptr_t)" + valHp +
                                ");  /* UserControl.AutoRedraw = v (持久表面) */");
                    return;
                }
                /* 账 <font-color>: ForeColor 不是单纯写全局 —— 真 VB6 里
                   `UserControl.ForeColor = v` 立刻改变 hDC 的文本色, 控件随后的
                   DrawTextW 才吃得到 (标题/图例全被画成黑字就是漏了这一格)。 */
                if (tgtHp == "vb6_UserControl_ForeColor") {
                    c_.emitLine("vb6_UC_SetForeColor((int32_t)(intptr_t)" + valHp +
                                ");  /* UserControl.ForeColor = v (DC 文本色) */");
                    return;
                }
                /* 账 #305 第四百廿九刀: `UserControl.FillColor = v` 落 DC brush。McListBox
                   选中项靠它 + Win32 Rectangle 铺 SelColor 背景; 改前裸写死全局 → Rectangle
                   用默认刷, 选中格只有边框、白字落白底看不见。仿 ForeColor 走 setter。 */
                if (tgtHp == "vb6_UserControl_FillColor") {
                    c_.emitLine("vb6_UC_SetFillColor((int32_t)(intptr_t)" + valHp +
                                ");  /* UserControl.FillColor = v (DC brush) */");
                    return;
                }
                /* 缺陷 1: MousePointer 也要落进实例记录并应用到宿主窗口。以前裸写全局,
                   宿主窗口从不读 => .ctl 给 Disabled 项设的 vbNoDrop 不生效。 */
                if (tgtHp == "vb6_UserControl_MousePointer") {
                    c_.emitLine("vb6_UC_SetMousePointer((int32_t)(intptr_t)" + valHp +
                                ");  /* UserControl.MousePointer = v (光标) */");
                    return;
                }
                /* ucTreeView: FontBold/FontUnderline 是 UserControl.Font 的两档, 真 VB6 里
                   赋值立刻改活动 hDC 的字体选择。裸写全局时没有任何站点把它选进 DC ⇒
                   节点粗体/链接下划线全静默失效 (ucTreeViewPlus.ctl Draw)。 */
                if (tgtHp == "vb6_UserControl_FontBold"
                    || tgtHp == "vb6_UserControl_FontUnderline") {
                    if (isVariantSlot(valHp, nullptr)) {  // P1.3: ast 不可得
                        valHp = "vb6_VariantToLong(" + valHp + ")";
                    }
                    c_.emitLine("vb6_UC_SetFontFlag("
                                + std::string(tgtHp == "vb6_UserControl_FontBold" ? "0" : "1")
                                + ", (int32_t)(intptr_t)" + valHp
                                + ");  /* UserControl.FontBold/Underline (DC 字体) */");
                    return;
                }
                /* b975 (AnimatedChart): UserControl.FontSize / FontName —— VB6 StdFont 的 Size/Name
                   快捷属性。发 setter: 改 Font 对象本体 + 读槽 + 立刻重选 DC 字体/宿主窗口字体
                   (只写全局的话 Print/TextWidth 与 DC 都看不到)。 */
                if (tgtHp == "vb6_UserControl_FontSize") {
                    if (isVariantSlot(valHp, nullptr)) {
                        valHp = "vb6_VariantToDouble(" + valHp + ")";
                    }
                    c_.emitLine("vb6_UC_SetFontSize((double)(" + valHp +
                                "));  /* UserControl.FontSize = v (DC 字体) */");
                    return;
                }
                if (tgtHp == "vb6_UserControl_FontName") {
                    if (isVariantSlot(valHp, nullptr)) {
                        valHp = "vb6_VariantToString(" + valHp + ")";
                    }
                    c_.emitLine("vb6_UC_SetFontName(" + valHp +
                                ");  /* UserControl.FontName = v (DC 字体) */");
                    return;
                }
                /* `Set UserControl.Font = x` 走 SetStmt (cgen_setlet_set_rhs.inc) 那条路,
                   那里已接 vb6_UC_SetFont; 这里的裸赋值形态 (若有) 一并走同一入口。 */
                if (tgtHp == "vb6_UserControl_Font") {
                    /* ucSlider.ctl:1256 `UserControl.Font = .ReadProperty("Font", Ambient.Font)`
                       是**裸赋值** (无 Set 关键字), 走这一站而不是 SetStmt。右值是
                       `vb6_ComCall(propbag, L"ReadProperty", ...)` —— 堆 VARIANT*, 直接
                       (void*) 硬转后 vb6_UC_SetFont 会把它当字体的结构体指针, 读到的
                       Name 是 VARIANT 里的垃圾 ⇒ vb6_uc_fontLogFontImpl `wcslen(f->Name)` AV。
                       与 Set 那一路 (cgen_setlet_set_rhs.inc 的 comObjectRefFromCallExpr /
                       vb6_ComCallObject) 同一出口: 取对象引用形态。 */
                    valHp = comObjectRefFromCallExpr(valHp);
                    c_.emitLine("vb6_UC_SetFont((void*)" + valHp
                                + ");  /* UserControl.Font = v (DC 字体) */");
                    return;
                }
                /* UserControl.Width/Height 是**实例对象**的尺寸, 必须落到窗口上。
                   改前当作全局量赋值, AutoSize 算对了也不动窗口 (ucGIF: 1815 twips
                   却停在 495 ⇒ 121x96 的 GIF 被裁在 33x33)。 */
                if (tgtHp == "vb6_UserControl_Width" || tgtHp == "vb6_UserControl_Height") {
                    if (isVariantSlot(valHp, nullptr)) {  // P1.3: ast 不可得
                        valHp = "vb6_VariantToLong(" + valHp + ")";
                    }
                    c_.emitLine(std::string("vb6_UserControl_Set")
                                + (tgtHp == "vb6_UserControl_Width" ? "Width" : "Height")
                                + "((int32_t)(" + valHp
                                + "));  /* UserControl.Width/Height = v (实例窗口) */");
                    return;
                }
                /* 账 #305 第四百廿七刀: `UserControl.BackColor = v` 落 host 窗口。
                   改前只写全局 vb6_UserControl_BackColor (死变量, RTL 从不读), 于是靠
                   UserControl.Cls 铺底的 UC (McListBox 列表) 读到 host 无 BackColorSet
                   → 回落 COLOR_BTNFACE 灰, 而 VB6 是 UC 自己的白 BackColor。与 Font /
                   Width/Height 同法, 加一条专门出口走 vb6_UC_SetHostBackColor。 */
                if (tgtHp == "vb6_UserControl_BackColor") {
                    if (isVariantSlot(valHp, nullptr)) {  // P1.3: ast 不可得
                        valHp = "vb6_VariantToLong(" + valHp + ")";
                    }
                    c_.emitLine("vb6_UC_SetHostBackColor((int32_t)(" + valHp
                                + "));  /* UserControl.BackColor = v (落 host 窗口) */");
                    return;
                }
                /* UserControl.BorderStyle = 1 (Fixed Single)：设计期大部分 UC（如
                   SnowCalcBox）把边框写在 .ctl 头/属性包里，ReadProperties 里落到
                   `UserControl.BorderStyle`。以前只写全局变量，host 窗口没有任何
                   WS_BORDER ⇒ 每一行下拉框没有外框，和 VB6 主界面对不上。落 WS_BORDER
                   同时让 client rect 内缩 1px，后续 UserControl_Resize 的 Txt/cmdDrop
                   布局也跟着缩进，正好在边框以内。 */
                if (tgtHp == "vb6_UserControl_BorderStyle") {
                    if (isVariantSlot(valHp, nullptr)) {  // P1.3: ast 不可得
                        valHp = "vb6_VariantToLong(" + valHp + ")";
                    }
                    c_.emitLine("vb6_UC_SetHostBorderStyle((int32_t)(" + valHp
                                + "));  /* UserControl.BorderStyle = v (host 边框) */");
                    return;
                }
                c_.emitLine(tgtHp + " = " + valHp + ";  /* <host pseudo>.<prop> = v */");
                return;
            }
        }
    }
