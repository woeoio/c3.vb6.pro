// cgen_setlet_set_prop.inc - visit(SetStmt&) 函数体片段：目标侧分派（Nothing / 属性 / COM / 接口引用）
// 由 src/backend/stmt/cgen_setlet.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 12~321 行，逐行未改。

    if (!node.target || !node.value) return;

    // 账 #305 第三百五十五刀: 见 cgen_iface_vtbl.cpp 的 c3cmtInner 注释 —— B05 注释拼块时
    // 先剥目标串里的注释定界符, 否则内层 `*/` 提前闭合外层块注释 (代码行不用它)。
    auto c3cmt = [](const std::string& s) {
        std::string o;
        o.reserve(s.size());
        for (size_t i = 0; i < s.size();) {
            if (i + 1 < s.size() && s[i] == '/' && s[i + 1] == '*') { i += 2; continue; }
            if (i + 1 < s.size() && s[i] == '*' && s[i + 1] == '/') { i += 2; continue; }
            o.push_back(s[i++]);
        }
        return o;
    };

    // ai/022 B09c: `Set MyBase.<属性> = obj` —— 目标侧走基类面上的 Property Set。
    // 实测改码前发的是 `vb6_T9Base_prop_set_Peer(MyBase, me);  /* Set Property */` —— 函数名
    // 那条通路本来就查对了, 错的只是**接收者**: `MyBase` 被当裸标识符发出去 → C2065 未声明。
    // 这里在 Nothing/COM/链式那些分支之前就接管, 与 Let 侧的 tryEmitMyBaseAssign 同一条口径。
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& ma09c = static_cast<MemberAccessExpr&>(*node.target);
        if (ma09c.object && ma09c.object->kind == ASTNodeKind::IdentifierExpr
            && Symbol::toLower(static_cast<IdentifierExpr&>(*ma09c.object).name) == "mybase") {
            emitSetObjectRhs(node.value);
            std::string rhs09c = std::move(lastExpr_);
            if (tryEmitMyBaseAssign(ma09c, rhs09c, /*forSet=*/true)) return;
        }
    }

    // b996: Set Printer.Font = <StdFont> — copy the StdFont fields into the Printer's
    // shared font object (PutRef arm of _Printer.Font; the late-bound arm lives in
    // printerDispInvoke ND_PRINTER_FONT).
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maPrnF = static_cast<MemberAccessExpr&>(*node.target);
        if (maPrnF.object && maPrnF.object->kind == ASTNodeKind::IdentifierExpr
            && Symbol::toLower(static_cast<IdentifierExpr&>(*maPrnF.object).name) == "printer"
            && Symbol::toLower(maPrnF.memberName) == "font") {
            emitSetObjectRhs(node.value);
            c_.emitLine("vb6_Printer_SetFontObj((void*)(" + lastExpr_ + "));  /* Set Printer.Font */");
            return;
        }
    }

    // Set <跨模块窗体名> = New <窗体名> —— 窗体默认实例是 C3 的全局单例
    // (vb6_form_hwnd_<F>() 访问器, 非左值)。VB6 语义里 `Set F = New F` 让 F 指向
    // 新实例; C3 的默认实例模型下等价于继续用单例 (先到先建), 不支持重绑。
    // 此前发 `vb6_form_hwnd_F() = vb6_NewObject(...)` → C2106 (函数调用做左值)。
    // (Outlook2013 frmInbox:306 Set frmEditEvent = New frmEditEvent, frmMain:3 处)
    if (node.target->kind == ASTNodeKind::IdentifierExpr) {
        auto& tgtFormSi = static_cast<IdentifierExpr&>(*node.target);
        std::string tgtFormLowerSi = Symbol::toLower(tgtFormSi.name);
        if (tgtFormLowerSi != knownFormName_ && knownFormModuleNames_.count(tgtFormLowerSi)) {
            emitSetObjectRhs(node.value);  // 保留 RHS 副作用 (New 无副作用, 仅求值)
            c_.emitLine("/* Set " + tgtFormSi.name + " = New (form default instance, auto-managed) */");
            return;
        }
    }

    // 检测 Set obj = Nothing → vb6_ReleaseObject(&obj)
    if (node.value->kind == ASTNodeKind::LiteralExpr) {
        auto& lit = static_cast<LiteralExpr&>(*node.value);
        if (lit.literalKind == LiteralKind::Nothing) {
            // 账 #257 第十九层: `Set .Picture = Nothing` (With UserControl / PropertyPage
            // 体内) —— 内建成员置空直接写 RTL 全局, **不能**走 COM 派发: 派发会命中控件
            // 自己声明的同名 Property Set, 而它末尾 `Call DrawFrame` ⇒ DrawFrame 又
            // `Set .Picture` ⇒ 无限互递归 (ComCtlsDemo FrameW 实测栈溢出 0xC00000FD,
            // 随后被 ntdll 报成堆损坏 0xC000037D)。
            if (node.target->kind == ASTNodeKind::WithMemberExpr
                && !withObjectInfoStack_.empty()) {
                auto& hpWm19 = static_cast<WithMemberExpr&>(*node.target);
                std::string hpRtl19;
                if (withHostPseudoIntrinsic(withObjectInfoStack_.back().hostPseudoObj,
                                            hpWm19.memberName, hpRtl19)) {
                    c_.emitLine(hpRtl19 + " = NULL;  /* With host pseudo Set Nothing */");
                    return;
                }
            }
            // Fix <Command2>: `Set <窗体控件>.Picture = Nothing` —— 目标侧是**控件属性**
            // 而不是对象变量。修复前走下面通用的 vb6_ReleaseObject 路：先把目标当表达式
            // 求值成 `vb6_GetControlPicture(hwnd)` (那是**借用**引用，见 RTL 注释)，
            // 再对它 Release ⇒ 把控件还握着的引用放掉。RTL 侧 vb6_GetControlPicture 现在
            // 会交真 IPictureDisp (裸 GDI 句柄也包一层)，这次过度释放会真的把对象销毁、
            // 留下悬空缓存指针。VB6 语义 `Set Picture1.Picture = Nothing` = 清掉控件的图，
            // 正解就是调控件属性的写函数传 NULL。
            if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
                auto& _picMa = static_cast<MemberAccessExpr&>(*node.target);
                if (_picMa.object && _picMa.object->kind == ASTNodeKind::IdentifierExpr) {
                    std::string _picObjLower = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*_picMa.object).name);
                    auto _picItCtrl = knownFormControls_.find(_picObjLower);
                    if (_picItCtrl != knownFormControls_.end()
                        && Symbol::toLower(_picMa.memberName) == "picture") {
                        std::string _picWriteFn = getControlPropWriteFn(
                            _picItCtrl->second, _picMa.memberName);
                        if (_picWriteFn.find("SetControlPicture") != std::string::npos) {
                            c_.emitLine(_picWriteFn + "("
                                + makeCtrlHwndArg(_picObjLower, _picItCtrl->second)
                                + ", NULL);  /* Set Nothing (control Picture) */");
                            return;
                        }
                    }
                }
            }
            // 账 #305 §11.136 (第一百五十五刀): `Set <工程类>.Prop = Nothing` —— 置空也是**写**。
            // 改前这里直接落到下面 `emitExpr(*node.target)` + 对求值结果 Release 的通用路：
            //   Set box.Item = Nothing
            //     → vb6_ReleaseObject((void**)(&(void*){vb6_B154Box_prop_get_Item(box)}))
            // 拿 **getter** 的返回值去 Release —— `prop_set_Item` 一次都没调，属性根本没被清空
            // (实测 .temp/k154/p1: `B0-cleared=False` 一直是 False)。
            // Fix 056b 那条改写只认 `prop_set_`/`prop_let_` 前缀，而 emitExpr 给属性左值
            // 发的是 `prop_get_Item(box)` ⇒ 前缀对不上。
            // 判据只问**符号**（与上面 Set 值那一支同一张表），不问文本；接收者那几道闸
            // (窗体控件 / 宿主伪对象 / UDT / 晚绑定) 与那一支同源，命中才发 setter。
            if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
                auto& maN = static_cast<MemberAccessExpr&>(*node.target);
                Symbol* psN = symTab_.lookupModuleByKind(maN.memberName, SymbolKind::PropertySet);
                if (psN && maN.object) {
                    const std::string objClsN = inferClassTypeOfExpr(*maN.object);
                    bool okN = !objClsN.empty();
                    // 墓碑接收者不是工程类 (同一道闸: 控件 / 宿主伪对象 / UDT 链)
                    if (okN && maN.object->kind == ASTNodeKind::IdentifierExpr) {
                        const std::string oidN = Symbol::toLower(
                            static_cast<IdentifierExpr&>(*maN.object).name);
                        if (knownFormControls_.count(oidN) || hostPseudoIsObject(oidN)) okN = false;
                    }
                    if (okN && !inferUdtTypeOfExpr(*maN.object).empty()) okN = false;
                    // 外部同名符号: 只有属性确实属于接收者那个类才直发
                    if (okN && psN->isExternal
                        && Symbol::toLower(psN->sourceModule) != Symbol::toLower(objClsN))
                        okN = false;
                    if (okN) {
                        const bool savedVirtN = suppressVirtDispatch_;
                        suppressVirtDispatch_ = true;
                        emitExpr(*maN.object);
                        suppressVirtDispatch_ = savedVirtN;
                        std::string objN = std::move(lastExpr_);
                        if (isComMarker_) objN = resolveComValue("Object");
                        const std::string fnN =
                            cProcName("prop_set_" + maN.memberName, psN->access, objClsN);
                        c_.emitLine(fnN + "(" + objN +
                                    ", NULL);  /* Set Nothing (property setter) */");
                        return;
                    }
                }
            }
            // 左值求值期间关掉虚表派发 (ai/022 B08e-4 站点⑭: Pattern C/D2 要对这段文本做
                // `prop_get_` -> `prop_let_` 的字符串级改写, 派发表达式会被换成表里不存在的槽字段)
            const bool savedVirtLhs = suppressVirtDispatch_;
            suppressVirtDispatch_ = true;
            // 第396格: 左值档只罩目标表达式 (As New 的三元不是左值); 之后的右值读点照旧惰性。
            const bool savedMemberLvalue = memberLvalue_;
            memberLvalue_ = true;
            emitExpr(*node.target);
            memberLvalue_ = savedMemberLvalue;
            suppressVirtDispatch_ = savedVirtLhs;
            std::string target = std::move(lastExpr_);
            if (isDesignerModule_ && node.target
                && (node.target->kind == ASTNodeKind::IdentifierExpr
                    || node.target->kind == ASTNodeKind::WithMemberExpr)) {
                const std::string bareLower = Symbol::toLower(
                    node.target->kind == ASTNodeKind::IdentifierExpr
                        ? static_cast<IdentifierExpr&>(*node.target).name
                        : static_cast<WithMemberExpr&>(*node.target).memberName);
                std::string rtlBare;
                if (designerBareHostPseudoTarget(bareLower, rtlBare)) {
                    target = rtlBare;
                }
            }
            if (target == "vb6_UserControl_Extender" || target == "vb6_UserControl_Ambient") {
                emitSetObjectRhs(node.value);
                c_.emitLine("(void)(" + lastExpr_ + ");  /* VB6 Extender/Ambient 只读：忽略不可写回的对象赋值 */");
                return;
            }
            if (target.rfind("vb6_clsFastCollection_Item(", 0) == 0) {
                emitSetObjectRhs(node.value);
                c_.emitLine("(void)(" + lastExpr_ + ");  /* Set Col.Item(i)=obj: 项目集合无 setter，忽略引用重绑 */");
                return;
            }

            // COM属性SetRef Nothing: Set obj.Property = Nothing → vb6_ComSetRef(obj, L"Property", NULL)
            if (isComMarker_) {
                isComMarker_ = false;
                // 第一百八十五刀 (账 #305 站F 写侧 Set 档): 接收者是 legacy 视图时, Set 与 Let 问
                // 同一枚写读者 —— 视图是值结构体 `vb6_iface_<I>`, 交给 vb6_ComSetRef 会
                // C2172 (实参不是指针)。命中的槽是 `putref_<裸名>` 那一席。
                const std::string vSetNothing = legacyViewSetterCallExpr(
                    comObjExpr_, comMemberName_, "NULL", "void*", ProcKind::PropertySet);
                if (!vSetNothing.empty()) {
                    c_.emitLine(vSetNothing + ";  /* Property Set Nothing (视图直槽) */");
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    return;
                }
                // 账 #305 (R4 收口): 同一问的新式那一臂 (薄指针 + putref_)。
                const std::string vSetNothingR4 = ivrefViewSetterCallExpr(
                    comObjExpr_, comMemberName_, "NULL", ProcKind::PropertySet, {},
                    node.value.get());
                if (!vSetNothingR4.empty()) {
                    c_.emitLine(vSetNothingR4 + ";  /* Property Set Nothing (视图直槽) */");
                    comObjExpr_.clear();
                    comMemberName_.clear();
                    return;
                }
                c_.emitLine("vb6_ComSetRef(" + comObjExpr_ + ", L\"" + comMemberName_ + "\", NULL);  /* COM SetRef Nothing */");
                comObjExpr_.clear();
                comMemberName_.clear();
                return;
            }

            // Fix 056b: Set obj.Prop = Nothing → 属性setter调用传 NULL
            // target 形如 vb6_cXxx_prop_set_fClient(obj) (来自 emitExpr 属性访问路径),
            // 不能做 &(prop_set_...) (void* 左值) → C2198/C2440.
            // Fix 083b: 匹配条件放宽 — 类名前缀使函数名形如 vb6_cXxx_prop_set_fClient(,
            // 原先的 "prop_set_(" 子串匹配不到 (prop_set_ 后是函数名不是左括号)
            if ((target.find("prop_set_") != std::string::npos && target.find("prop_set_") < target.find('(')) ||
                (target.find("prop_let_") != std::string::npos && target.find("prop_let_") < target.find('('))) {
                if (!target.empty() && target.back() == ')') {
                    target = target.substr(0, target.size() - 1) + ", NULL)";
                }
                c_.emitLine(target + ";  /* Set Nothing (property setter) */");
                return;
            }

            // Fix 086: 目标表达式解析为空对象 stub ((void*)0) — 无可释放引用,
            // 跳过整条语句 (避免 &(void*)0 → C2101; 例: Set Response.fClient = Nothing
            // 中 Response.fClient 链被解析为 COM NULL stub).
            if (target == "(void*)0" || target == "NULL" || target == "0") {
                return;
            }

            // vbeclipse: Variant 容器左值 `Set x = Nothing` → 清空容器, 不释放对象.
            // Set m_Items(Idx) = Nothing (m_Items() As Variant) 的 target 文本是
            // `VB6_SA_AT(vb6_VARIANT, me->m_Items, (i-1))`, 下方 isCallTarget 判定
            // 成立 → 包装成 `vb6_ReleaseObject((void**)(&(void*){...}))` →
            // C2440 (`(void*){vb6_VARIANT}` 复合字面量不能用结构体初始化, List.c
            // 36/50). 语义上清空 Variant 即 VB6 的 Set Nothing, 与同循环里
            // 非对象元素的清空口径一致 (List.c 32/46: vb6_VariantClear(&VB6_SA_AT(...))).
            // 裸 Variant 局部 / me->Variant 字段同样走这里, 不再对 VARIANT 取址
            // 当 IDispatch* 释放 (此前 vb6_ReleaseObject(&v) 编译得过但运行期
            // 会把 Variant 首 8 字节当 vtable).
            {
                std::string vcLower = target;
                if (vcLower.rfind("me->", 0) == 0) vcLower = vcLower.substr(4);
                if (vcLower.size() > 4 && vcLower[0] == '(' && vcLower[1] == '*'
                    && vcLower.back() == ')') {
                    vcLower = vcLower.substr(2, vcLower.size() - 3);
                }
                std::transform(vcLower.begin(), vcLower.end(), vcLower.begin(), ::tolower);
                const bool vcArr = (target.find("VB6_SA_AT(vb6_VARIANT,") == 0);
                const bool vcVar = (!vcArr && knownVariantVars_.count(vcLower) > 0);
                const bool vcFld = (!vcArr && !vcVar && target.rfind("me->", 0) == 0
                    && classVariantFields_.count(vcLower) > 0);
                if (vcArr || vcVar || vcFld) {
                    // §11.275 (第二百九十三刀): 不再只清成 Empty —— 真机 P323 A2/A8/A9 三形
                    // （裸槽 / 数组元素 / UDT 的 Variant 成员）都是 VT=9、IsEmpty=False；
                    // 只清空会让 VarType 答 0、`Error v` 答 5（应为 91）。
                    c_.emitLine("vb6_VariantSetNothing(&" + target +
                                ");  /* Set Nothing (Variant 容器, §11.275) */");
                    return;
                }
                // §11.275: UDT 里声明为 Variant 的成员 (`Set u.v = Nothing`) —— 真机 P323 A9
                // 与真槽同数（VT=9）。改前落到下面的 vb6_ReleaseObject((void**)&u.v):
                // 拿 VARIANT 首 8 字节当 vtable 用。字段类型只问 inferUdtFieldVb6Type 那一位主人。
                // b719: 但 `As <项目类/接口>` 的 UDT 成员在语义层**也**记成 Variant (类名靠
                // typeRefName 保存)，C 侧却是 typed 指针槽 —— 与 Set-RHS 站 (ai/022 B08f-1 D37)
                // 同款否决，问同两位既有主人: C 类型是 vb6_cls_* ⇒ 工程类槽；声明名解析出的
                // C 类型不是 vb6_VARIANT ⇒ 接口/COM 槽。两者都不是 Variant 容器，落空走下面
                // 腿③ (放手旧引用 + 清槽)。实测 PhotoDemon pdButtonStrip.AddItem
                // `Set .btImages = Nothing` (As pdDIB) 被写成 vb6_VariantSetNothing ⇒ 往指针槽
                // 首 2 字节写 vt=9 (vb6_vtDispatch) ⇒ 空槽变 9、+8 写踩相邻字段 ⇒ 下游
                // `Is Nothing` 跳过 New ⇒ CreateBlank(me=9) 读 m_dibWidth 于 0x49 ⇒ AV。
                if (!vcArr && !vcVar && !vcFld
                    && inferUdtFieldVb6Type(node.target.get(), nullptr) == Vb6Type::Variant) {
                    const std::string udtFldC719 = udtFieldCTypeOfTarget(node.target.get());
                    const std::string fldTRN719 = udtFieldTypeRefNameOfTarget(node.target.get());
                    const bool typedSlot719 =
                        (udtFldC719.rfind("vb6_cls_", 0) == 0)
                        || (!fldTRN719.empty()
                            && cTypeForDeclaredTypeName(fldTRN719) != "vb6_VARIANT");
                    if (!typedSlot719) {
                        c_.emitLine("vb6_VariantSetNothing(&" + target +
                                    ");  /* Set Nothing (UDT Variant 成员, §11.275) */");
                        return;
                    }
                }
            }

            // P6.3: 早期绑定COM变量 → vb6_ComReleaseTyped
            std::string targetLower = target;
            std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
            // tB Interface B05: Set <接口变量> = Nothing → 先经槽 Release 再清空.
            // 不拦下来会落到下面的 vb6_ReleaseObject —— 那会把薄指针当 IDispatch* 用.
            if (knownIvrefVars_.count(targetLower) &&
                target.find_first_not_of(
                    "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
                    == std::string::npos) {
                c_.emitLine("if (" + target + ") " + target + "->vt->Release(" + target + ");");
                c_.emitLine(target + " = NULL;  /* Set Nothing (tB Interface 值) */");
                return;
            }
            // 第383格 (VBMAN ActiveX DLL): `Set <集合元素> = Nothing` 的目标文本是一发
            // **属性 Get 调用** —— `vb6_Dictionary_prop_get_Item(me->Connections, k)`。
            // VB6 语义是「调同名**属性 Set 访问器**、交 Nothing」，不是对 Get 交回的临时量
            // 取址放手。旧路落到下面的复合字面量包装，发成
            //   vb6_ReleaseObject((void**)(&(void*){<VARIANT>}))
            // —— `(void*){vb6_VARIANT}` 用结构体初始化 ⇒ C2440「无法从 vb6_VARIANT 转换为
            // void*」，`&` 的操数也不是左值 ⇒ C2102（cDataBase 109 / cSSE 118,736 /
            // cHttpServerSvr 540 / cHttpServerRouter 36 实测）。
            // 改写交给既有主人 tryRewriteCOMLvalue 的 Pattern C/D2（prop_get_ → prop_set_），
            // 值实参 NULL 即 VB6 的 Nothing；只在**该类确有 Set 访问器**时接手，读-only 属性
            // 保持原路（不铸一枚不存在的 setter）。
            {
                const size_t pgp383 = target.find("_prop_get_");
                if (pgp383 != std::string::npos && target.rfind("vb6_", 0) == 0) {
                    const size_t op383 = target.find('(', pgp383);
                    if (op383 != std::string::npos) {
                        const std::string cls383 = target.substr(4, pgp383 - 4);
                        const std::string mem383 = target.substr(pgp383 + 10,
                                                                 op383 - (pgp383 + 10));
                        std::vector<ParameterInfo> wsig383;
                        if (!cls383.empty() && !mem383.empty()
                            && findClassMemberWriteParams(cls383, mem383,
                                                          /*isSet=*/true, wsig383)
                            && !wsig383.empty()
                            && tryRewriteCOMLvalue(target, "NULL", nullptr,
                                                   /*isSet=*/true)) {
                            return;
                        }
                    }
                }
            }
            // Fix 084aa: Set dict(key) = Nothing 的目标是 vb6_ComCall(...) 函数调用,
            // 对调用结果取址 &vb6_ComCall(...) → C2102. 检测"以标识符开头+含("的
            // 函数调用形态, 改用 (&(void*){...}) 复合字面量包装 (仅释放引用).
            // me->Field / Client->Context->SSE 等可寻址形态不含 '(' 保持 &target.
            bool isCallTarget = !target.empty()
                && (std::isalpha(static_cast<unsigned char>(target[0])) || target[0] == '_');
            if (isCallTarget) {
                size_t paren = target.find('(');
                if (paren != std::string::npos) {
                    for (size_t j = 0; j < paren; j++) {
                        char ch = target[j];
                        if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') {
                            isCallTarget = false;
                            break;
                        }
                    }
                } else {
                    isCallTarget = false;
                }
            }
            std::string relObjTarget = isCallTarget ? "(&(void*){" + target + "})" : ("&" + target);
            // Fix 101: 项目类实例判定补上「类类型推断」— 原 knownClassVars_ 只按
            // 裸变量名登记, 类模块内的目标形如 me-><字段> (如 cHttpServer.SSE
            // As cSSE, 已在 classTypedFieldMap_ 登记为项目类), 永不命中 →
            // 落到 vb6_ReleaseObject, 把纯 C 结构体当 IUnknown* 解引用其首成员
            // __comObj (恒 NULL) → 释放实例时 0xC0000005
            // (cHttpServer / cRedisClient 的 Class_Terminate 首条语句).
            // inferClassTypeOfExpr 递归覆盖 MeExpr / me->字段 / With 成员 /
            // 方法返回类, 且对 COM 字段 (classTypedFieldMap_ 的 "COM:" 标记) 与
            // COM 类型化类 (SymbolKind::ComClass) 一律返回空串, 不误伤本应走
            // vb6_ComReleaseTyped / vb6_ReleaseObject 的目标.
            // 函数调用形态 (isCallTarget) 排除: 其求值非左值, 生成 "<call> = NULL"
            // 会 C2106/C2440.  ⚠ 但 **VB6_SA_AT(…) 那一形不是调用** —— 它是 RTL 里产出左值
            // 的函数式宏 (Fix 113f 定的口径), 第一百四十刀起它归主人管 (见下面 elemTyP140)。
            const std::string elemTyP140 = classArraySlotElemType(target);
            std::string targetCls101 = (isCallTarget && elemTyP140.empty())
                                        ? std::string()
                                        : inferClassTypeOfExpr(*node.target);
            if (targetCls101.empty()) {
                auto itCls101 = knownClassVars_.find(targetLower);
                if (itCls101 != knownClassVars_.end()) targetCls101 = itCls101->second;
            }
            // 账 #305 §B218 第一百六十五刀: 与覆写那一站同一条问句 —— 槽装的是 legacy 接口视图时
            // 本主人不接手 (置空那一发它会写 `vb6_cls_<接口名>* 旧 = 目标` = cl C2440)。
            // 落空之后走下面那条 vb6_ReleaseObject，与**局部**视图置空今天发的一字相同 (实测)。
            // 账 #305 第二百一十七刀: 这一问在这一站只问**一次** —— 上面那道闸 (视图那一档不许工程类
            // 主人接手) 与下面的空形 (置空到底发什么) 必须出自同一个答案。
            const bool isLegViewP217 = slotIsLegacyIfaceView(targetLower);
            if (!targetCls101.empty() && isLegViewP217) targetCls101.clear();
            // 账 #305 第二百一十七刀: 槽装的是 legacy 那一档接口视图 ⇒ 置空 = 整枚值结构体零化，
            // 不许再把结构体的地址交给下面那条 ReleaseObject —— 它拿到的是一枚**值结构体**的地址，
            // 读的首字段是那张函数指针表 (判据 vb6_ComIsDispatchable 要看表后第 5/6 槽才判得出
            // 「不是 IDispatch」= 答案取决于那张表后面挨着什么)。视图是借来的 ⇒ 不退旧 (与第 166/174
            // 刀同一口径)，所以这一发只清零、不放手；形状交回值结构体空形那一位主人，
            // 与类工厂字段初始化同一条。
            if (isLegViewP217) {
                emitValueStructSlotClear(target, "Set Nothing (接口视图空形)");
                return;
            }
            // 账 #305 §B218 (甲) 形A (第一百四十四刀): 出参槽 `(*名)` 的置空 —— 那一格由调用方
            // 持有，所以「置空」= 放手调用方那一枚 + 清槽 (与覆写同一位主人、同一个声明档类名)。
            // 判据住在 classOfProjectRefOutSlot 一处，与覆写那一站同问。
            const std::string outClsP144 = classOfProjectRefOutSlot(target);
            // 账 #305 第二百零三刀 (2): 「这格槽的声明档是不是新式接口视图」那一问, 置空这一站
            // 也要问 —— 覆写那一站 (cgen_setlet_set_rhs.inc) 第一百六十五刀之后已经有了, 这一站
            // 落空就照旧铸一枚从没造过的 `vb6_cls_<接口名>_Release` (K3138 夹具实测: 整工程
            // 唯一一声 LNK2019 就是它)。两站同问 ⇒ 同一个出口 ivrefCType(声明档)。
            const std::string ivClsP231 = ivrefCType(targetCls101);
            if (!targetCls101.empty() || !outClsP144.empty() || knownClassVars_.count(targetLower)) {
                // 账 #305 §B218 (甲) 腿③: 置空 = 放手那一枚 + 清槽, 与覆写同一位主人
                // (接口那一族在上面 :141-142 早就是这个形状, 具体类只是今天才补上计数头)。
                // 为什么不退回 vb6_ReleaseObject: 那会把纯 C 结构体首字段当 vtable
                // Release → 0xC0000005 (Fix 101 当初正是为这条判死的); 也不许留裸清槽:
                // 裸清槽每次覆写漏一枚 (ai/033 §1.1 行 203/204 的实物)。
                // 拿不到类名 / 目标是**真调用**形态 (`dict(key) = Nothing`) ⇒ 维持裸清槽。
                // 数组元素 (`VB6_SA_AT(void*, arr, i) = Nothing`) 从第一百四十刀起进主人：
                // 第一百三十九刀量到它今天发的是 `vb6_ReleaseObject((void**)(&(void*){…}))`，
                // 而那枚 `&(void*){…}` 是复合字面量临时量、ReleaseObject 对裸结构体只清
                // `*objPtr` ⇒ 数组元素既不放手也不清空 = 整条语句 no-op (两台实测 S3b-term=0)。
                if (!ivClsP231.empty()
                    && (target.find('(') == std::string::npos || !elemTyP140.empty())
                    && !procClassFormals_.count(targetLower)) {
                    emitIvrefRefSet(target, targetCls101, "NULL", false);
                } else if (!outClsP144.empty()) {
                    emitClassSlotRefSet(target, outClsP144, std::string(), false, false);
                } else if (!targetCls101.empty()
                    && (target.find('(') == std::string::npos || !elemTyP140.empty())
                    && !procClassFormals_.count(targetLower)) {
                    emitClassSlotRefSet(target, targetCls101, std::string(), false, false,
                                        elemTyP140);
                } else {
                    c_.emitLine(target + " = NULL;  /* Set Nothing (项目类实例) */");
                }
            } else if (knownTypedComVars_.count(targetLower)) {
                c_.emitLine("vb6_ComReleaseTyped((void**)" + relObjTarget + ");  /* Set Nothing (early bound) */");
            } else {
                c_.emitLine("vb6_ReleaseObject((void**)" + relObjTarget + ");  /* Set Nothing */");
            }
            return;
        }
    }

    // P25: Set ctrl.Property = COM_value (e.g. Set Picture2.Picture = ImageList1.ListImages(i).Picture)
    // SetStmt的emitExpr左侧走属性读取路径, 但Picture赋值需要写函数
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& _setMa = static_cast<MemberAccessExpr&>(*node.target);
        std::string _setObjName;
        if (_setMa.object && _setMa.object->kind == ASTNodeKind::IdentifierExpr) {
            _setObjName = static_cast<IdentifierExpr&>(*_setMa.object).name;
        } else if (_setMa.object && _setMa.object->kind == ASTNodeKind::MemberAccessExpr) {
            // `Set Me.mshZJ.DataSource = rs` / `Set frmX.mshZJ.DataSource = rs`:
            // 外层 object 是 MemberAccess(Me/当前窗体, 控件名)，内层才是控件对象。
            auto& _setObjMa = static_cast<MemberAccessExpr&>(*_setMa.object);
            if (_setObjMa.object && _setObjMa.object->kind != ASTNodeKind::IndexOrCallExpr) {
                bool _setBaseIsThisForm = (_setObjMa.object->kind == ASTNodeKind::MeExpr);
                if (_setObjMa.object->kind == ASTNodeKind::IdentifierExpr) {
                    std::string _baseLower = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*_setObjMa.object).name);
                    _setBaseIsThisForm = (_baseLower == "me" || _baseLower == "usercontrol"
                        || _baseLower == Symbol::toLower(moduleName_)
                        || (!knownFormName_.empty() && _baseLower == knownFormName_));
                }
                if (_setBaseIsThisForm) _setObjName = _setObjMa.memberName;
            }
        }
        if (!_setObjName.empty()) {
            std::string _setObjLower = Symbol::toLower(_setObjName);
            auto _setItCtrl = knownFormControls_.find(_setObjLower);
            if (_setItCtrl != knownFormControls_.end()) {
                std::string _setWriteFn = getControlPropWriteFn(_setItCtrl->second, _setMa.memberName);
                std::string _writeFnRaw = _setWriteFn;
                if (!_setWriteFn.empty()) {
                    // Fix 110z8: Set ctrl.Picture = <StdPicture 变量> — RHS 是局部
                    // StdPicture/IPictureDisp 变量时也应走 FromCom (此前仅识别函数调用
                    // 返回值, 局部变量走 vb6_SetControlPicture 把 COM 指针截断成句柄值,
                    // 导致 Image1.Picture 赋值时把无效句柄当 HBITMAP → 0xC0000005).
                    bool _rhsRhsIsComPicture = false;
                    std::string _rhsRawName;
                    if (node.value->kind == ASTNodeKind::IdentifierExpr) {
                        auto& _rhsId = static_cast<IdentifierExpr&>(*node.value);
                        _rhsRawName = _rhsId.name;
                        const Symbol* _rhsSym = symTab_.lookup(_rhsId.name);
                        if (_rhsSym && !_rhsSym->variableTypeName.empty()) {
                            std::string _rhsT = _rhsSym->variableTypeName;
                            std::transform(_rhsT.begin(), _rhsT.end(), _rhsT.begin(), ::tolower);
                            if (_rhsT == "stdpicture" || _rhsT == "ipicturedisp" || _rhsT == "picture")
                                _rhsRhsIsComPicture = true;
                        }
                    }
                    // Fix 110z9: 局部 StdPicture 变量 (符号表作用域不可达, rhsSym=null)
                    // 且 SetControlPicture write 函数时, 直接按 COM 指针变量传给 FromCom,
                    // 避免 emitExpr 把 StdPicture 变量误当 .Width/默认属性 (生成
                    // vb6_ComGetIntProp(pic, L"Width") 截断句柄 → 崩溃).
                    if (_setWriteFn.find("SetControlPicture") != std::string::npos
                        && !_rhsRawName.empty()) {
                        _rhsRhsIsComPicture = true;
                    }
                    {
                        // Picture 目的属性: Image/PictureBox 控件作右值折默认 .Picture。
                        const std::string _picMem = Symbol::toLower(_setMa.memberName);
                        emitSetObjectRhs(node.value, _setWriteFn.find("SetControlPicture") != std::string::npos
                                                     || _picMem.find("picture") != std::string::npos);
                    }
                    // Resolve COM marker on RHS
                    // Bug #3 fix: also detect vb6_ComIface_Picture* function return
                    bool _rhsIsComPicture = _rhsRhsIsComPicture;
                    if (isComMarker_) {
                        if (comMemberName_ == "Picture" || comMemberName_ == "picture") {
                            _rhsIsComPicture = true;
                            resolveComValue("Object");
                        } else {
                            resolveComValue("Object");
                        }
                    } else if (lastExprIsComPicture_) {
                        _rhsIsComPicture = true;
                        lastExprIsComPicture_ = false;  // consume the flag
                    }
                    std::string _setValExpr = std::move(lastExpr_);
                    // Fix 110z9: RHS 是标识符变量时直接用变量名作 COM 指针,
                    // 避免 emitExpr 把 StdPicture 变量误当 .Width/默认属性
                    // (生成 vb6_ComGetIntProp(pic, L"Width") 截断句柄 → 崩溃).
                    // b907: ByRef 对象形参（C 侧 void** NewPic）不能拿裸名当 COM 指针；
                    // emitSetObjectRhs 已经发 `(*NewPic)`，保留它。裸名快路只给本地/ByVal 变量。
                    if (!_rhsRawName.empty() && _writeFnRaw.find("SetControlPicture") != std::string::npos
                        && !knownByRefParams_.count(Symbol::toLower(_rhsRawName))) {
                        _setValExpr = _rhsRawName;
                    }
                    // Use SetControlPictureFromCom for COM IPictureDisp
                    if (_rhsIsComPicture && _setWriteFn.find("SetControlPicture") != std::string::npos) {
                        _setWriteFn = "vb6_SetControlPictureFromCom";
                    }
                    // Fix 194: 字符串型控件属性的值必须转 BSTR (数值 RHS → 指针解引用 / 静默无效)
                    _setValExpr = controlPropValueExpr(_setWriteFn, _setValExpr, *node.value);
                    // Fix <vbeclipse> 2026-10-06: Picture 属性的 RHS 是 Variant 载体
                    // (LoadResPicture 等, controlPropValueExpr 已包 vb6_VariantToObjectVal)
                    // 时是 COM 对象, 必须走 FromCom (QI IPicture) 而不是裸句柄 setter,
                    // 否则 IPicture 指针被当 HBITMAP 挂上去 → 画面错乱。
                    if (_setWriteFn == "vb6_SetControlPicture"
                        && _setValExpr.compare(0, 23, "vb6_VariantToObjectVal(") == 0) {
                        _setWriteFn = "vb6_SetControlPictureFromCom";
                    }
                    c_.emitLine(_setWriteFn + "(" + makeCtrlHwndArg(_setObjLower, _setItCtrl->second) + ", " + _setValExpr + ");  /* Set Control Property */");
                    return;
                }
            }
        }
    }

    // b984: With 块内控件属性 Set（`With Pic32: Set .Picture = LoadPicture("")`）——
    // 以前落通用左值路径，把读函数 vb6_GetControlPicture(hwnd) 当左值取地址/赋值，
    // 生成 `&vb6_GetControlPicture(...) = ...` → C2102/C2106。与上面 P25 的
    // MemberAccess 分支同一口径：命中控件写表就调 setter；Picture 是 StdPicture
    // 对象属性，Set 一律走 FromCom（RHS 可能是 LoadPicture 返回值）。
    if (node.target->kind == ASTNodeKind::WithMemberExpr
        && !withObjectVars_.empty() && !withObjectInfoStack_.empty()) {
        auto& _setWm = static_cast<WithMemberExpr&>(*node.target);
        const auto& _setInfo = withObjectInfoStack_.back();
        const std::string& _setWithVar = withObjectVars_.back();
        if (_setInfo.kind == WithObjKind::FormControl
            || _setInfo.kind == WithObjKind::WithEventsCtrl) {
            std::string _setWriteFnW = getControlPropWriteFn(_setInfo.ctrlType, _setWm.memberName);
            if (!_setWriteFnW.empty()) {
                const bool _setPicLikeW =
                    _setWriteFnW.find("SetControlPicture") != std::string::npos
                    || Symbol::toLower(_setWm.memberName).find("picture") != std::string::npos;
                emitSetObjectRhs(node.value, _setPicLikeW);
                if (isComMarker_) resolveComValue("Object");
                lastExprIsComPicture_ = false;
                std::string _setValW = std::move(lastExpr_);
                if (_setWriteFnW == "vb6_SetControlPicture")
                    _setWriteFnW = "vb6_SetControlPictureFromCom";
                _setValW = controlPropValueExpr(_setWriteFnW, _setValW, *node.value);
                const std::string _setHwndW = (_setInfo.kind == WithObjKind::FormControl)
                    ? _setWithVar : _setInfo.ctrlOrigName;
                c_.emitLine(_setWriteFnW + "(" + _setHwndW + ", " + _setValW
                            + ");  /* Set With control prop */");
                return;
            }
        }
    }

    // P6.8: Set obj.Prop = value — 跨类 Friend/Public Property Set/Let 赋值
    // SetStmt 之前没有属性分支: target 被 emitExpr 当表达式生成 prop_set_ 单参数,
    // 后续 tryRewriteCOMLvalue 只认 prop_get_ 前缀, 导致 "prop_set_(obj) = value"
    // 左值错误 (C2440/C2198). 此处用符号信息直接生成完整属性调用.
    if (node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& _ma = static_cast<MemberAccessExpr&>(*node.target);
        Symbol* _psSym = symTab_.lookupModuleByKind(_ma.memberName, SymbolKind::PropertySet);
        if (!_psSym) {
            _psSym = symTab_.lookupModuleByKind(_ma.memberName, SymbolKind::PropertyLet);
        }
        // Task #43 守卫: object 是窗体控件且属性不属控件自有 UserControl 类时,
        // member 是 OCX/控件属性 (Set SSTabEx1.Font = ...) — lookupModuleByKind
        // 全局查找会误命中他类同名 PropertySet (cDlg.cls 的 Font), 收者/语义双错。
        // 置空符号交给下方 COM SetRef 分支 (vb6_ComSetRef)。
        if (_psSym && _ma.object && _ma.object->kind == ASTNodeKind::IdentifierExpr) {
            std::string _oidG = Symbol::toLower(
                static_cast<IdentifierExpr&>(*_ma.object).name);
            if (knownFormControls_.count(_oidG)) {
                auto _itUCG = knownUserControlCtrlVars_.find(_oidG);
                bool _ucOwned = (_itUCG != knownUserControlCtrlVars_.end())
                    && _psSym->isExternal
                    && (Symbol::toLower(_psSym->sourceModule)
                        == Symbol::toLower(_itUCG->second));
                if (!_ucOwned) _psSym = nullptr;
            }
        }
        // Fix 234: 接收者是 **UDT 值 / UDT 字段链 / UDT 数组元素** (如
        // `InitButtons(i).ButtonMenus(ii)`) 时, 成员必是结构体字段 ——
        // lookupModuleByKind 是**全局按名**查找, 会命中无关类的同名 Property Set/Let。
        // 实测 ComCtlsDemo ToolBar.ctl:1012
        //   `Set InitButtons(i).ButtonMenus(ii).Picture = PropBagButtonMenus.ReadProperty(...)`
        // 命中 CheckBoxW.Picture → `vb6_CheckBoxW_prop_set_Picture(<UDT 指针>, ...)`
        // → C2440(InitButtonMenuStruct/ShadowButtonMenuStruct → vb6_cls_CheckBoxW*) ×26。
        // 判据与 Let 侧 Fix 084j (knownUdtVars_ 守卫) 同源, 但这里接收者是表达式而
        // 非裸标识符, 裸名表捡不到 ⇒ 换成 UDT 类型推断那把尺 (inferUdtTypeOfExpr)。
        // UDT 的字段永远不是类属性, 故置空符号、交给下方 visit(MemberAccessExpr) 发
        // `obj.field` 字段赋值。
        //
        // 宿主伪对象 (UserControl/PropertyPage/Ambient/Extender/VBA/Constants …) 同理:
        // 它们不是工程类, lookupModuleByKind 命中的必是**无关类的同名属性**。
        // 实测 ImageList.ctl:482 `Set UserControl.Picture = Picture` 命中
        // CheckBoxW.Picture → `vb6_CheckBoxW_prop_set_Picture(UserControl, Picture)`
        // 接收者是裸名 `UserControl` → C2065 ×3 (ImageList.c:728/883/957)。
        // 交回宿主伪通道 (cgen_assign_host_pseudo.inc / 表 host_pseudo.hpp)。
        if (_psSym && _ma.object && _ma.object->kind == ASTNodeKind::IdentifierExpr
            && hostPseudoIsObject(Symbol::toLower(
                   static_cast<IdentifierExpr&>(*_ma.object).name))) {
            _psSym = nullptr;
        }
        // 窗体默认实例 (frmX) / 窗体类型别名变量的成员若不属于该窗体自身, 不能按
        // 成员名全局命中别的类的 Property Set/Let。实测 `Set frmColorPicker.Icon =
        // mbnColorPicker.Icon` 命中 MyButton.prop_set_Icon, 把窗体 HWND 当
        // vb6_cls_MyButton* 解引用并写 m_Icon → 随机 AV。窗体标准 Icon/MouseIcon
        // 交给下方 COM SetRef (宿主模型 vb6_FormSetIconProp 已接)。
        if (_psSym && _psSym->isExternal && _ma.object
            && _ma.object->kind == ASTNodeKind::IdentifierExpr) {
            const std::string _oidForm = Symbol::toLower(
                static_cast<IdentifierExpr&>(*_ma.object).name);
            std::string _formNameForProp;
            if (knownFormModuleNames_.count(_oidForm)) {
                _formNameForProp = _oidForm;
            } else {
                auto _itFtvForm = knownFormTypeVars_.find(_oidForm);
                if (_itFtvForm != knownFormTypeVars_.end())
                    _formNameForProp = Symbol::toLower(_itFtvForm->second);
            }
            if (!_formNameForProp.empty()
                && Symbol::toLower(_psSym->sourceModule) != _formNameForProp) {
                _psSym = nullptr;
            }
        }
        if (_psSym && _ma.object && !inferUdtTypeOfExpr(*_ma.object).empty()) {
            _psSym = nullptr;
        }
        if (_psSym) {
            std::string _objClass = inferClassTypeOfExpr(*_ma.object);
            // 晚绑定接收者: 静态类型是 Object / Variant 时成员必走 IDispatch 派发
            // (VB6 语义就是 DISPATCH_PROPERTYPUTREF)，不能按成员名全局命中某个工程类
            // 的 Property Set 直发 —— 接收者的 C 存储是 void* (IDispatch* / 控件 HWND)，
            // 直发等于把它当 `vb6_cls_<Cls>*` 实例指针。实测探针
            //   Sub P2(ByVal o As Object): Set o.X = v
            // 生成 `vb6_UCProbe_prop_set_X(o, …)` (o 实参是 UserControl 的 HWND)
            // → 0xC0000005。置空符号交给下方 COM SetRef 分支 (vb6_ComSetRef)。
            // 只在**推不出类名** (`_objClass` 空) 且不是窗体控件/UC 实例时降级 ——
            // 后两者在 knownObjectVars_ 里也有登记, 但它们有静态类面 (Fix 160-E 那条
            // `vb6_UC_InstanceOf` 直发) 必须保留。
            bool _lateBoundRecv = false;
            if (_objClass.empty() && _ma.object) {
                /* 账 #305 §11.130 (第一百四十九刀): 接收者不限于**裸标识符** ——
                 * `Set <晚绑定 o>.<Child>.<Prop> = it` 的接收者是一条成员链，根才是晚绑定的
                 * 那枚 `o`。原先只认 IdentifierExpr ⇒ 链式接收者漏网 ⇒ 走下面早绑定直呼，
                 * 把运行期从 `o.Child` 取回的 IDispatch* 当 `vb6_cls_<Cls>*` 递进去。
                 * 判据改成：沿 MemberAccess 一路走到根，问同一张晚绑定表。 */
                const ASTNode* _recvRoot = _ma.object.get();
                while (_recvRoot && _recvRoot->kind == ASTNodeKind::MemberAccessExpr) {
                    _recvRoot = static_cast<const MemberAccessExpr&>(*_recvRoot).object.get();
                }
                if (_recvRoot && _recvRoot->kind == ASTNodeKind::IdentifierExpr) {
                    const std::string _oidLB = Symbol::toLower(
                        static_cast<const IdentifierExpr&>(*_recvRoot).name);
                    const bool _isCtrlLB = knownFormControls_.count(_oidLB) > 0
                        || knownUserControlCtrlVars_.count(_oidLB) > 0;
                    _lateBoundRecv = !_isCtrlLB
                        && (procObjectFormals_.count(_oidLB) || knownVariantVars_.count(_oidLB)
                            || knownObjectVars_.count(_oidLB));
                }
            }
            // Fix 084g-2: 外部注入的跨类属性符号 — 对象类型无法从符号表推断
            // (cgen阶段访问不到过程作用域局部变量) 时, 由外部符号提供 sourceModule.
            // Fix 084y-2: 同 P6.7 — 对象类与属性所属类不一致时, 属性是其他类的
            // 同名成员, 不属于当前对象 (Set oCallback.Socket 命中 cTlsSocket.Socket
            // PropertySet, 而 oCallback 是 cClientCallback, Socket 是数据字段) →
            // 跳过属性路径, 交给 visit(MemberAccessExpr) 生成 obj->field 字段赋值.
            bool _objClassMatchesProp = true;
            if (!_lateBoundRecv && !_objClass.empty() && _psSym->isExternal) {
                std::string _psModLower = Symbol::toLower(_psSym->sourceModule);
                std::string _objClassLower = Symbol::toLower(_objClass);
                _objClassMatchesProp = (_psModLower == _objClassLower);
            }
            if (!_lateBoundRecv && _objClassMatchesProp
                && (!_objClass.empty() || _psSym->isExternal)) {
                std::string _verb = (_psSym->kind == SymbolKind::PropertySet) ? "prop_set_" : "prop_let_";
                std::string _src = _psSym->isExternal ? _psSym->sourceModule : _objClass;
                std::string _fn = cProcName(_verb + _ma.memberName, _psSym->access, _src);
                emitExpr(*_ma.object);
                std::string _objE = std::move(lastExpr_);
                /* 账 #305 §11.130 (第一百四十九刀): 接收者自身是**晚绑定成员读** (`o.Child`) 时,
                 * emitExpr 只交出基础对象并把成员名挂在 comMemberName_ 上，不消费就漏进下一次
                 * 求值 —— 实测值槽因此拿到 `vb6_ComGetObjectProp(o, L"Child")`，而接收者只剩裸
                 * `o`：两槽双双串位（`Set o.Child.Held = it` → `prop_set_Held(o, GetObjectProp(o,
                 * "Child"))`）。这里就地把它交成完整的对象表达式。 */
                if (isComMarker_) {
                    _objE = resolveComValue("Object");
                }
                // Fix 160-E: 与 cgen_assign_com_prop.inc:249-266 (Fix 152c) 同一条规则,
                // 但 Set/Let 属性写分支此前**没有**套用。放在窗体上的 UserControl 实例
                // (VBFlexGrid1) 裸 emitExpr 只发出控件名, C 里无此声明 → C2065:
                //   VBFlexGrid1.CellPicture = Picture1.Picture
                //     → vb6_VBFlexGrid_prop_set_CellPicture(VBFlexGrid1, …)
                //   同函数下一行的 Let 却是 (vb6_cls_VBFlexGrid*)vb6_UC_InstanceOf(…)
                // this 是宿主窗口实例, 必须经 InstanceOf 反查:
                if (_ma.object) {
                    // 接受者可能是裸控件名 (VBFlexGrid1) 或宿主限定控件
                    // (UserControl.cmdDrop / Me.cmdDrop); 二者都登记在
                    // knownUserControlCtrlVars_ 里, 实参必须是实例指针而非 HWND。
                    std::string _ctrlLower160;
                    std::string _ctrlOrig160;
                    if (_ma.object->kind == ASTNodeKind::IdentifierExpr) {
                        auto& _oid160 = static_cast<IdentifierExpr&>(*_ma.object);
                        _ctrlOrig160 = _oid160.name;
                        _ctrlLower160 = Symbol::toLower(_oid160.name);
                    } else if (_ma.object->kind == ASTNodeKind::MemberAccessExpr) {
                        auto& _ma160 = static_cast<MemberAccessExpr&>(*_ma.object);
                        if (_ma160.object && _ma160.object->kind == ASTNodeKind::IdentifierExpr) {
                            const std::string _rootLower160 = Symbol::toLower(
                                static_cast<IdentifierExpr&>(*_ma160.object).name);
                            if (_rootLower160 == "usercontrol" || _rootLower160 == "me"
                                || knownFormModuleNames_.count(_rootLower160)) {
                                _ctrlOrig160 = _ma160.memberName;
                                _ctrlLower160 = Symbol::toLower(_ma160.memberName);
                            }
                        }
                    } else if (_ma.object->kind == ASTNodeKind::IndexOrCallExpr) {
                        // 控件数组元素 `ctlArr(idx)` 作 Property Set 接收者:
                        // emitExpr 给出 vb6_CtrlArr_GetAt(&vb6_arr_<名>, idx)（宿主窗口指针），
                        // 与普通控件名同样需要经 vb6_UC_InstanceOf 反查成 UserControl 实例指针。
                        auto& _ic160 = static_cast<const IndexOrCallExpr&>(*_ma.object);
                        if (_ic160.callee && _ic160.callee->kind == ASTNodeKind::IdentifierExpr) {
                            const std::string _arrName160 = static_cast<const IdentifierExpr&>(
                                *_ic160.callee).name;
                            const std::string _arrLower160 = Symbol::toLower(_arrName160);
                            if (knownControlArrays_.count(_arrLower160)) {
                                _ctrlOrig160 = _arrName160;
                                _ctrlLower160 = _arrLower160;
                            }
                        }
                    }
                    auto itUC160 = _ctrlLower160.empty()
                        ? knownUserControlCtrlVars_.end()
                        : knownUserControlCtrlVars_.find(_ctrlLower160);
                    if (itUC160 != knownUserControlCtrlVars_.end()) {
                        const bool _isCtrlArr160 = knownControlArrays_.count(_ctrlLower160) > 0;
                        std::string hwnd160;
                        if (_isCtrlArr160) {
                            hwnd160 = _objE;
                        } else {
                            auto itCtrl160 = knownFormControls_.find(_ctrlLower160);
                            hwnd160 = (itCtrl160 != knownFormControls_.end())
                                ? makeCtrlHwndArg(_ctrlLower160, itCtrl160->second)
                                : ("vb6_hwnd_" + cIdent(_ctrlOrig160));
                        }
                        _objE = "(vb6_cls_" + cIdent(itUC160->second)
                              + "*)vb6_UC_InstanceOf(" + hwnd160 + ")";
                    }
                }
                {
                    // 目标 Property Set 形参是 Picture/StdPicture 一族时, Image/PictureBox
                    // 控件作右值按默认属性 .Picture 取值 (VB6 `Set cmd.Picture = imgButton(0)`)。
                    bool _foldPic160 = Symbol::toLower(_ma.memberName).find("picture") != std::string::npos;
                    if (!_psSym->P().params.empty()) {
                        const std::string _pt160 = Symbol::toLower(_psSym->P().params.back().typeRefName);
                        if (_pt160 == "picture" || _pt160 == "stdpicture"
                            || _pt160 == "ipicturedisp" || _pt160 == "ipicture") {
                            _foldPic160 = true;
                        }
                    }
                    emitSetObjectRhs(node.value, _foldPic160);
                }
                std::string _valE = std::move(lastExpr_);
                // Task #43: RHS 是窗体控件属性读 (Set iDlg.Font = SSTabEx1.Font)
                // 时, Fix 023e/089d 兜底只留下裸 hwnd + isComMarker_ — 不消费则
                // &(void*){hwnd} 被当对象指针存进属性, 后续解引用即崩。
                // 与 cgen_assign_com_prop.inc Fix 110i 同一律, 对象属性按 Object 解。
                if (isComMarker_) {
                    _valE = resolveComValue("Object");
                }
                // §56.69 属性 Set 路径: 窗体 `Me` 作为自己 Implements 的接口属性右值
                // (`Set ListView1.DrawCallback = Me` / `Set h.Cb = Me`) 时，emitSetObjectRhs
                // 对窗体 Me 默认发窗口句柄 (`vb6_hwnd_<Form>`)。但 Property Set 形参是
                // `vb6_ivref_<I>*` 时，必须换成同一 TU 的静态薄接口单例
                // `&vb6_ivref_<I>_for_<Form>`；否则被调体拿 HWND 当 `vt` 指针解引用，
                // 实测 Form1 打开即 AV read target=<HWND>。与调用点
                // cgen_expr_call_arg_emit.inc 的 Me→ivref 规则同源。
                if (node.value && node.value->kind == ASTNodeKind::MeExpr
                    && isFormModule_ && !formImplIfaces_.empty()
                    && !_psSym->P().params.empty()) {
                    const std::string _ivTargetC = ivrefCType(
                        _psSym->P().params.back().typeRefName);
                    if (!_ivTargetC.empty()
                        && _ivTargetC.find("**") == std::string::npos) {
                        const std::string _ivMeName = ivrefNameOfCType(_ivTargetC);
                        if (!_ivMeName.empty()
                            && std::find(formImplIfaces_.begin(), formImplIfaces_.end(),
                                         Symbol::toLower(_ivMeName))
                                   != formImplIfaces_.end()) {
                            _valE = "&vb6_ivref_" + cIdent(_ivMeName) + "_for_"
                                  + cIdent(moduleName_);
                        }
                    }
                }
                // Object 形参 (void** ByRef 槽): 对象指针实参包装为 &(void*){...}
                // 复合字面量, 与 cgen_expr 的 ByRef 实参规则一致.
                std::string _arg2 = _valE;
                // Fix 159-E: 实参已是 vb6_VARIANT 时按 value 形参类型解包/直传,
                // 不再无条件套 &(void*){...} 复合字面量。
                //   VBFlexGrid.ctl `Select Case VarType(Value)` 里的
                //   prop_set_CellPicture/CellTag(me, Value) 曾被发成 &(void*){Value}
                //   → VBFlexGrid.c 22824/22827 两条 C2440 (void**→VARIANT 与
                //   (void*){vb6_VARIANT})。
                // 实参**不是** Variant 时维持原发射 (不新增包装): _psSym 可能因跨模块
                // storageKey 命中到别的同名符号, 其 params.back().type 不可信 —
                // prop_set_DataSource(me, void* Value) 曾被误包成
                // vb6_VariantFromValue(Value) → C2172 实参不是指针 ×3。
                bool _valIsVar159 = isVariantSlot(_valE, nullptr)  // P1.3: ast 不可得 (_valE 距 emitSetObjectRhs 超 5 行)
                    || (node.value && node.value->kind == ASTNodeKind::IdentifierExpr
                        && knownVariantVars_.count(Symbol::toLower(
                               static_cast<IdentifierExpr&>(*node.value).name)));
                bool _psValVariant159 = !_psSym->P().params.empty()
                    && _psSym->P().params.back().type == Vb6Type::Variant;
                // Fix 166: 被调方形参是 **ByVal** 对象时, 其 C 形参就是单个指针
                // (VBFlexGrid.ctl:3258 `Property Set Font(ByVal NewFont As StdFont)` →
                // `prop_set_Font(vb6_cls_VBFlexGrid*, vb6_ComIface_Font* NewFont)`),
                // 此时再套 &(void*){...} 等于传"指针的指针"。
                // 只有 ByRef 对象槽 (C 形参 void**) 才需要那层复合字面量。
                // 现场后果 (demo 启动即 0xC0000005, 全靠 /MAP 才查出来):
                //   VBFlexGrid.c:2082 prop_let_Font → prop_set_Font(me, &(void*){NewFont})
                //   → me->PropFont = 复合字面量地址(栈) → 2099 CreateGDIFontFromOLEFont
                //   → Common.c:1068 vb6_ComGetObjectProp(Font, L"hFont") 的 disp 是栈地址、
                //   其首 8 字节恰为 &vb6_UserControl_FontObj → 当成 vtable 调用 →
                //   RIP 落进 .data。**C 里 void** 传成 vb6_ComIface_Font* 只是指针不匹配
                //   警告, 所以编译期全绿、错误数为 0 也照样崩。**别再加回无条件包装。**
                bool _psValByVal166 = !_psSym->P().params.empty()
                    && _psSym->P().params.back().isByVal;
                // Fix 236b: 末形参在**语义层**记成 Variant、但 C 声明是 typed 对象指针
                // (`Property Set SelectedItem(ByVal Value As LvwListItem)` →
                // `prop_set_SelectedItem(cls* me, vb6_cls_LvwListItem* Value)`) 时
                // **不许装箱** —— 否则 VARIANT 结构体被灌进指针槽 → C2440
                // "vb6_VARIANT → vb6_cls_LvwListItem*" (ListView.c:9758/9880/9962/
                // 10255, ImageCombo.c:2317, TreeView.c:1261…)。与 Set 侧
                // cgen_setlet_set_rhs.inc 的 Fix 084n / ai/022 B08f-1 同一条否决规则:
                // 判据看字段/形参的**真实 C 类型**, 不看语义层那档 Variant。
                bool _psValTypedPtr236 = false;
                if (_psValVariant159) {
                    const std::string& _trn236 = _psSym->P().params.back().typeRefName;
                    if (!_trn236.empty()
                        && cTypeForDeclaredTypeName(_trn236) != "vb6_VARIANT") {
                        _psValTypedPtr236 = true;
                    }
                }
                // 账 #257 第二十一层: RHS 是 **COM 调用** (`.ReadProperty("MouseIcon", Nothing)`
                // → `vb6_ComCall(...)`) 时, vb6_ComCall 交回的是**堆 VARIANT***, 而 Property
                // Set 的 C 形参是对象指针 (`void* Value`) —— 裸传过去, 被调体里 `Value.Type`
                // 就把 VARIANT 的第一个 DWORD (vt) 当 vtable 读。
                // 现场 (ComCtlsDemo 启动卡死, DebugBreakProcess 抓栈):
                //   FrameW.c:670  prop_set_MouseIcon(me, vb6_ComCall(_vb6_with_1, L"ReadProperty", …))
                //   → prop_set_MouseIcon 里 `If Value.Type = vbPicTypeIcon` → ComGetIntProp
                //   → ComGetProp → getDispid → ComIsDispatchable → **av 读 0x3** (vt=3)。
                // 与 Set 语句通用路径 (本文件下方 `value = comObjectRefFromCallExpr(value)`)
                // 同一律: 换成 vb6_ComCallObject(...) (内部 UnpackObject + VarFree)。
                // 只在被调形参**不是** Variant 时改道 —— 形参真是 Variant 槽时, 下面
                // Fix 236 那一支要的是整只 VARIANT (boxToVariant), 换成对象指针就错了。
                if (!_psValVariant159 || _psValTypedPtr236) {
                    _valE = comObjectRefFromCallExpr(_valE);
                    _arg2 = _valE;  /* 上面 _arg2 的初值取自改道前的 _valE, 同步回来 */
                }
                // b907: typed-ptr 分支只在形参确实 ByVal（C 侧单指针）时成立。
                // Picture 等名字映射 void*、语义层折 Variant 的 ByRef Property Set
                // （C 侧 void** NewPic）仍须走下面 &(void*){...} 槽地址包装。
                if (_psValTypedPtr236 && _psValByVal166) {
                    _arg2 = _valIsVar159 ? ("vb6_VariantToObjectVal(" + _valE + ")")
                                         : _valE;
                } else if (_valIsVar159 && _psValVariant159) {
                    _arg2 = _valE;
                } else if (_valIsVar159) {
                    _arg2 = "vb6_VariantToObjectVal(" + _valE + ")";
                } else if (_psValVariant159 && _psValByVal166) {
                    // Fix 236: 末形参是**按值 Variant** (`Property Set ImageList(ByVal
                    // Value As Variant)` — CheckBoxW.ctl:1230 / CommandButtonW /
                    // OptionButtonW / UpDown / CoolBar / ToolBar / CbrBand) 而 RHS 不是
                    // Variant 表达式时, 必须装箱。此前三个分支都不接: 不装箱、也不套
                    // `&(void*){...}` (那是 ByRef 对象槽的形状) ⇒ RHS 以 BSTR / 类指针 /
                    // void* 裸传 → C2440 (CheckBoxW.c:2733, PagerForm.c:187 …)。
                    // 装箱走 boxToVariant 这一权威 (按 VB 声明类型选档)。
                    _arg2 = boxToVariant(node.value.get(), _valE);
                } else if (_arg2 != "NULL" && _arg2 != "0" && _arg2[0] != '&'
                           && _arg2.rfind("vb6_ComPack", 0) != 0
                           && !_psValByVal166) {
                    _arg2 = "&(void*){" + _valE + "}";
                }
                // 第一百八十五刀: 接收者是 legacy 视图时问同一枚写读者 (putref_ 档) ——
                // 视图是值结构体 `vb6_iface_<I>`, 拼出来的 `vb6_<I>_prop_set_<m>(视图, …)`
                // 首形参是 `vb6_cls_<I>*` ⇒ C2440。不合(非视图/没那一席/类型不同型)交空串,
                // 下面那一发原样 = 不掩盖。
                std::string _vSetView185 = legacyViewSetterCallExpr(
                    _objE, _ma.memberName, _arg2, "void*", ProcKind::PropertySet);
                // 账 #305 (R4 收口): legacy 那位答空时问新式那一臂 (薄指针 + putref_)。
                if (_vSetView185.empty()) {
                    _vSetView185 = ivrefViewSetterCallExpr(_objE, _ma.memberName, _arg2,
                                                           ProcKind::PropertySet, {},
                                                           node.value.get());
                }
                if (!_vSetView185.empty()) {
                    c_.emitLine(_vSetView185 + ";  /* Set Property (视图直槽) */");
                    return;
                }
                c_.emitLine(_fn + "(" + _objE + ", " + _arg2 + ");  /* Set Property */");
                return;
            }
        }
    }

    // C30-2: TabStrip 集合链写 —— 与 AssignmentStmt 那条同源（两枚码头都要接，
    // 缺一头就是“Let 能写、Set 不能写”这种只有客户端写 `Set` 时才露的洞）。
    if (tryEmitTabStripChainWrite(node.target.get(), node.value.get())) {
        return;
    }

    // Fix 090ae: 链式 COM 默认属性索引写 (P25b helper) — SetStmt 原先缺失该分支,
    // Set Data(Line)(Col) = Dat 的 LHS 被 emitExpr 按链式读生成
    // vb6_VariantFromComResult(vb6_ComCall(...)) = value (非左值) → C2440.
    // 此处分流为 vb6_ComSetPropArg(ComCallObject(...), ...) 链写.
    if (tryEmitChainedComWrite(node.target.get(), node.value.get())) {
        return;
    }

    // 左值求值期间关掉虚表派发 (ai/022 B08e-4 站点⑭: Pattern C/D2 要对这段文本做
    // `prop_get_` -> `prop_let_` 的字符串级改写, 派发表达式会被换成表里不存在的槽字段)
    const bool savedVirtLhs = suppressVirtDispatch_;
    suppressVirtDispatch_ = true;
    // 第396格: 同上 —— 右值读点不再被目标期的左值档连坐。
    const bool savedMemberLvalue = memberLvalue_;
    memberLvalue_ = true;
    emitExpr(*node.target);
    memberLvalue_ = savedMemberLvalue;
    suppressVirtDispatch_ = savedVirtLhs;
    std::string target = std::move(lastExpr_);
    if (isDesignerModule_ && node.target
        && (node.target->kind == ASTNodeKind::IdentifierExpr
            || node.target->kind == ASTNodeKind::WithMemberExpr)) {
        const std::string bareLower = Symbol::toLower(
            node.target->kind == ASTNodeKind::IdentifierExpr
                ? static_cast<IdentifierExpr&>(*node.target).name
                : static_cast<WithMemberExpr&>(*node.target).memberName);
        std::string rtlBare;
        if (designerBareHostPseudoTarget(bareLower, rtlBare)) {
            target = rtlBare;
        }
            }
    if (target == "vb6_UserControl_Extender" || target == "vb6_UserControl_Ambient") {
        emitSetObjectRhs(node.value);
        c_.emitLine("(void)(" + lastExpr_ + ");  /* VB6 Extender/Ambient 只读：忽略不可写回的对象赋值 */");
        return;
    }
    if (target.rfind("vb6_clsFastCollection_Item(", 0) == 0) {
        emitSetObjectRhs(node.value);
        c_.emitLine("(void)(" + lastExpr_ + ");  /* Set Col.Item(i)=obj: 项目集合无 setter，忽略引用重绑 */");
        return;
    }

    // 账 #305 第三百三十五刀: `Set <裸对象变量> = ...` 的目标发射 (typed COM 变量
    // → 裸名) 不立也不清 COM marker; 但**前文残留**的 marker (With 目标求值
    // `_vb6_with_N = GetObjectProp(obj, L"Member")` / 上一条链式语句) 会让
    // isComMarker_ 此处仍为真 ⇒ 把普通对象引用赋值误发成
    // `vb6_ComSetRef(<残留接收者>, <残留成员名>, value)` —— GUISample frmMain
    // `Set ControlNew = .Add(...)` (With ControlFile.CommandBar 块内首条) 实测:
    // 接收者=With 目标、成员=残留的 "Controls" ⇒ Codejock 答 0x80020005 ⇒
    // 未处理错误 13 启动即崩。Set 语义 = 对象引用赋给变量, 永不走默认属性写,
    // 裸标识符目标下的 marker 必然是残留, 直接清。
    if (node.target->kind == ASTNodeKind::IdentifierExpr && isComMarker_) {
        isComMarker_ = false;
        comObjExpr_.clear();
        comMemberName_.clear();
    }

    // 账 #257 第十九层 · 注: `Set .Picture = .Image` 这一形**不在这里另开分支** ——
    // 上面 WithMemberExpr 的读取已经把 target 交成内建全局 (且不打 COM 标记),
    // 于是下方 isComMarker_ 为假, 自然落到本函数末尾那条通用的 `target = value;`
    // 路径, 发出的就是 `vb6_UserControl_Picture = vb6_ComGetObjectProp(...)`。
    // 刻意不再调 emitSetObjectRhs: scripts/check_set_rhs_object_context.ps1 钉着
    // "emitSetObjectRhs 总站点 9 处 = 声明 + 定义 + 7 个发码点", 新增一处即红 (实测踩到过)。

    // COM属性SetRef: Set obj.Property = objRef → vb6_ComSetRef(obj, L"Property", objRef)
    if (isComMarker_) {
        isComMarker_ = false;
        std::string objExpr = std::move(comObjExpr_);
        std::string memberName = std::move(comMemberName_);
        /* 账 #305 第三百四十四刀: 窗体接收者上的 **Public 变量写** (GUISample
         * frmMain:973 `Set frmD.fMain = Me`, frmDocument 声明 Public fMain As frmMain)。
         * 窗体 Public 变量的 C 存储是**裸全局** (frmDocument.c `void* fMain`),
         * 直接赋值; 走 COM SetRef 是拿窗体 HWND 当 IDispatch 派发 —— 宿主 miss
         * 静默丢, 事后对空/garbage 的成员链把进程带走 (实测)。 */
        {
            Symbol* pvVar344 = symTab_.lookupModule(memberName);
            if (!pvVar344) pvVar344 = symTab_.lookup(memberName);
            if (pvVar344 && pvVar344->kind == SymbolKind::Variable && pvVar344->isExternal
                && knownFormModuleNames_.count(Symbol::toLower(pvVar344->sourceModule))) {
                emitSetObjectRhs(node.value);
                if (isComMarker_) resolveComValue("Object");
                std::string v344 = std::move(lastExpr_);
                c_.emitLine(cIdent(pvVar344->name) + " = (void*)" + v344 + ";  /* form Public var Set */");
                return;
            }
        }
    // 动态控件变量 Set i.Picture = Me.imgButton(3): 目标属性名是 Picture 时，
    // Image/PictureBox 控件数组元素作右值要按默认属性 .Picture 取值，不能把 HWND 当 StdPicture 传给 ComSetRef。
    emitSetObjectRhs(node.value, Symbol::toLower(memberName).find("picture") != std::string::npos);
    // COM属性值: 如果右侧是COM属性, 解析为值
    // 账 (Outlook2013 frmMain:830): Set 的右值是**对象** —— 默认档 String 会发
    // vb6_ComGetStringProp (Icons 集合被当 BSTR 取) 再塞进 vb6_ComSetRef ⇒
    // Codejock 答类型不匹配 (Run-time error 13, 启动即弹)。强制 Object 档。
    if (isComMarker_) resolveComValue("Object");
    std::string value = std::move(lastExpr_);
    // Fix <vbeclipse>: SetRef 的第3参是 void* (对象指针), 右侧若是 Variant 表达式
    // (如 .Item(i) — vb6_List_Item 返回 vb6_VARIANT 结构体, SubClass.cls:56
    //   `Set l_View = .Item(i)` → `vb6_ComSetRef(l_View, L"ViewId", vb6_List_Item(...))`
    //   → C2172 "实参不是指针"), 需先提取其中的 IDispatch (VB6: 对象 As Object
    //   由 Variant 槽持有). 裸 Variant 变量取 & 后经 VariantToObject.
    {
        std::string vTrim = value;
        while (vTrim.size() >= 2 && vTrim.front() == '(' && vTrim.back() == ')')
            vTrim = vTrim.substr(1, vTrim.size() - 2);
        if (knownVariantVars_.count(Symbol::toLower(vTrim))) {
            value = "vb6_VariantToObject(&" + value + ")";
        } else if (isVariantSlot(value, nullptr)) {  // P1.3: ast 不可得 (value 距 emitExpr 超 5 行)
            value = "vb6_VariantToObjectVal(" + value + ")";
        }
        // 账 #305 第三百八十六刀: 上面两档漏了**裸 late-bound COM 调用**的右值形态 ——
        // `Set ctl.MouseIcon = PropBag.ReadProperty(...)` 发成 `vb6_ComCall(...)` 返回
        // VARIANT*。本分支既非 knownVariantVars_、`isVariantSlot` 也不认那串文本 ⇒ 原样
        // 塞进 `vb6_ComSetRef` 第3参 (约定 void* = 对象指针)。RTL host 分支把该 VARIANT*
        // 当 IDispatch* → picFromVar 读 vt 字段 (0x0009) 当 vtable → QI 取 [0x9] AV。
        // 通用 Set 路径 (本文件 897) 早用 comObjectRefFromCallExpr 剥这层盒子；此分支同口径。
        value = comObjectRefFromCallExpr(value);
    }
        /* 账 #305 §11.131 (第一百五十刀): 接收者是从**链上取回**的一枚引用
         * (`vb6_ComGetObjectProp` 交回来就归调用方, §11.126) —— 这一站只拿它递一次派发,
         * 没人放 ⇒ 每发链写漏一枚, 中间那枚对象永不 Terminate。
         * 实测 (.temp/k150/p2, 累计 Terminate): A 只取一次又放回 = 2 (干净);
         * B 走一发链写 = 3 (多一枚)。落成临时量、派发完即放。
         * 不占 tempCounter_: 名字用独立的 _rcvN 序, 存量形状零移动 (§11.103 同一条理由)。 */
        const bool rcvOwnedChain = objExpr.rfind("vb6_ComGetObjectProp(", 0) == 0
            || objExpr.rfind("vb6_ComCallObject(", 0) == 0;
        std::string rcvTmp;
        if (rcvOwnedChain) {
            rcvTmp = "_rcv" + std::to_string(setRefRecvSeq_++);
            c_.emitLine("void* " + rcvTmp + " = " + objExpr
                        + ";  /* 链上中间那一枚 (§11.131) */");
        }
        const std::string objCall = rcvOwnedChain ? rcvTmp : objExpr;
        const std::string rcvDrop = rcvOwnedChain
            ? ("vb6_ReleaseObject((void**)&" + rcvTmp + ");") : std::string();
        // 第一百八十五刀: 同一枚写读者 (putref_ 档), 与 Let 那条同一口径。
        const std::string vSetView = legacyViewSetterCallExpr(
            objCall, memberName, value, "void*", ProcKind::PropertySet);
        if (!vSetView.empty()) {
            c_.emitLine(vSetView + ";  /* Property Set (视图直槽) */");
            if (!rcvDrop.empty()) c_.emitLine(rcvDrop);
            return;
        }
        // 账 #305 (R4 收口): With 载体是新式视图时同一问 (临时量已登记 knownIvrefVars_)。
        {
            const std::string vSetViewR4 = ivrefViewSetterCallExpr(
                objCall, memberName, value, ProcKind::PropertySet, {}, node.value.get());
            if (!vSetViewR4.empty()) {
                c_.emitLine(vSetViewR4 + ";  /* Property Set (视图直槽) */");
                if (!rcvDrop.empty()) c_.emitLine(rcvDrop);
                return;
            }
        }
        // §11.283 (第三百零一刀): `Set nObj.P = lObj` ⇒ **91**（真机 P339 E20）。
        // 与 Let 那条同一口径：右值先算（落临时量），接收者是**裸静态对象变量**时
        // 才接闸；链上取回的那枚 (§11.131) 已落 _rcvN，不在此列。
        {
            const std::string lowS283 = Symbol::toLower(objCall);
            const bool bareS283 = !rcvOwnedChain && !lowS283.empty()
                && lowS283.find_first_not_of("abcdefghijklmnopqrstuvwxyz0123456789_")
                       == std::string::npos;
            if (bareS283 && knownObjectVars_.count(lowS283)
                && !knownFormControls_.count(lowS283) && !hostPseudoIsObject(lowS283)) {
                c_.emitLine("{ void* _wv = (void*)" + value + "; if (!(void*)" + objCall +
                            ") vb6_ErrRaiseNumber(91); else vb6_ComSetRef((void*)" + objCall +
                            ", L\"" + memberName + "\", _wv); }  /* COM SetRef (对象接收者 91 闸) */");
                return;
            }
        }
        c_.emitLine("vb6_ComSetRef(" + objCall + ", L\"" + memberName + "\", " + value + ");  /* COM SetRef */");
        if (!rcvDrop.empty()) c_.emitLine(rcvDrop);
        return;
    }

    emitSetObjectRhs(node.value);
    // Set语句: 如果右侧是COM调用返回的VARIANT*, 需要解封为对象
    if (isComMarker_) {
        // COM属性值作为对象引用: vb6_ComUnpackObject(vb6_ComGetProp(...))
        resolveComValue("Object");
    }
    std::string value = std::move(lastExpr_);

    // 账 #258 (§B87) 撤掉了这里那截 P16 事后手术（在发好的 value 文本里 find("vb6_hwnd_") 再截取，
    // 只认 knownWithEventsCtrlVars_ 的目标）—— 那是「Set 的右值该不该折默认属性」这一问的第二份答案。
    // 现在右值发码走 emitSetObjectRhs，`Set cmd = Command1` 直接交出 vb6_hwnd_Command1。

    // 如果ComCall/ComGetProp返回VARIANT*含对象, 需要UnpackObject
    // 使用一体化函数: vb6_ComCallObject 内部完成 UnpackObject+VarFree
    // 账 #255: 这一段原本是就地手改字符串前缀 = 「COM 调用的结果当对象引用用」这一问的第二份
    // 抄本 (With 那一路漏了 VARIANT* 这一档, 于是 Charts 的 `With CtrlNames(i)` 全丢)。
    // 现在两路共用 comObjectRefFromCallExpr；对 vb6_ComCall( 的结果一字不变。
    value = comObjectRefFromCallExpr(value);

    // Fix 037b: 项目类 typed 字段的 Item 属性调用返回 VARIANT, Set 语句需要提取 void* 对象引用.
    // 检测: value 以 "vb6_" 开头且第一个 '(' 恰在 "_prop_get_Item" 之后 → 顶层 Item 调用.
    // 嵌套场景 (如 SomeFunc(obj.Rows(1))) 的第一个 '(' 在 SomeFunc 之后, 不会被误匹配.
    if (value.find("vb6_") == 0
        && value.find("vb6_VariantToObjectVal") == std::string::npos) {
        size_t itemPos = value.find("_prop_get_Item(");
        if (itemPos != std::string::npos) {
            size_t firstParen = value.find('(');
            if (firstParen == itemPos + 15) {  // 15 = strlen("_prop_get_Item")
                value = "vb6_VariantToObjectVal(" + value + ")";
            }
        }
    }
    lastExprNeedsObjectUnpack_ = false;  // 清除标记 (字符串检测已覆盖)

    // P6.3: 早期绑定COM变量赋值: Set fso = CreateObject("X") → fso = (Type*)vb6_ComCreateTyped(L"X", "{IID}")
    // 检查target是否是早期绑定COM变量, 且value是vb6_CreateObject
    if (value.find("vb6_CreateObject(") == 0) {
        // 提取target变量名
        std::string targetLower = target;
        std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
        auto it = knownTypedComVars_.find(targetLower);
        if (it != knownTypedComVars_.end()) {
            const Symbol* comSym = it->second;
            // 生成类型转换: (vb6_ComIface_<Iface>*)vb6_ComCreateTyped(progId, iidStr)
            std::string ifaceName = comSym->name;
            if (comSym->kind == SymbolKind::ComClass && !comSym->comDefaultIfaceName.empty()) {
                ifaceName = comSym->comDefaultIfaceName;
            }
            std::string ifaceType = "vb6_ComIface_" + cIdent(ifaceName);
            // 从vb6_CreateObject(progId)中提取progId参数
            size_t start = value.find('(');
            size_t end = value.rfind(')');
            if (start != std::string::npos && end != std::string::npos && end > start) {
                std::string progIdArg = value.substr(start + 1, end - start - 1);
                std::string iidStr = comSym->comIidStr.empty() ? "" : "\"" + comSym->comIidStr + "\"";
                if (!iidStr.empty()) {
                    value = "(" + ifaceType + "*)vb6_ComCreateTyped(" + progIdArg + ", " + iidStr + ")";
                }
                // 如果没有IID, 降级为后期绑定 (保持vb6_CreateObject)
            }
        }
    }

    // P6.3: 早期绑定COM的vtable调用返回对象 → 自动类型转换
    // vb6_ComVtableGetObject(...) → (Type*)vb6_ComVtableGetObject(...)
    if (value.find("vb6_ComVtableGetObject(") == 0) {
        std::string targetLower = target;
        std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
        auto it = knownTypedComVars_.find(targetLower);
        if (it != knownTypedComVars_.end()) {
            const Symbol* comSym = it->second;
            std::string ifaceName = comSym->name;
            if (comSym->kind == SymbolKind::ComClass && !comSym->comDefaultIfaceName.empty()) {
                ifaceName = comSym->comDefaultIfaceName;
            }
            std::string ifaceType = "vb6_ComIface_" + cIdent(ifaceName);
            value = "(" + ifaceType + "*)" + value;
        }
    }

    // P6.3: 早期绑定COM变量Set Nothing → vb6_ComReleaseTyped
    // (已在前面的Nothing分支处理, 但那里用的是vb6_ReleaseObject)
    // 这里检查target是否是早期绑定变量, 将vb6_ReleaseObject改为vb6_ComReleaseTyped

    // tB Interface 契约 (B04): Set ivref = obj → ivref = &(obj)->__iv_<I>
    // 薄指针 = 对象内该接口槽字段的地址 (D3); Nothing 已是 NULL, 这里不动.
    {
        std::string ivTargetLower = target;
        std::transform(ivTargetLower.begin(), ivTargetLower.end(), ivTargetLower.begin(), ::tolower);
        auto itIv = knownIvrefVars_.find(ivTargetLower);
        if (itIv != knownIvrefVars_.end() && value != "NULL") {
            if (const IfaceView* v = ivLookupIface(itIv->second)) {
                std::string ivValLower = value;
                std::transform(ivValLower.begin(), ivValLower.end(), ivValLower.begin(), ::tolower);
                const bool isClassVar = knownClassVars_.count(ivValLower) != 0;
                const bool isNewExpr = value.find("_New(") != std::string::npos;
                // B06a: RHS 也是接口变量 → 真 QueryInterface（VB6 跨接口 Set 的语义）。
                // QI 成功即已 AddRef（B06a 的 QI 实现负责），失败得到 NULL = Nothing。
                // 目标是裸标识符 (= 过程级接口变量) 才接计数; me->字段 等形式
                // 沿用 B04 的纯赋值改写, 生命周期留给后续批次.
                const bool plainIvTarget = !target.empty() &&
                    target.find_first_not_of(
                        "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
                        == std::string::npos;
                const bool isIvrefVar = knownIvrefVars_.count(ivValLower) != 0;
                if (plainIvTarget && isIvrefVar) {
                    // 账 #305 §B218 第一百三十四刀: 接管问句只有一位主人, 两站都问它 ——
                    // 这一档的右值按上面那条判据就是一枚裸视图变量 (借来的), 问句答 false。
                    emitIvrefQiSet(target, v->name, value,
                                   node.value ? rhsTransfersProjectRef(*node.value, true)
                                              : false);
                    return;
                }
                if (isClassVar || isNewExpr) {
                    // D22-10: 类变量可能是 Nothing —— &NULL->__iv_<I> 算出来是个**非空**野地址
                    // (NULL + offsetof)，紧接着的 AddRef 就会解引用它。New 的返回值恒非空，
                    // 而且对它做三目会让 _New() 求值两次（凭空多创建一个实例），所以守卫只加在
                    // "裸类变量"这条路上。
                    // 账 #305 第二百零四刀: 这一发形状挪给唯一主人 ivrefInstanceViewExpr ——
                    // 逐字节相同，站点不再自己拼 (`Set` 两站 + ByRef 实参站从此同一个答案)。
                    const std::string ivPtr = ivrefInstanceViewExpr(v->name, value, isClassVar);
                    if (plainIvTarget) {
                        emitIvrefRefSet(target, v->name, ivPtr, isNewExpr);
                        return;
                    }
                    value = ivPtr;
                } else if (value.find("vb6_Common_PtrToObj(") != std::string::npos ||
                           value.find("vb6_ObjPtr(") != std::string::npos ||
                           value.find("vb6_ObjPtrDispatchable(") != std::string::npos) {
                    // Fix 215: `Set <接口变量> = PtrToObj(<LongPtr>)` —— 真实 VB6 工程把
                    // 接口引用塞进窗口/控件数据槽、稍后再取回来的标准手法:
                    // ComCtlsDemo Builds/ComCtlsBase.bas:786 `SetWindowSubclass hWnd,
                    // ComCtlsSubclassProcPtr, ObjPtr(This), dwRefData` 存, 回调里
                    // :873 `Dim This As ISubclass` + `Set This = PtrToObj(uIdSubclass)` 取。
                    // 为什么这里不该报 VB4001: C3 的 canonical 接口表示里, **接口引用本身
                    // 就是薄指针** `vb6_ivref_I*` (Fix 213 登记 ISubclass 之后走的就是这条),
                    // 于是 `ObjPtr(<接口变量>)` 拿到的正是薄指针 (已知 Fix 108c-3 的 `.obj`
                    // 改写只针对 legacy 的 `knownIfaceVars_`, 不碰 ivref), 而 Fix 158e 已把
                    // `PtrToObj` 认成返回 void* 的转换助手 ⇒ 两边是同一个值, 圆回来了。
                    // 所以只需把裸指针贴回接口指针类型: 没有偏移问题 (不是 &me->__iv_I)。
                    // 注意放在上面 `isClassVar || isNewExpr` 之后: 真类实例 / New 仍走
                    // 那条带 AddRef 的路, 这里只兜"裸指针往返"这一种形态。
                    //
                    // ⚠ 更正 (2026-10-12): 原先这里**既不 AddRef 也不 Release**, 依据是
                    // "存进去的那 1 次引用在存入时就记在调用方头上, 与 B04/B05 的
                    // AddRef/Release 不重叠" —— **该前提不成立**。存入侧是
                    // `ObjPtr(<ByVal 接口形参>)` + `SetWindowSubclass`, 两条都恒等、
                    // 都不 AddRef, 而那个 ByVal 形参自带的 1 次引用在 SetSubclass 返回时
                    // 就放掉了; 槽里只剩一枚**借用**指针。
                    // 而本函数声明出的局部 ivref 变量在 decl 时就被**无条件**登记
                    // (cgen_localdecl.cpp trackIvrefLocalForRelease / B05), 出过程必发
                    // `This->vt->Release(This)` ⇒ 净 −1: 第一条子类化消息就把
                    // `__refcount` 从 1 打到 0 → `vb6_cls_<C>_Destroy(me)`, 而创建方
                    // (`vb6_StatusBar_CreateStatusBar` 等) 还在栈上用 me ⇒ use-after-free。
                    // 实测 ComCtlsDemo StatusBar UC: 无页堆 = 事后 0xC0000374 堆损坏
                    // (fail-fast, 拿不到栈); 挂 IFEO 全堆页堆后当场 AV ——
                    // `This = &me->__iv_ISubclass` 读**已释放**块 (av read target=0x98b4f38
                    // = me+8, 与 offsetof(__iv_ISubclass)=8 完全吻合)。
                    // 计数口径照 B05 兄弟分支: 存旧值 → 覆盖 → AddRef 新 → Release 旧。
                    const std::string ivCType215 = "vb6_ivref_" + cIdent(v->name) + "*";
                    const std::string ivOld215 = "__ivold" + std::to_string(ivrefSetSeq_++);
                    c_.emitLine("{  /* tB Interface B05: Set " + c3cmt(target) +
                                " = PtrToObj/ObjPtr 往返 (Fix 215) */");
                    c_.indent();
                    c_.emitLine(ivCType215 + " " + ivOld215 + " = " + target + ";");
                    // 账 #305 第四百卅八刀 (S2/路线 B): value 可能是 shadow 句柄 (接口 ObjPtr 现发
                    // vb6_ObjPtrDispatchable)。经 vb6_ShadowToIface 还原成原 ivref —— 非 shadow 时恒等
                    // (未登记组合表 / 任何旧 PtrToObj 往返一字不变)。还原后 target 是正常 ivref，
                    // 上面 AddRef / 下面 ->vt->方法 走的是**裸接口表** (未动)。
                    c_.emitLine(target + " = (vb6_ivref_" + cIdent(v->name) + "*)" +
                                "vb6_ShadowToIface((void*)(" + value + ")));");
                    c_.emitLine("if (" + target + ") " + target + "->vt->AddRef(" + target + ");");
                    c_.emitLine("if (" + ivOld215 + ") " + ivOld215 + "->vt->Release(" + ivOld215 + ");");
                    c_.dedent();
                    c_.emitLine("}");
                    return;
                } else {
                    // Fix 215b: `Set <接口变量> = <返回项目类实例的表达式>` —— VB6 语义是
                    // **QI**: 目标接口由 RHS 对象的实际类决定, 绑不上就运行期报错 13。
                    // 实测 (ComCtlsDemo Builds/ListView/LvwGroups.cls:195):
                    //     Dim This As ISubclass
                    //     Set This = ShadowListView     ' Private Function … As ListView
                    // `ListView` 是工程内 UserControl 且自己 `Implements ISubclass`, 所以
                    // RHS 的 C 表达式是 `vb6_cls_ListView*` (类实例) —— 既不是类变量、
                    // 不是 New、也不是 PtrToObj 裸指针, 于是落到这条最后的 else 报 VB4001
                    // (整个工程只剩这 1 条 error 级诊断)。
                    // canonical 接口表示 (B04) 里薄指针就是 `&obj->__iv_<I>`, 所以取该字段
                    // 地址即可。借一枚 temp 求值一次 —— 形如 `ShadowListView` 的调用内部带
                    // AddRef (ComCtlsObjSetAddRef), 出现两次就多记一笔引用。计数口径照 B05:
                    // 新值 AddRef, 旧值 Release。
                    std::string ivCls215;
                    if (node.value) {
                        std::string nm215;
                        switch (node.value->kind) {
                            case ASTNodeKind::IdentifierExpr:
                                nm215 = static_cast<IdentifierExpr&>(*node.value).name;
                                break;
                            case ASTNodeKind::IndexOrCallExpr: {
                                auto& call215 = static_cast<IndexOrCallExpr&>(*node.value);
                                if (call215.callee && call215.callee->kind == ASTNodeKind::IdentifierExpr)
                                    nm215 = static_cast<IdentifierExpr&>(*call215.callee).name;
                                else if (call215.callee && call215.callee->kind == ASTNodeKind::MemberAccessExpr)
                                    nm215 = static_cast<MemberAccessExpr&>(*call215.callee).memberName;
                                break;
                            }
                            case ASTNodeKind::MemberAccessExpr:
                                nm215 = static_cast<MemberAccessExpr&>(*node.value).memberName;
                                break;
                            default:
                                break;
                        }
                        if (!nm215.empty()) {
                            const Symbol* fs215 = symTab_.lookupModule(nm215);
                            if (!fs215) fs215 = symTab_.lookup(nm215);
                            if (fs215 && !fs215->variableTypeName.empty())
                                ivCls215 = projectClassNameOf(fs215->variableTypeName);
                        }
                        if (ivCls215.empty()) ivCls215 = inferClassTypeOfExpr(*node.value);
                    }
                    // 账 #305 §B221 (形①): RHS 的值**已经是接口视图** —— `Set <接口槽> =
                    // MakeDirect()` 这种「返回工程内接口的调用」。上面那条类型名问句会把
                    // 接口名当工程类名答，于是下面铸出一枚根本不存在的 `vb6_cls_<接口名>`
                    // 再去取 `__iv_` 槽（实测两台同红 = cl C2039）。视图→视图的正答案只有
                    // B06a 那一条，且已挪成 emitIvrefQiSet 一位主人；目标不是裸标识符
                    // (me->字段 那一形) 时沿用上面 B04 的纯赋值口径，不另立第三条。
                    if (node.value) {
                        std::string ivView221 = ifaceViewOfExpr(*node.value);
                        if (!ivView221.empty()) {
                            if (plainIvTarget) {
                                // 账 #305 §B218 第一百三十四刀: 这一档的右值是「返回工程内接口的调用」
                                // ⇒ 交出来的那枚薄指针自带对价, 视图腿② QI 完当场交回 (问句同 刀3/刀4)。
                                emitIvrefQiSet(target, v->name, value,
                                               rhsTransfersProjectRef(*node.value, true));
                                return;
                            }
                            value = "(" + ivrefCType(v->name) + ")" + value;
                        }
                    }
                    if (!ivCls215.empty()) {
                        const std::string ivCType215 = "vb6_ivref_" + cIdent(v->name) + "*";
                        const std::string clsPtr215  = "vb6_cls_" + cIdent(ivCls215) + "*";
                        const std::string ivOld215  = "__ivold" + std::to_string(ivrefSetSeq_);
                        const std::string ivTmp215  = "__ivtmp" + std::to_string(ivrefSetSeq_);
                        ivrefSetSeq_++;
                        c_.emitLine("{  /* tB Interface B05: Set " + c3cmt(target) + " = <" + ivCls215 +
                                    " 实例> (Fix 215b: 取 __iv_ 槽) */");
                        c_.indent();
                        c_.emitLine(ivCType215 + " " + ivOld215 + " = " + target + ";");
                        c_.emitLine("void* " + ivTmp215 + " = (void*)(" + value + ");");
                        c_.emitLine(target + " = " + ivTmp215 + " ? &((" + clsPtr215 + ")" + ivTmp215 +
                                    ")->__iv_" + cIdent(v->name) + " : NULL;");
                        c_.emitLine("if (" + target + ") " + target + "->vt->AddRef(" + target + ");");
                        c_.emitLine("if (" + ivOld215 + ") " + ivOld215 + "->vt->Release(" + ivOld215 + ");");
                        c_.dedent();
                        c_.emitLine("}");
                        return;
                    }
                    // 账 #305 新账: `Set <接口变量> = <Variant/Object 里装的对象>` —— VB6 语义是
                    // **运行期 QI** (目标接口由实例的实际类决定, 不符 = 错误 13)。C 侧已有
                    // 「运行期那一枚实例 → 本接口视图」的唯一主人 `vb6_ivref_<I>_from_class`
                    // (emitIvrefIfaceViewFrom, 与 For Each 视图站同一发), 这里只要把 Variant
                    // 拆成 (包装器 → 类名 + 裸实例) 即可。真实夹具: iface_wrap `Set f = v`
                    // (v Variant 往返 Impl) / BalloonTooltips mdlSubclass `Set Subclass = vSubclass`
                    // (ByVal Variant 形参)。
                    // 次序是判据: 先问类名 (ClassNameA 内部走 IsBoxed 三闸, 对裸 HWND /
                    // 外部 IDispatch 安全), 名字非空才敢 GetInstance (它头一句是 obj->vtable 裸读)。
                    // 认不出 / 不动这一族接口 = **运行期 13 Type mismatch**, 目标槽保持原值 ——
                    // 真 VB6 探针 (.temp/vb6probe_neg, VB6Mini 编) 四条读数:
                    //   实现类实例(Variant/Object)=0 / 未实现类(Variant)=13 / 外部
                    //   CreateObject("Scripting.Dictionary")(Variant/Object)=13 / Nothing=0;
                    // 探针里 13 之后 `f Is Nothing=False` ⇒ 整条语句被放弃, 不是清空。
                    if (node.value && !allImplementationClasses(v->name).empty()) {
                        bool rhsVariant = isDefinitelyVariantExpr(*node.value);
                        bool rhsObject = false;
                        if (!rhsVariant && node.value->kind == ASTNodeKind::IdentifierExpr) {
                            rhsObject = knownObjectVars_.count(Symbol::toLower(
                                static_cast<IdentifierExpr&>(*node.value).name)) != 0;
                        }
                        if (rhsVariant || rhsObject) {
                            const std::string ivSeq = std::to_string(ivrefSetSeq_++);
                            const std::string ivBox = "__ivbox" + ivSeq;
                            const std::string ivName = "__ivname" + ivSeq;
                            const std::string ivViewVar = "__ivview" + ivSeq;
                            const std::string ivView = ivrefIfaceViewFromFn(v->name) + "("
                                + ivName + " ? vb6_ComObject_GetInstance(" + ivBox
                                + ") : (void*)0, " + ivName + ")";
                            c_.emitLine("void* " + ivBox + " = "
                                + (rhsVariant ? "vb6_VariantToObjectValChecked(" + value + ")" : value)
                                + ";  /* Set " + target + ": " + (rhsVariant ? "Variant" : "Object")
                                + " 里的对象 */");
                            c_.emitLine("const char* " + ivName
                                + " = vb6_ComObject_ClassNameA(" + ivBox + ");");
                            c_.emitLine("vb6_ivref_" + cIdent(v->name) + "* " + ivViewVar
                                + " = " + ivView + ";");
                            c_.emitLine("if (!" + ivViewVar + ") {  /* VB6 真值: 非实现者/外部对象 = 13 */");
                            c_.indent();
                            c_.emitLine("vb6_RaiseError(13, vb6_BSTR_FromStr(L\"Type mismatch\"));");
                            c_.dedent();
                            c_.emitLine("} else {");
                            c_.indent();
                            if (plainIvTarget) {
                                emitIvrefRefSet(target, v->name, ivViewVar, false);
                            } else {
                                c_.emitLine(target + " = " + ivViewVar + ";  /* 视图直槽 (B04 口径) */");
                            }
                            c_.dedent();
                            c_.emitLine("}");
                            return;
                        }
                    }
                    diag_.error(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                        "Interface binding: Set " + target + " = <expr> needs a class instance,"
                        " New, or another interface value on the right side"
                        " (tB Interface " + v->name + ")");
                }
            }
        }
    }

    // tB Interface B06b: Set <工程类变量> = <接口变量> → 下行转换。
    // 用按类导出的 vb6_iv_from_iv_<C> 验明正身（薄指针所属实例的槽表是 C 那个 TU 的
    // static const 对象，使用点比不了地址 → 绝不能写裸强转）；命中才 AddRef ——
    // 类变量那一遍引用按 D21-5 的不变式永不释放，不加码的话接口侧 Release 到 0
    // 会把对象从这个类变量脚下抽走。
    {
        std::string dcTgt = target, dcRhs = value;
        std::transform(dcTgt.begin(), dcTgt.end(), dcTgt.begin(), ::tolower);
        std::transform(dcRhs.begin(), dcRhs.end(), dcRhs.begin(), ::tolower);
        auto itDcCls = knownClassVars_.find(dcTgt);
        const bool dcPlain =
            !target.empty() && target.find_first_not_of(
                "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
                == std::string::npos &&
            !value.empty() && value.find_first_not_of(
                "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_")
                == std::string::npos;
        if (itDcCls != knownClassVars_.end() && knownIvrefVars_.count(dcRhs) && dcPlain) {
            const std::string dcClsC = cIdent(itDcCls->second);
            c_.emitLine("{  /* tB Interface B06b: Set " + target + " = downcast of " + value + " */");
            c_.indent();
            c_.emitLine("void* __ivdown = vb6_iv_from_iv_" + dcClsC + "(" + value + ");");
            c_.emitLine(target + " = (vb6_cls_" + dcClsC + "*)__ivdown;");
            c_.emitLine("if (" + target + ") " + value + "->vt->AddRef(" + value + ");");
            c_.dedent();
            c_.emitLine("}");
            return;
        }
    }

    // P6.4: 接口引用赋值: Set ifaceRef = obj → ifaceRef = vb6_iface_IFoo_wrap_<Impl>(obj)
    // 账 #305 新账 #464: wrap 名带上实现类 —— 一枚 legacy 接口的**表**是工程级一份, 而**包装**
    // 必须一枚实现类一份 (它填的是 `vb6_vtbl_<I>_for_<Impl>`)。名字不带实现者时, N 枚类就发
    // N 份同名函数 (C2084), 与从前那 N 份同名 typedef (C2011) 是同一处漏的两半。
    {
        std::string targetLower = target;
        std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
        // 账 #305 第二百一十五刀: 这一问改问**那位名册主人** —— 站点自己查那张名册只认裸名，于是
        // 「字段槽」那一档 (`me->m_lv`) 在这站落空、裸拷贝实例指针进值结构体槽 = cl C2440；改问主人
        // 之后 `me->` 那一层由主人一处剥掉，与覆写腿② 那道闸同一次查表、同一个答案。
        std::string ifaceName = slotLegacyIfaceViewName(targetLower);
        if (!ifaceName.empty()) {
            // `_New()` 那个形: 类名已经烘在 C 表达式里 (`vb6_cls_<Impl>_New()`), 摘出来就是实现者
            auto classOfNewExpr = [](const std::string& e) -> std::string {
                const std::string head = "vb6_cls_";
                size_t p = e.find(head);
                if (p == std::string::npos) return std::string();
                size_t s = p + head.size();
                size_t q = e.find("_New()", s);
                if (q == std::string::npos) return std::string();
                return e.substr(s, q - s);
            };
            // 如果右侧值包含_New()或是指向类实例的变量, 包装为接口引用
            std::string implCls = classOfNewExpr(value);
            if (!implCls.empty()) {
                value = legacyIfaceWrapFn(ifaceName, implCls) + "(" + value + ")";
            } else {
                // 简单变量引用: value可能是类实例指针变量名
                std::string valLower = value;
                std::transform(valLower.begin(), valLower.end(), valLower.begin(), ::tolower);
                auto itCls = knownClassVars_.find(valLower);
                if (itCls != knownClassVars_.end()) {
                    value = legacyIfaceWrapFn(ifaceName, itCls->second) + "(" + value + ")";
                } else {
                    // P6.4+: RHS 是 Variant (ByRef 参数/表达式), 只含对象引用.
                    // 需唯一实现类才能安全 cast:
                    //   vb6_iface_IFoo_wrap_<Impl>((vb6_cls_Impl*)vb6_VariantToObjectVal(<var>))
                    // 生成的串已含 "vb6_VariantToObjectVal", Fix 038b-6 下方守卫会跳过,
                    // 不会二次转换. 无唯一实现类时无法推断 → 报编译错误 (绝不静默误编).
                    bool rhsIsVariant = isVariantSlot(value, nullptr);  // P1.3: ast 不可得 (value 距 emitExpr 超 5 行)
                    // ByRef Variant 参数解引用形式 "(*vName)": cExprIsVariant 剥掉前导
                    // '(' 检测不到 ("*vName)" 无前缀命中). 用 AST 标识符兜底判定.
                    if (!rhsIsVariant && node.value
                        && node.value->kind == ASTNodeKind::IdentifierExpr) {
                        auto& idv = static_cast<IdentifierExpr&>(*node.value);
                        std::string vl = idv.name;
                        std::transform(vl.begin(), vl.end(), vl.begin(), ::tolower);
                        if (knownVariantVars_.count(vl)) rhsIsVariant = true;
                    }
                    if (rhsIsVariant) {
                        const std::string impl = singleImplementationClass(ifaceName);
                        if (impl.empty()) {
                            diag_.error(DiagnosticID::CodeGenUnsupportedFeature, SourceLocation{},
                                "P6.4: Set <interface> = Variant 需要接口 '" + ifaceName +
                                "' 在全项目有唯一实现类, 当前无法推断转换类型; "
                                "可将 RHS 改为 objptr/类型化对象变量后重试");
                        } else {
                            value = legacyIfaceWrapFn(ifaceName, impl) +
                                    "((vb6_cls_" + cIdent(impl) +
                                    "*)vb6_VariantToObjectVal(" + value + "))";
                        }
                    }
                }
            }
        }
    }

    // Fix 010r-16: Set 语句中, 当 LHS 是非左值的 COM 调用或 Property Get
    // (常见于 With-block 跨模块成员: Set .Request = value, Set dict.Item(k) = v)
    // 重写为 vb6_ComSetProp / vb6_ComSetPropArg / prop_set_ 调用.
    if (tryRewriteCOMLvalue(target, value, node.value.get(), /*isSet=*/true)) {
        return;
    }
