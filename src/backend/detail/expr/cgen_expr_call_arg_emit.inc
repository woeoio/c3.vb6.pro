// cgen_expr_call_arg_emit.inc - visit(IndexOrCallExpr&) 函数体片段：位置实参发射（一）—— UDT 打包、Declare ANSI 与 ByRef 取地址（位于实参 for 循环内）
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1771~2136 行，逐行未改。

    for (size_t i = 0; i < node.positional.size(); i++) {
        // Fix 142: 省略的位置实参 (VB6 Foo a, , c) — 按形参缺省值填充, 不发射
        // 占位表达式 (占位 0/Empty 会覆盖缺省值, 且 _has_ 标志会被误判为已传).
        if (!calleeIsBuiltin && !calleeIsDeclare && i < calleeParams.size()
            && node.omittedArgs.count(i)) {
            const auto& op142 = calleeParams[i];
            std::string odefVal142;
            if (op142.hasDefaultValue && !op142.defaultValueExpr.empty()) {
                odefVal142 = op142.defaultValueExpr;
            } else {
                odefVal142 = defaultValueForParam(op142);
            }
            if (op142.isByVal || op142.isParamArray) {
                args.push_back(odefVal142);
            } else {
                std::string ocType142 = mapType(op142.type);
                if (op142.type == Vb6Type::Variant || op142.type == Vb6Type::Empty
                    || op142.type == Vb6Type::Null || op142.type == Vb6Type::Object) {
                    args.push_back("&(" + ocType142 + "){0}");
                } else {
                    args.push_back("&(" + ocType142 + "){" + odefVal142 + "}");
                }
            }
            continue;
        }
        // Fix 090q: 实参是「返回 UDT 的函数调用」→ Declare As Any ByRef 打包须传
        // 临时 UDT 地址 (void*)&(vb6_type_X){...}; 否则强转 struct 值 → C2440
        // (cZipArchive pvVfsSetEof: SetFileTime ..., pvToFileTime(...) As Any)
        std::string argUdtRetCType090q;
        if (node.positional[i] && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& nc090q = static_cast<IndexOrCallExpr&>(*node.positional[i]);
            if (nc090q.callee && nc090q.callee->kind == ASTNodeKind::IdentifierExpr) {
                auto& nid090q = static_cast<IdentifierExpr&>(*nc090q.callee);
                auto it090q = funcUdtRetCType_.find(Symbol::toLower(nid090q.name));
                if (it090q != funcUdtRetCType_.end()) argUdtRetCType090q = it090q->second;
            }
        }
        // 形参是对象类型 (Object/Control) 且实参是窗体控件标识符时, 抑制默认属性
        // 解析: VB6 把控件作为对象引用传递, 而非默认属性值. 否则 ByRef Object
        // 实参生成默认属性 (BSTR) 指针, 被调方 *objControl 读到 VARIANT.vt
        // (如 VT_BSTR=8) → 运行期崩溃 (BalloonTooltips cTT.CreateToolTip).
        bool savedSuppressProp = suppressDefaultProp_;
        // 账 #278 §B113: `Load/Unload <窗体名>` 的实参站在**对象位**，VB6 不取默认属性。
        // 下面那一支只在"被调方形参声明为 Object"时抑制，而内置的 load/unload 没有
        // calleeParams ⇒ 走不到；实测窗体模块里 `Unload 自己那枚窗体名` 交出的是
        // `vb6_GetControlText(vb6_hwnd_X)`（Caption 的 BSTR）塞进 `vb6_UnloadForm` 的 void* 槽，
        // 而同一句写成 `Unload Me` 一直是 `vb6_hwnd_X` —— 这一支把两者并成同一条答案
        // （抑制后走唯一出口 ctrlObjectRefExpr，与 Set 的右值同闸，账 #258）。
        // 只认工程内窗体名：控件名（`Unload Picture1`）今天交什么继续交什么，不在本账范围。
        if ((callee == "vb6_LoadForm" || callee == "vb6_UnloadForm")
            && node.positional[i] && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
            std::string formArg2113 = Symbol::toLower(
                static_cast<IdentifierExpr&>(*node.positional[i]).name);
            if (knownFormModuleNames_.count(formArg2113)) suppressDefaultProp_ = true;
        }
        if ((callee == "vb6_LoadForm" || callee == "vb6_UnloadForm")
            && node.positional[i] && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
            // `Load Me.cmdList(i)` / `Unload Frame(i)`: 实参是控件数组元素对象,
            // 不能折默认属性（否则 ReadProperty/Text 被送去 Load）。
            auto& ixArg = static_cast<IndexOrCallExpr&>(*node.positional[i]);
            std::string caNameArg;
            if (ixArg.callee && ixArg.callee->kind == ASTNodeKind::IdentifierExpr) {
                caNameArg = static_cast<IdentifierExpr&>(*ixArg.callee).name;
            } else if (ixArg.callee && ixArg.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& maArg = static_cast<MemberAccessExpr&>(*ixArg.callee);
                if (maArg.object && maArg.object->kind != ASTNodeKind::IndexOrCallExpr) {
                    bool baseSelf = (maArg.object->kind == ASTNodeKind::MeExpr);
                    if (maArg.object->kind == ASTNodeKind::IdentifierExpr) {
                        std::string bl = Symbol::toLower(static_cast<IdentifierExpr&>(*maArg.object).name);
                        baseSelf = (bl == "me" || bl == "usercontrol"
                                    || bl == Symbol::toLower(moduleName_)
                                    || (!knownFormName_.empty() && bl == knownFormName_));
                    }
                    if (baseSelf) caNameArg = maArg.memberName;
                }
            }
            if (!caNameArg.empty() && knownControlArrays_.count(Symbol::toLower(caNameArg)))
                suppressDefaultProp_ = true;
        }
        // 账 #305 第三百八十七刀: 形参是**标准控件类** (`As ListBox`/`As ComboBox`/…)
        // 与 `As Object` 同档对象槽 —— VB6 `Sub SetScroll(ByVal lBx As ListBox)` +
        // `Call SetScroll(lstListCheckBox)` 交出的是控件对象引用 (callee 里 `lBx.hWnd`
        // 有主人), 不是默认属性 (.Text 的 BSTR)。语义层 `As ListBox` 未收进
        // vb6BuiltinObjTypes (semantic_analyzer_typeref.cpp:70 只列 Control/Form/
        // IPicture/…), 折成 Vb6Type::Variant → 原来那条 `== Object` 判据挡不住 →
        // 实参被解成 `vb6_GetControlText(vb6_hwnd_lstListCheckBox)` 塞进 void* 形参,
        // callee 里 `lBx.hWnd` 打到 BSTR 指针上, 宿主模型既不认窗口也不认 host
        // → trace 满屏 `ComGetProp "hWnd" not found` (CheckBoxCombo demo b803 一路)。
        // 判据在此处补一条: calleeParams[i].typeRefName 落在标准控件类名集合
        // (对齐 cgen_base.cpp:controlTypeFromName 那张表; 本 .inc 是函数体片段、
        // 无处放 forward decl, 故本地内联一份、名单一致)。语义层那张表刻意不动:
        // 扩 vb6BuiltinObjTypes 会连带 mapTypeRef/resolveTypeRef 全线, 有遮蔽
        // 同名工程类的风险; 本判据只在 caller 实参发射一处生效, 面最小。
        static const std::unordered_set<std::string> kStdCtrlClassLower387 = {
            "commandbutton","textbox","label","checkbox","optionbutton",
            "listbox","combobox","hscrollbar","vscrollbar","frame","timer",
            "picturebox","image","updown"
        };
        const bool paramObjLike387 = i < calleeParams.size() && (
            static_cast<Vb6Type>(static_cast<uint16_t>(calleeParams[i].type)
                 & ~static_cast<uint16_t>(Vb6Type::Array)) == Vb6Type::Object
            || kStdCtrlClassLower387.count(Symbol::toLower(calleeParams[i].typeRefName)) > 0);
        if (paramObjLike387
            && node.positional[i] && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
            std::string idLower = Symbol::toLower(
                static_cast<IdentifierExpr&>(*node.positional[i]).name);
            if (knownFormControls_.count(idLower) || knownWithEventsCtrlVars_.count(idLower)) {
                suppressDefaultProp_ = true;
            }
        }
        /* 控件数组元素作实参 (`GetWord(TxtShow(Index), pos)`, 形参 `As TextBox`) 与
         * 裸控件名同一档: VB6 交的是控件对象引用, 不是元素默认属性 `.Text`。
         * 旧发码把 `TxtShow(Index)` 折成 `.Text` 的 BSTR 再装进 VARIANT 传给
         * `void** txt`, 被调方 `*txt` 读到的不是控件句柄 -> MouseMove 悬停即
         * 0xC0000005 (API_Bible MyMultiTextBox.GetWord)。 */
        if (paramObjLike387 && node.positional[i]
            && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& ixArg387 = static_cast<IndexOrCallExpr&>(*node.positional[i]);
            bool isCtrlArrElemArg387 = false;
            if (ixArg387.callee && ixArg387.callee->kind == ASTNodeKind::IdentifierExpr) {
                const std::string caLower387 = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*ixArg387.callee).name);
                if (knownControlArrays_.count(caLower387)) isCtrlArrElemArg387 = true;
            } else if (ixArg387.callee && ixArg387.callee->kind == ASTNodeKind::MemberAccessExpr) {
                auto& maArg387ca = static_cast<MemberAccessExpr&>(*ixArg387.callee);
                const std::string caLower387 = Symbol::toLower(maArg387ca.memberName);
                const std::string formScope387 = maArg387ca.object
                    ? formNameOfRefExpr(*maArg387ca.object) : std::string();
                if ((!formScope387.empty()
                     && ctrlArrayElemDefaultProp(formScope387, maArg387ca.memberName).folds)
                    || (formScope387.empty() && knownControlArrays_.count(caLower387))) {
                    isCtrlArrElemArg387 = true;
                }
            }
            if (isCtrlArrElemArg387) suppressDefaultProp_ = true;
        }
        /* 账 #305 第65刀: 同一档的跨窗体形 (`Call f(frmMain.picAsh)` 传 Object 形参) ——
         * 交控件对象本身, 不折默认属性。 */
        if (paramObjLike387 && node.positional[i]
            && node.positional[i]->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maArg387 = static_cast<MemberAccessExpr&>(*node.positional[i]);
            if (maArg387.object) {
                const std::string formArg387 = formNameOfRefExpr(*maArg387.object);
                if (!formArg387.empty()
                    && findExternalFormControl(formArg387, maArg387.memberName) != nullptr) {
                    suppressDefaultProp_ = true;
                }
            }
        }
        // 账 §42: 形参是**工程内 UserControl**（`ByRef tudSource As pdSpinner`）时与 Object 同档。
        // 判据问 cParamClassPtrType —— "这个槽收不收类实例指针"的唯一口径：类形参在语义层被
        // 折成 Variant，typeRefName 是空的，只有它答得出 `vb6_cls_X*`。
        std::string ucParamCls;
        if (i < calleeParams.size() && node.positional[i]
            && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
            const std::string slotCls042 = cParamClassPtrType(calleeParams[i]);
            if (slotCls042.compare(0, 8, "vb6_cls_") == 0) {
                std::string cls042 = slotCls042.substr(8);
                while (!cls042.empty() && cls042.back() == '*') cls042.pop_back();
                const std::string idLowerUc = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*node.positional[i]).name);
                if (knownFormControls_.count(idLowerUc) && findUserControlSpec(cls042)) {
                    suppressDefaultProp_ = true;
                    ucParamCls = cls042;
                }
            }
        }
        {
            // b878: 被调方是 ByRef 数组形参时，整体数组实参要让 prelude 发载体左值本身
            // （即使是 2D 动态数组，也不能在实参位被折成 vb6_VariantArray 临时对象），
            // 否则下方只能对临时值取址，调用方数组槽永远不被 Clear/ReDim 写回。
            bool savedWholeArrLv = wholeArrayLvalue_;
            if (i < calleeParams.size() && node.positional[i]
                && (static_cast<uint16_t>(calleeParams[i].type) & static_cast<uint16_t>(Vb6Type::Array))
                && isWholeArrayRef(node.positional[i].get())) {
                wholeArrayLvalue_ = true;
            }
            emitExpr(*node.positional[i]);
            wholeArrayLvalue_ = savedWholeArrLv;
        }
        suppressDefaultProp_ = savedSuppressProp;
      // COM属性标记残留: MsgBox dic.Count 等场景 — 参数是COM属性读取但标记未被消费
        // 统一用后期绑定(IDispatch), 避免vtable签名不匹配问题
        if (isComMarker_) {
            isComMarker_ = false;
            std::string objExpr = std::move(comObjExpr_);
            std::string memName = std::move(comMemberName_);
            // Fix <vbeclipse>: COM 成员访问的接收者是 Variant 时先提取对象指针。
            //   obj_dispatch 只在 knownVariantVars_ 分支 (P24-04) 包了
            //   vb6_VariantToObject(&var); 落到 typed/object 分支的 Variant 局部
            //   变量 (如 ucTabStrip.ctl For-Each 推断对象名?? l_Tab As Variant
            //   保存 Tab 对象, .Left/.Width 读) 会裸交给 vb6_ComGet*Prop → C2172
            //   "实参不是指针" (ucTabStrip.c 312/314/387). 函数调用结果也是
            //   Variant (vb6_List_Item(...)) 时用 vb6_VariantToObjectVal 提取.
            {
                std::string ojTrim = objExpr;
                while (ojTrim.size() >= 2 && ojTrim.front() == '(' && ojTrim.back() == ')')
                    ojTrim = ojTrim.substr(1, ojTrim.size() - 2);
                std::string ojLower = Symbol::toLower(ojTrim);
                if (knownVariantVars_.count(ojLower)) {
                    objExpr = "vb6_VariantToObject(&" + objExpr + ")";
                } else if (isVariantSlot(objExpr, nullptr)
                           && !isObjectReturningCallText293(objExpr)) {  // P1.3: ast 不可得 (objExpr 为成员/局部缓存)
                    // 账 §11.294: 接收者已经是**对象指针**（ComCallObject / ComGetObjectProp /
                    // 返回对象的调用）时不能再套 VariantToObjectVal —— 那收的是整只 vb6_VARIANT。
                    objExpr = "vb6_VariantToObjectVal(" + objExpr + ")";
                }
            }
            if (isEarlyBoundCom_ && earlyBoundSym_) {
                isEarlyBoundCom_ = false;
                const Symbol* comSym = earlyBoundSym_;
                earlyBoundSym_ = nullptr;
                bool rawArgDone = false;
                if (isRawVtableSymbol(comSym)) {
                    ComSigView svRawArg = comSigViewOf(comSym, memName);
                    std::string rawGetArg;
                    if (svRawArg.isGet
                        && emitRawVtableGetterExpr(comSym, objExpr, memName, svRawArg.sig, rawGetArg)) {
                        isComMarker_ = false;
                        lastExpr_ = rawGetArg;
                        rawArgDone = true;
                    }
                }
                if (!rawArgDone) {
                    std::string getter = comGetterExpr(comSigViewOf(comSym, memName), objExpr, memName);
                    // 表里没有确认的 getter ⇒ 这枚成员读按 VARIANT 收（原本就是这条兜底）。
                    lastExpr_ = getter.empty()
                        ? "vb6_VariantFromComResult(vb6_ComGetProp(" + objExpr + ", L\"" + memName + "\"))"
                        : getter;
                }
            } else {
                lastExpr_ = "vb6_VariantFromComResult(vb6_ComGetProp(" + objExpr + ", L\"" + memName + "\"))";  /* P25: late-bound VARIANT */
            }
        }
        std::string argVal = std::move(lastExpr_);
        // 账 §42: 工程内 UC 形参收的是**实例指针**（`vb6_cls_<UC>*`），不是宿主窗口句柄 ——
        // 设计槽 `vb6_hwnd_<名>` 存的是 vb6_UC_HostCreate 交回来的窗口，直接塞进类指针槽
        // 会让被调方把 HWND 当结构体解引用。只改这一格（实参位），With/成员接收者那一族
        // 的存量发码一字不动。
        // 形状只在 ucInstanceThisPtrExpr 里拼一次 (账 #191 续: expr/ 不手拼 vb6_UC_InstanceOf)。
        if (!ucParamCls.empty() && argVal.rfind("vb6_hwnd_", 0) == 0) {
            argVal = ucInstanceThisPtrExpr("vb6_cls_" + cIdent(ucParamCls) + "*", argVal);
        }
        /* Fix 296 / 4b: 实参位上的 Extender 成员读也走实例入口 (CoolBar.ctl
           `RaiseEvent HeightChanged` 发成 `onHeightChanged(h, Extender.Height)`,
           实测 ComCtlsDemo 1 处)。换道放在**捕获的那一刻** —— boxIntoLateSlot /
           VariantToString / wrapToBSTR / boxToVariant 那一层包装全在下面, 于是包装套在
           读入口**外面**, 与 4a "外层 vb6_ChkInt 照旧套着" 同款。 */
        argVal = extenderMemberReadExpr(argVal);
        // b910: StdPicture / IPictureDisp 变量传给整数/句柄形参 (如 DrawIconEx 的 hIcon
        // As Long): VB6 折对象默认成员 StdPicture.Handle，C 侧必须取 IPicture::get_Handle，
        // 不能把 IPicture* 指针当 HICON 传 (vkListBox.DrawItemIcon 文件/文件夹/磁盘图标全丢)。
        if (i < calleeParams.size() && !argVal.empty()
            && argVal.find("vb6_PictureHandleOf") == std::string::npos
            && (calleeParams[i].type == Vb6Type::Long || calleeParams[i].type == Vb6Type::Integer
                || calleeParams[i].type == Vb6Type::LongPtr)) {
            std::string pv = argVal;
            bool pvOk = !pv.empty() && (std::isalpha((unsigned char)pv[0]) || pv[0] == '_');
            for (char ch : pv) {
                if (!(std::isalnum((unsigned char)ch) || ch == '_' || ch == '.' || ch == '>' || ch == '-')) { pvOk = false; break; }
            }
            if (pvOk) {
                for (char& ch : pv) ch = (char)std::tolower((unsigned char)ch);
                if (knownPictureVars_.count(pv))
                    argVal = "(int64_t)(intptr_t)vb6_PictureHandleOf((void*)(" + argVal + "), (int32_t*)0)";
            }
        }
        // Fix RND-SEQ: `Rnd(v)` / `Randomize v` 的种子在 VB6 运行期按 Variant→double 取
        // (rtcRandomize 收 VARIANT*, rtcRandomNext 收 Single)。这两枚内置没登记
        // calleeParams (见 builtin_funcs.inc 的说明), 所以 Variant 实参在这里显式提值 ——
        // 否则把 vb6_VARIANT 结构体直接塞进 double 形参 = C2440。
        if (i == 0 && (callee == "vb6_Rnd" || callee == "vb6_Randomize")
            && i < node.positional.size() && node.positional[i]
            && argVal.find("vb6_VariantToDouble(") == std::string::npos
            && isVariantSlot(argVal, node.positional[i].get())) {
            argVal = "vb6_VariantToDouble(" + argVal + ")";
        }
        // 账 #305 第一百七十二刀 站B = 实例递进 legacy 接口的**视图形参**那一档。视图
        // (`vb6_iface_<I> { vtbl; obj; }`) 是一枚值结构体，C 里没有任何转换能把裸实例
        // `vb6_cls_<Impl>*` 喂进去 (实测 Ray.vbp: Sphere.c(146) / Plane.c(83) / Disk.c(110) /
        // Cylinder.c(76) 各一发 C2440 = `CalculateHitColor Objects, Me, …` 对着
        // `vb6_iface_RayTraceable TargetObj`)。包装那一发今天已有唯一主人 `legacyIfaceWrapFn`
        // (第一百六十六刀收的口，`Set <视图> = <实例>` 那三臂都在用它) ⇒ 本刀只给它添第二个读者，
        // 不在赋值/实参两条支上各拼一种名字。实现者名单问 `allImplementationClasses`: 实参那枚类
        // 不在名单里就**原样直交** —— 宁可留着 cl 那一声响，也不许凭空铸一枚没定义的 `_wrap_` 名。
        if (i < calleeParams.size() && node.positional[i]) {
            const std::string iface172b = cParamLegacyIfaceSlotName(calleeParams[i]);
            if (!iface172b.empty()) {
                const std::string impl172b = inferClassTypeOfExpr(*node.positional[i]);
                if (!impl172b.empty() && Symbol::toLower(impl172b) != Symbol::toLower(iface172b)) {
                    bool knowsImpl = false;
                    for (const std::string& c : allImplementationClasses(iface172b)) {
                        if (Symbol::toLower(c) == Symbol::toLower(impl172b)) { knowsImpl = true; break; }
                    }
                    if (knowsImpl) {
                        argVal = legacyIfaceWrapFn(iface172b, impl172b) + "(" + argVal + ")";
                    }
                }
            }
        }
        // 账 #305 §B187 第四腿 实参那一站: ByVal <泛对象形参> (VB 写 `As Object`, C 侧是
        // void* 里该装 IDispatch*) 收到工程内实例时交**借用型包装器** —— 与 Set 那一站同一句
        // (唯一发码处 boxIntoLateSlot)。为什么这一站单独欠着: 装箱腿只管 `Set` 语句那一站，
        // 而 `argLate = TakeIt(o)` 把 `Dim o As New B89Good` 直接递进形参槽，发码现场是
        //     vb6_B89Driver_TakeIt((void*)me, o)          (探针 .build/k89_arg 实测)
        // 被调方 `p.Twice(21)` 落进 vb6_ComCall(p, ...) → 判否 → result=42000 (早绑定那半 42
        // 一直是对的，红只有晚绑定那一半)。ByRef 那一档**不在本腿**: `ByRef p As Object` 的
        // C 侧是 void**，装箱必须先落一枚临时，被调方写回就丢 (VB6 交的是写回调用方那一格)
        // —— 那需要一座桥，先把暴露面量出来再单开一刀，别在这里顺手改坏。
        if (i < calleeParams.size() && calleeParams[i].isByVal
            && !cParamLateSlotType(calleeParams[i]).empty()) {
            argVal = boxIntoLateSlot(argVal, node.positional[i].get());
        }

        // Fix 265: 宿主伪**结构体全局** (`UserControl.Extender` / `UserControl.Ambient`,
        // RTL 侧是结构体**值**而非指针) 交付给**指针形参** (`As Object` / `VB.Control`
        // 等 → void*) 时必须取地址 —— 裸结构体进 void* 槽 = C2172 "实参不是指针"。
        //   实测 ComCtlsDemo SysInfo.ctl:238/245
        //   `SysInfoName = ProperControlName(UserControl.Extender)`
        //   (Common.bas:828 `Function ProperControlName(ByVal Control As VB.Control)`,
        //    SysInfo.c 362/372)。
        // ⚠ **只在指针槽取地址**: 无条件包 `(&…)` 会把 `UserControl.Extender.<字段>`
        //   打成 C2231 "….*** 的左侧必须指向类/结构/联合" (Fix 256 实测 20 个文件 ×32 条)。
        if (i < calleeParams.size()
            && (argVal == "vb6_UserControl_Extender" || argVal == "vb6_UserControl_Ambient")) {
            const std::string ct265 = calleeParams[i].typeRefName.empty()
                ? std::string()
                : cTypeForDeclaredTypeName(calleeParams[i].typeRefName);
            const bool ptrSlot265 = calleeParams[i].type == Vb6Type::Object
                || ct265 == "void*" || (!ct265.empty() && ct265.back() == '*');
            if (ptrSlot265) argVal = "(&" + argVal + ")";
        }

        // Fix 161b-decl-out: Declare A 版 String 出参回写 —— 判断实参是否为"可赋值左值"。
        // 变量 / 成员访问 / With 成员 = 左值; IndexOrCallExpr 要再分: callee 是**数组变量**
        // 才可赋值, 是 Sub/Function/Declare*/Property 则是函数调用 (如 `String$(256, 0)`),
        // VB6 里这种临时值收不到回写 —— 且生成 `&(vb6_String(...))` 会直接 C2102 "&"要求左值。
        auto isAssignableOutTarget161b = [&](Expr* pa) -> bool {
            if (!pa) return false;
            switch (pa->kind) {
                case ASTNodeKind::IdentifierExpr: {
                    // 裸标识符也可能是 Const / Enum 成员 (C 侧是 `#define` 文本, 是常量,
                    // 不能取地址写入): `&(TOOLTIPS_CLASS)` → C2102 "&"要求左值
                    // (ucTreeView ClsTreeExplorer.c:249 实证)。只有变量类符号才是左值。
                    auto* ie = static_cast<IdentifierExpr*>(pa);
                    // 局部变量/形参优先于同名全局符号（VB6 名字遮蔽）：
                    // vkListBox.GetFileName 的形参 `Path` 被工程里同名全局符号遮蔽，旧逻辑
                    // 误判成"非左值"，ByVal String 出参（PathStripPath）不回写。
                    {
                        std::string lname = ie->name;
                        std::transform(lname.begin(), lname.end(), lname.begin(), ::tolower);
                        if (knownLocalVars_.count(lname) || currentParamNames_.count(lname)) return true;
                    }
                    const Symbol* is = symTab_.lookup(ie->name);
                    /* 局部变量/形参不在全局符号表 (symTab_) 里 —— 查不到时按旧行为当左值。
                       此前 return false 误伤了 Declare 的 ByRef String 出参:
                       `GetUserNameB buf, n` 的 buf 收不到回写 (bas #2 实测 name=[] / ok=N)。 */
                    if (!is) return true;
                    switch (is->kind) {
                        case SymbolKind::Constant:
                        case SymbolKind::EnumMember:
                        case SymbolKind::Sub:
                        case SymbolKind::Function:
                        case SymbolKind::DeclareSub:
                        case SymbolKind::DeclareFunc:
                        case SymbolKind::PropertyGet:
                        case SymbolKind::PropertyLet:
                        case SymbolKind::PropertySet:
                        case SymbolKind::ComClass:
                        case SymbolKind::ComInterface:
                        case SymbolKind::ComModule:
                            return false;
                        default:
                            return true;
                    }
                }
                case ASTNodeKind::MemberAccessExpr:
                case ASTNodeKind::WithMemberExpr:
                    return true;
                case ASTNodeKind::IndexOrCallExpr: {
                    auto* ice = static_cast<IndexOrCallExpr*>(pa);
                    if (!ice || !ice->callee) return false;
                    if (ice->callee->kind != ASTNodeKind::IdentifierExpr) {
                        // obj.Method(...) / obj.Prop(...) 也当调用处理 (成员方法不常见于
                        // 出参缓冲位); 数组的成员访问形态无实际用例, 保守判为不可赋值。
                        return false;
                    }
                    auto* ce = static_cast<IdentifierExpr*>(ice->callee.get());
                    const Symbol* cs = symTab_.lookup(ce->name);
                    if (!cs) return false;
                    switch (cs->kind) {
                        case SymbolKind::Sub:
                        case SymbolKind::Function:
                        case SymbolKind::DeclareSub:
                        case SymbolKind::DeclareFunc:
                        case SymbolKind::PropertyGet:
                        case SymbolKind::PropertyLet:
                        case SymbolKind::PropertySet:
                        case SymbolKind::ComClass:
                        case SymbolKind::ComInterface:
                        case SymbolKind::ComModule:
                        case SymbolKind::ComGlobalNs:
                        case SymbolKind::Class:
                            return false;   // 函数/过程调用, 非左值
                        default:
                            return true;    // 数组变量 arr(i) 等
                    }
                }
                default:
                    return false;
            }
        };

        // Fix 161c: 上面那条 AST 判据**只够判"语句层面是不是可赋值位置"**, 不足以保证
        // 生成出来的 C 表达式本身是左值。反例 (Charts 2020 / LabelPlus / PropPagLP):
        //   CreateWindowEx(..., "Edit", LabelPlus1.Caption, ...)
        // 第 3 个实参 AST 是 MemberAccessExpr (判 true), 但它是**后期绑定 COM 属性读**,
        // argVal 被换成 vb6_VariantToString(vb6_VariantFromComResult(vb6_ComGetProp(...)))
        // —— 纯右值。登记回写后生成
        //   vb6_BSTR_Assign(&(vb6_VariantToString(...)), ...)
        // → error C2102: "&"要求左值 (PropPagLP.c:279)。
        // 所以登记前**必须再看一眼生成串**: 只有当它是纯左值形态 (标识符 / 字段链 /
        // 解引用 / VB6_SA_AT / me->) 时才回写; 任何含函数调用的一律视为临时值, 与
        // VB6 "临时表达式收不到回写" 的语义一致。
        // 口径与下方 Fix 090k/090q 的 isLValue 判定保持同源 (标识符/./->/[]/解引用)。
        auto isCLvalueExpr161c = [](const std::string& e) -> bool {
            size_t s = 0;
            while (s < e.size() && (e[s] == ' ' || e[s] == '\t')) s++;
            if (s >= e.size()) return false;
            // 值宏 / 字面量: 非左值
            if (e.compare(s, 5, "NULL") == 0) return false;
            if (e[s] == '"' || e[s] == 'L' || std::isdigit(static_cast<unsigned char>(e[s]))) return false;
            // 允许的前导形态: 标识符 / (*p) 解引用 / &x / VB6_SA_AT(
            bool deref = false;
            if (e[s] == '&') { return false; }              // 已是取址结果, 不能再 &
            if (e[s] == '(' && s + 1 < e.size() && e[s + 1] == '*') {
                deref = true; s++;
            }
            if (!(std::isalpha(static_cast<unsigned char>(e[s])) || e[s] == '_')) return false;
            // 扫描: 括号外只允许 标识符字符 / . / -> / [] 下标; 出现 '(' 即函数调用 ⇒ 右值
            int sub = 0;
            for (size_t ci = s; ci < e.size(); ci++) {
                char c = e[ci];
                if (c == '[') { sub++; continue; }
                if (c == ']') { if (sub == 0) return false; sub--; continue; }
                if (sub > 0) continue;
                if (c == '(') return false;                  // 函数调用/强制转换 ⇒ 非左值
                if (std::isalnum(static_cast<unsigned char>(c)) || c == '_') continue;
                if (c == '.' || c == '-') continue;
                if (c == '>') continue;
                if (c == ' ' || c == '\t') continue;
                return false;
            }
            (void)deref;
            return true;
        };

        // M22: Declare ANSI函数 - ByVal String参数需要BSTR->ANSI转换
        // 生成临时char*变量, 调用后释放, 无内存泄露
        // `As Any` is parsed as Vb6Type::Unknown. When the actual argument is a
        // String expression (e.g. FrmSettings `CStr(szEntry)` passed to
        // GetPrivateProfileStringA's ByVal lpKeyName As Any), VB6 still passes an
        // ANSI char* pointer. Passing raw BSTR (UTF-16) lets the A API see only
        // "m" instead of "maximized", so every INI setting reads back as empty.
        const bool anyParamStringArg = i < calleeParams.size()
            && calleeParams[i].type == Vb6Type::Unknown
            && i < node.positional.size() && node.positional[i]
            && inferExprType(*node.positional[i]) == Vb6Type::String;
        if (isDeclareAnsiCall && i < calleeParams.size() && calleeParams[i].isByVal
            && (calleeParams[i].type == Vb6Type::String || anyParamStringArg)) {
          // 账 #(2026-11-07): Variant 实参也必须编组成 ANSI, 不能只解包成 BSTR 就交给
          // 转发桩。ucTreeViewPlus.ctl 的 `PathIsURL(SrcImg)` (SrcImg As Variant) 正是
          // 这条: 旧路把 BSTR 原样递给 PathIsURLA (LPCSTR), 它看到的是 UTF-16 的
          // 'h',0,'t',0… ⇒ 只认出一个字符 ⇒ 恒返回 0 ⇒ URL 分支永不进, 远程图片全丢。
          // (RTL 的 shell 转发桩是 1:1 指针透传, 不做编码转换。)
          const bool argIsVariantSlot = isVariantSlot(argVal, node.positional[i].get());
          if (argIsVariantSlot) {
            argVal = "vb6_VariantToString(" + argVal + ")";
          }
          {
            std::string ansiVar = "_ansi_" + std::to_string(ansiCounter_++);
            // Fix 110x: BSTR 形参的实参若是 Variant 表达式 (后期绑定控件属性读
            // vb6_VariantFromComResult(vb6_ComGetProp(...)) 等), 直接交给
            // vb6_BSTR_ToANSI(BSTR) → C2440 "无法从 vb6_VARIANT 转换为 BSTR"
            // (Charts 2020 PropPagLP.c 256: CreateWindowEx(..., LabelPlus1.Caption, ...)).
            if (isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                argVal = "vb6_VariantToString(" + argVal + ")";
            }
            c_.emitLine("char* " + ansiVar + " = vb6_BSTR_ToANSI_cap(" + argVal + ");  /* Fix 161b: ByVal String 作可写缓冲, 按 BSTR 全长转 (含内嵌 NUL) */");
            ansiTempsToFree_.push_back(ansiVar);
            // Fix 161b-decl-out: 登记出参回写。VB6 的 ByVal String 是"可写缓冲",
            // 被调用方写入的字节要回写成新 String (GetUserName/GetModuleFileName
            // 正是靠这条)。仅当实参是**可赋值左值**(变量/数组元素)才回写 ——
            // 临时表达式 (如 String$(256,0)) 在 VB6 里也收不到回写, 保持一致。
            // 容量取实参当前字符串长度 (VB6 缓冲语义的近似; cap<=0 则由 NUL 定长)。
            // Variant 实参没有"可写 String 缓冲"语义 (它连 BSTR 左值都不是), 不回写。
            if (!argIsVariantSlot && i < node.positional.size() && isAssignableOutTarget161b(node.positional[i].get())
                && !isVariantSlot(argVal, nullptr) && isCLvalueExpr161c(argVal)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                // 回写目标须是 BSTR 左值 (交给 vb6_BSTR_Assign 的 BSTR*)。
                // 账 #118 续: 定长串实参 (`Dim sPath As String * 512`) 要整幅回写
                // (含尾部 NUL), 否则 `InStr(sPath, Chr$(0))` 再也找不到终止符 ——
                // ClsTreeExplorer.GetSpecialFolder 正是这样读的。
                const std::string argFsLenPre = (i < node.positional.size() && node.positional[i])
                    ? fixedStrLenOfExpr(*node.positional[i]) : std::string();
                // 账 #305 第四百十三刀: 变长 `Dim s As String` 缓冲 (预填 String$(n,0))
                // 也必须**整幅保留原长回写 (含尾部 NUL)**, 与定长串同口径 —— VB6 里
                // ByVal String 作可写缓冲, API 就地写字节不改字符串长度, 于是
                // `Left$(sBuf, InStr(sBuf, Chr$(0)) - 1)` 能定位终止符 (McListBox
                // GetVolumeLabel 正是这一形; 旧按 NUL 截断把尾部 NUL 丢了 → InStr=0
                // → Left$(-1) err=5 → 列表循环 abort)。此处运行时原长 = API 调用前
                // argVal 的 BSTR 长度 (此刻 argVal 尚未被回写, vb6_Len 安全重取;
                // 定长/字面量已在上面分支处理, 这条只覆盖变长可赋值左值)。
                std::string capExprOut;
                if (!argFsLenPre.empty()) {
                    capExprOut = argFsLenPre;                       /* 定长串: 编译期 N */
                } else {
                    const std::string capVar = "_abcap_" + std::to_string(ansiCounter_++);
                    c_.emitLine("int32_t " + capVar + " = vb6_BSTR_ToANSILen(" + argVal +
                        ");  /* 账 #305 第四百十三刀: 变长 ByVal String 缓冲保留运行时 ANSI 字节长 */");
                    capExprOut = capVar;
                }
                ansiOutParams_.push_back({ansiVar, argVal, capExprOut});
            }
            argVal = ansiVar;
          }
        }

        // Fix 175: 用户 Sub/Function/Property 的 **ByVal String 形参**收到数值/日期实参
        // (`ShowStr(d)` / `ShowStr(n)`)。VB6 按 CStr 隐式转字符串; C 侧形参是 BSTR,
        // 裸传 double → C2440, 裸传 int32_t → 只报 C4047 警告, 运行期把整数当指针
        // 解引用 (0xC0000005 或读到垃圾字符串)。按形参类型补 wrapToBSTR。
        // 账 #305 §B174 (第六十五刀): 这条规则从此是**唯一站点** —— 原第二主人 Fix 108c
        // (一张 13 枚名单 + 自己一套折算形状, 做在 argList 拼成串之后的文本替换里) 整段撤掉。
        // 同刀补上本站以前管不着的一族: **故意不声明形参表**的内在函数 (InStr) —— 它没有
        // 形参可问, 位号改问 builtinNoParamTableStringSlot; 档位问 typeTakesImplicitCStr
        // (两位旧主人两份清单的并集); 形状仍走 wrapToBSTR (全仓唯一的 数值→BSTR 出口,
        // Boolean 那档它给 vb6_CStrBool = VB6 的 "True"/"False", 与 Fix 108c 的 "-1" 不同口径,
        // 收成一位之后只剩这一个口径)。
        // 账 #305 §B175 (第六十六刀): 这条闸多问一句「这一位是不是用户**写**出来的实参」。
        // Fix 142 那段 (本站上面 8 行) 对**有形参表**的 callee 已经把省略位拦下 (填缺省值后
        // continue), 但对 builtin (calleeIsBuiltin) 不拦 —— 省略位带着解析器留的占位 0 落进
        // 本站。两处实物 (都在本仓语料里, 都是 --emit-c 逐行看过):
        //   `Opacity = InputBox("...", , 100)` (tests/Charts 2020/ucProgressCircular/
        //     ppProgressCircular.pag:351) —— 本刀把 InputBox 接进来之后, 省略的**标题位**被折成
        //     vb6_CStrLong(0L), 标题从「没写」(NULL ⇒ 用应用标题) 变成字符串 "0"; 同一条调用里
        //     写出来的 100 该折 ⇒ 一头不许多吃、另一头不许漏。
        //   Set xl = GetObject(, "Excel.Application")` (tests/test_p24_04b/test_getobject.bas:18
        //     + VBFlexGridDemo) —— 这一形**不是本刀带进来的**: 六十五刀的 BASE 那台
        //     (C3_base_k65.exe, 不含六十五刀) 实测就发
        //     `vb6_GetObject(vb6_CStrLong(0L), ...)` (Fix 175 出生起就有), 而 RTL 的分支是
        //     「pathName 非空 ⇒ IPersistFile::Load(拿 "0" 当文件名)」/「空 ⇒ GetActiveObject」
        //     (vb6com/vb6com.c:705) ⇒ 折一下正好挑错那一支。本刀的闸把它改回 `0L`。
        // 省略位到底该交 NULL 还是 vb6_BSTR_Empty() 是 §B149 那张缺省表那一格的事, 本刀不动。
        if (!isDeclareAnsiCall && node.positional[i] && !isVariantSlot(argVal, nullptr)  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
            && !isWholeArrayRef(node.positional[i].get())
            && !node.omittedArgs.count(i)) {
            bool strSlot175 = false;
            if (i < calleeParams.size()) {
                strSlot175 = calleeParams[i].isByVal
                    && calleeParams[i].type == Vb6Type::String;
            } else if (calleeParams.empty()) {
                const Vb6Type first175 = node.positional[0]
                    ? inferExprType(*node.positional[0]) : Vb6Type::Empty;
                strSlot175 = builtinNoParamTableStringSlot(
                    callee, node.positional.size(), i, first175);
            }
            // EBuilder FrmMain: `Trim(DS("MPrice").Value * CStr(...))` — the Mul's true type
            // oracle answers Variant (Recordset.Value is Variant) although the emitted C is
            // a plain numeric expression (vb6_ComGetIntProp(...) * vb6_NumVal(...)). Recognize
            // an unmistakably numeric C arg so the String-slot formatting still fires.
            auto argLooksNumericC175 = [](const std::string& s) -> bool {
                std::string t = s;
                for (;;) {
                    size_t b = t.find_first_not_of(" \t");
                    if (b == std::string::npos) return false;
                    t = t.substr(b);
                    while (!t.empty() && (t.back() == ' ' || t.back() == '\t')) t.pop_back();
                    if (t.size() >= 2 && t.front() == '(') {
                        int d = 0; bool enclosesWhole = false;
                        for (size_t k = 0; k < t.size(); ++k) {
                            if (t[k] == '(') d++;
                            else if (t[k] == ')') { d--; if (d == 0) { enclosesWhole = (k + 1 == t.size()); break; } }
                        }
                        if (enclosesWhole) { t = t.substr(1, t.size() - 2); continue; }
                    }
                    break;
                }
                // Top-level *binary* arithmetic only. `(*data)` / `*p` is a pointer
                // dereference, not multiplication — treating its leading '*' as an
                // operator wrapped BSTR args (StrConv/LCase/Len...) into vb6_CStr.
                int d = 0; bool prevOperand = false;
                for (size_t k = 0; k < t.size(); ++k) {
                    char c = t[k];
                    if (c == '(') { d++; prevOperand = true; continue; }
                    if (c == ')') { d--; prevOperand = true; continue; }
                    if (d != 0) continue;
                    // `me->m_Field`: the '-' of `->` is member access, not subtraction
                    // (PhotoDemon cFileDialogVista `Left$(m_DefaultFolder, 1)` got wrapped
                    // into vb6_LeftV(BSTR) -> C2440).
                    if (c == '-' && k + 1 < t.size() && t[k + 1] == '>') continue;
                    if (c == '*' || c == '/' || c == '%' || c == '+' || c == '-') {
                        if (prevOperand) return true;
                    }
                    if (c == ' ' || c == '\t') continue;
                    prevOperand = !(c == '*' || c == '&' || c == '!');
                }
                return t.compare(0, 18, "vb6_ComGetIntProp(") == 0
                    || t.compare(0, 21, "vb6_ComGetDoubleProp(") == 0
                    || t.compare(0, 23, "vb6_ComGetLongPtrProp(") == 0
                    || t.compare(0, 11, "vb6_NumVal(") == 0
                    || t.compare(0, 9, "vb6_Pow(") == 0;
            };
            if (strSlot175 && (typeTakesImplicitCStr(inferExprType(*node.positional[i]))
                    // 账 (prjNewAniGif ucGIF.LoadGIF): 定长串实参要换算 —— 但**只限成员访问**
                    // (UDT 定长串字段的 C ABI 才是 char[N])。裸定长串变量
                    // (`Dim s As String * 255`) 在 C 侧仍是 BSTR 模型, 再包一次就把 BSTR
                    // 当 char* 解 —— tests/strnul_drive 的 InStr(strDrives, Chr$(0)) 变 False。
                    || ((node.positional[i]->kind == ASTNodeKind::MemberAccessExpr
                         || node.positional[i]->kind == ASTNodeKind::WithMemberExpr)
                        && inferExprType(*node.positional[i]) == Vb6Type::String
                        && !fixedStrLenOfExpr(*node.positional[i], "").empty())
                    || (inferExprType(*node.positional[i]) == Vb6Type::Variant
                        && argLooksNumericC175(argVal)))) {
                argVal = wrapToBSTR(argVal, *node.positional[i]);
            }
        }
        // 账 #305 第三百三十刀 (续): **无形参表**的内置全局对象成员 (Clipboard.SetText/
        // Screen…, Fix 092z 那一族) 收到 VARIANT 实参 —— 链式 COM 读
        // (vb6_VariantFromComResult(vb6_ComGetProp(...))) 交回的是 vb6_VARIANT,
        // 裸传 vb6_Clipboard_SetText(BSTR) → C2440 (GUISample frmMain:574/576
        // Clipboard.SetText ActiveForm.rtfText.SelRTF)。VB6 语义按当前子类型转
        // 字符串; 上面的 Fix 175 闸被 cExprIsVariant 挡住进不来, 这里单独收。
        if (!isDeclareAnsiCall && node.positional[i] && isVariantSlot(argVal, nullptr)  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
            && calleeParams.empty() && !node.omittedArgs.count(i)) {
            const Vb6Type first330v = node.positional[0]
                ? inferExprType(*node.positional[0]) : Vb6Type::Empty;
            if (builtinNoParamTableStringSlot(callee, node.positional.size(), i, first330v)) {
                // §11.262 (第二百八十刀): Format 的 format 位收 Null ⇒ **94**（真机 P297 F3 /
                // P296 C2/C3）；也收空串吃不着的那一半：`Format(5, "")` 真机是 "5"/0，
                // 所以只能对 **Null** 这一档抬 94，不能对空串。判据与 arg_variant 那一站同源
                // （同问 nullGuardBoxV255），不另数一遍 AST。
                if (callee == "vb6_Format" && i == 1
                    && nullGuardBoxV255(node.positional[i].get(), argVal) == "vb6_VariantNull()") {
                    argVal = "vb6_CStrStrict(" + argVal + ")";
                } else {
                    argVal = "vb6_VariantToString(" + argVal + ")";
                }
            }
        }

        // Fix 210: 用户 Sub/Function/Property 的 **ByVal Variant 形参**收到标量实参
        // (`List.Item(i)` / `List.Item(sKey)`, 形参是 `ByVal Index As Variant`)。
        // C 侧形参是 vb6_VARIANT (按值), 裸传 int32_t → C2440 "无法从 int32_t
        // 转换为 vb6_VARIANT" (VbEclipse ucPerspective 实测 14 处:
        // `With l_Perspective.Folders` / `.Item(i)`)。VB6 这里要把实参装箱进 Variant。
        // 用 RTL 的 vb6_VariantFromValue: 它是 _Generic, 按实参 C 类型选构造器,
        // 且实参**已经是** vb6_VARIANT 时走 vb6_VariantIdentity (原样透传), 所以
        // 不必先判 cExprIsVariant —— 装了也无害, 还能顺带修掉推断成 Variant 的
        // 标量 (CStrDbl/LenB 那类), 与 Fix 024 的用法一致。
        if (!isDeclareAnsiCall && i < calleeParams.size() && calleeParams[i].isByVal
            && (calleeParams[i].type == Vb6Type::Variant
                || calleeParams[i].type == Vb6Type::Empty)
            // <vbeclipse>: 工程类形参的槽 p.type 也是 Variant (见 arg_variant 同一处注释),
            // 这里不能装箱 —— 判据共用 cParamClassPtrType, 与 dll 入口的 extern 同源。
            && cParamClassPtrType(calleeParams[i]).empty()
            // Fix <vbeclipse> <VBFlexGridDemo>: 只要 callee 形参**声明了具体类型名**
            // 且 mapTypeRef 那份权威不认它是 `vb6_VARIANT`, 这条槽**就不是 Variant
            // 容器** —— 装 vb6_VARIANT 会与 callee 侧 typed 槽错位 (VTableHandle.bas
            // 六处 `Call Replace*(This)` → cl 19.51 C2172; VBFlexGrid.c(3032) 与
            // MainForm.c(1044) 的 `As Variant` 形参如果被一起挡 → 反向 C2440)。
            // 关键: 判据必须是 **mapTypeRef 的 C 类型结果** 而不是"typeRefName 是否
            // 非空" —— `As Variant` 的形参 typeRefName 也是非空 ("Variant"), 前者
            // 会误伤。mapTypeRef 认 "Variant" → "vb6_VARIANT", 认 "IOleControl" (未
            // 命中) → "void*", 认工程类 → "vb6_cls_X*" —— 只有前者才是 Variant 槽。
            && (calleeParams[i].typeRefName.empty()
                || cTypeForDeclaredTypeName(calleeParams[i].typeRefName) == "vb6_VARIANT")
            && !isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
            // 装箱一律走 boxToVariant 这一处权威 (按 VB 声明类型选 ctor)。
            // 直接手写 vb6_VariantFromValue 是让 C 的 _Generic 猜类型: VB 的 Boolean
            // 在 C 侧是 int32_t/int16_t, 于是 VarType(True) 报 3(Long) 而不是 11
            // (实测 DT43 / MV41 / test_bool_display 三条同时红)。
            argVal = boxToVariant(i < node.positional.size() ? node.positional[i].get()
                                                             : nullptr,
                                  argVal);
        }

        // 账 #118 续: UDT 定长串字段 (`tSHFI.szDisplayName`, char[N]) 的三条交接位。
        // VB6 ABI 下它本身就是内联 ANSI 缓冲; 目标形参若是 String, 读/写各需换算。
        const std::string argFsLen = (i < node.positional.size() && node.positional[i])
            ? fixedStrLenOfExpr(*node.positional[i]) : std::string();
        const bool argIsUdtFixedField = !argFsLen.empty() && i < node.positional.size()
            && node.positional[i]
            && (node.positional[i]->kind == ASTNodeKind::MemberAccessExpr
                || node.positional[i]->kind == ASTNodeKind::WithMemberExpr);
        // ByVal String: 传 ANSI 缓冲的**地址**, 被调用方写入后按 NUL 截断回写。
        // C3 原先把 BSTR 变量的地址 (&buf, 即 BSTR*=wchar_t**) 直接交给期望 LPSTR
        // 的 A 版 API → 类型错配, 出参读不回来 (t5 实测 name=[)。这里改为生成
        // 临时 char* 缓冲 (先灌入原 BSTR 内容), 传其地址交给下面的 isByRef 加 &。
        if (isDeclareAnsiCall && !argIsUdtFixedField
            && i < calleeParams.size() && !calleeParams[i].isByVal
            && !calleeParams[i].isParamArray && calleeParams[i].type == Vb6Type::String
            && node.byvalOverrides.count(i) == 0) {
            std::string ansiVarR = "_ansi_" + std::to_string(ansiCounter_++);
            std::string srcExpr = argVal;
            if (isVariantSlot(srcExpr, nullptr)) srcExpr = "vb6_VariantToString(" + srcExpr + ")";  // P1.3: ast 不可得 (srcExpr=argVal, 距 emitExpr 超 5 行)
            c_.emitLine("char* " + ansiVarR + " = vb6_BSTR_ToANSI_cap(" + srcExpr + ");  /* Fix 161b: ByRef String 可写缓冲, 按 BSTR 全长转 */");
            ansiTempsToFree_.push_back(ansiVarR);
            // 登记回写: 目标为原左值 (仅当可赋值且非 Variant)
            if (i < node.positional.size() && isAssignableOutTarget161b(node.positional[i].get())
                && !isVariantSlot(argVal, nullptr) && isCLvalueExpr161c(argVal)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                ansiOutParams_.push_back({ansiVarR, argVal,
                    argFsLen.empty() ? "0" : argFsLen});
            }
            argVal = ansiVarR;  // 已是 char* —— 正是 A 版 API 要的 LPSTR (见下方 isByRef 抑制)
        }

        // ByRef参数: 调用点传指针. 如果实参已经是解引用形式(*x), 取地址还原为x;
        // 如果是普通变量, 加&取地址
        // Fix 072: VB6 允许 ByVal 覆盖 ByRef 声明 (如 SHCreateMemStream(ByVal 0, 0))
        bool argHasByValOverride = node.byvalOverrides.count(i) > 0;
        // Fix 078 rev2: ByRef array parameters are now vb6_SafeArray1D**,
        // so they DO need & at the call site — same as other ByRef params.
        // Removed isArrayParamType exclusion so arrays get & just like non-arrays.
        bool isByRef = (i < calleeParams.size() && !calleeParams[i].isByVal && !calleeParams[i].isParamArray)
                       && !argHasByValOverride;
        // Fix 161b-decl-out: Declare A 版 ByRef String —— VB6 传的是 ANSI 缓冲本身
        // (LPSTR, char*), 不是指针的指针。上面已把 argVal 换成 char* 临时缓冲,
        // 此处若再加 & 会得到 char** 传给 LPSTR → 段错误 (t5 实测 139)。
        if (isDeclareAnsiCall && i < calleeParams.size()
            && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
            && calleeParams[i].type == Vb6Type::String
            && node.byvalOverrides.count(i) == 0) {
            isByRef = false;
        }
        bool calleeParamIsArray = (i < calleeParams.size()
            && (static_cast<uint16_t>(calleeParams[i].type) & static_cast<uint16_t>(Vb6Type::Array)));
        // 账 #305 第50刀 (blade-450 方案2 路1): ByRef 形参类型是 typelib 纯 vtable sink 接口, 且实参
        //   是"实现了该 sink 的类实例" → 交回该实例的**规范薄 COM 指针** (`vb6_tv_thin_<cls>(var)`)
        //   到一个临时量, 传 `&_t`。于是被调方 `vb6_ObjPtr(*oHandler)` 拿到的是合法 IUnknown →
        //   WebView2 QI 命中真 IID (emitTypelibSinkImplTables 已让 QI 认所有兄弟 sink 真 IID)。
        //   真语料 VBWebView2: pvCreateWebView2Environment(..., oHandler As IVBWebView2...Handler)
        //   收 cWebView2Callback 实例, 再 CreateCoreWebView2EnvironmentWithOptions(..., ObjPtr(oHandler))。
        //   刻意窄: 只在"形参名∈typelibSinks_ ∧ 实参类∈tvSinkClasses_"时接管, 其余 ByRef 一律不碰。
        if (isByRef && !calleeParamIsArray && i < calleeParams.size() && i < node.positional.size()
            && node.positional[i] && tvSinkClasses_ && !tvSinkClasses_->empty()) {
            const std::string tvSnk = tvSinkNameOfType(calleeParams[i].typeRefName);
            const std::string tvCls = inferClassTypeOfExpr(*node.positional[i]);
            if (!tvSnk.empty() && !tvCls.empty()
                && tvSinkClasses_->count(Symbol::toLower(tvCls))) {
                const std::string tTv = "vb6_argtmp_tv_" + cIdent(tvCls) + "_"
                                        + std::to_string(tempCounter_++);
                // blade-457 遗留1: 按**形参目标 sink 接口**(tvSnk)取该实例内对应 `__iv_<tvSnk>` 字段,
                //   不再统一交 canon(=first sink)。否则 oOptions/oHandler 都塌成同一 canon, WebView2
                //   直接按 handler vtable slot3 调 Invoke 会落到 options 成员 → completion 丢失。
                c_.addPending("void* " + tTv + " = vb6_tv_thin_" + cIdent(tvCls) + "_"
                              + cIdent(tvSnk) + "((void*)(" + argVal + "));  /* blade-457: 类实例→指定 sink 薄指针 */");
                argVal = "&" + tTv;
                isByRef = false;   // 已自带 &
            }
        }
        // 账 #305 第四百卅十一刀 (#1): VB6 经典"括号陷阱"——`SubName (x)`（或 `SubName((x))`）
        // 使实参按**表达式**求值 ⇒ ByRef 形参收到**副本**（调用方 x 不被回写）。parser 给被
        // 括号裹的可寻址实参标 parenthesized（见 parser_stmt_assign 末尾 / parseParenthesizedExpr）。
        // 这里把这类实参发成**数值标量副本地址** `&(T){x}`（复合字面量，与既有 rvalue-byref 同族），
        // 而非 `&x`。**刻意只吃数值标量(Int*/UInt*/float/double/bool)的简单可寻址实参**：BSTR/
        // Variant/Object/数组/UDT/表达式实参一律留各自既有路（BSTR 交给 Variant→BSTR 转换、
        // Variant/Object 有引用语义浅拷贝会双释放），把影响面锁死在最安全的数值副本，避免
        // 误伤 VBFlexGrid 一类 `Sub (variantAsStr)` 的既有正确转换。
        if (isByRef && !calleeParamIsArray && i < calleeParams.size()
            && i < node.positional.size() && node.positional[i]
            && node.positional[i]->parenthesized) {
            auto ak411 = node.positional[i]->kind;
            bool simpleLvalue411 = (ak411 == ASTNodeKind::IdentifierExpr
                || ak411 == ASTNodeKind::MemberAccessExpr
                || ak411 == ASTNodeKind::WithMemberExpr);
            std::string vt411 = mapType(calleeParams[i].type);
            bool numericScalar411 = (vt411 == "double" || vt411 == "float"
                || vt411 == "int32_t" || vt411 == "int64_t" || vt411 == "int16_t"
                || vt411 == "int8_t" || vt411 == "uint32_t" || vt411 == "uint64_t"
                || vt411 == "uint16_t" || vt411 == "uint8_t" || vt411 == "bool");
            if (simpleLvalue411 && numericScalar411) {
                argVal = "&((" + vt411 + "){" + argVal + "})";
                isByRef = false;   // 已自带 &，跳过下面各 byref 取址分支
            }
        }
        // Fix 431: 隐式 String → 数值实参 (工程内过程的 ByVal 数值形参)。
        // VB6 允许 `Foo "123"` / 把 String 变量交给 ByVal Long 形参, 运行期按 CLng
        // 规则解析; C 侧 BSTR 是 wchar_t*, 裸交给 int32_t 只会把指针低位截断成数
        // (实测 `Echo(s)` 得 -911689592 = 0xC9A5DE88, 无报错), 交给 double 则 C2440。
        // ucTreeView 的 `RGBtoARGB(N.BadgeBackColor, 100)` (BadgeBackColor 声明为
        // String) 因此把 #51b453/#ff6961 画成 (156,45,91)/(92,53,91) 的噪声色;
        // 同类文字行 band 也因徽标区域出现杂色而被并/拆, 见 handoff §45。
        // 只覆盖**工程内过程**: Declare 路上历史代码把 BSTR 当指针直交的写法不在
        // VB6 语义内 (要指针应写 StrPtr), 不并入本条以缩小影响面。
        if (!isByRef && !calleeIsDeclare && !calleeIsBuiltin
            && i < calleeParams.size() && i < node.positional.size()
            && node.positional[i] && !calleeParamIsArray
            && inferExprType(*node.positional[i]) == Vb6Type::String) {
            // §11.265: 折算表搬进 stringArgToNumericBridge 一处, 两位主人共用。
            stringArgToNumericBridge(calleeParams[i].type, argVal, /*allowDate=*/true);
        }
        // §11.265 (第二百八十三刀): 内置函数的**数值槽**收 String 实参 —— 与上一条同一条答案，
        // 只是被调方从「工程内过程」扩到**点名的那几枚内置函数**。
        // 真机 P301/P302/P303:
        //   Space("3")=3 空格 / Space("abc")=13 / Space("-1")=5 / Chr("65")="A" / Chr("abc")=13 /
        //   Mid$("abcdef","2")="bcdef" / Left$("abc","2")="ab"。
        // 旧形把 BSTR 裸交 int32_t: 指针低位当号。
        // ⚠ 名单只有**有真机读数的那几枚**（不是「凡是内置函数」）。第一版按 calleeIsBuiltin 一把棱
        //   生效，CI 上 12 个 vbp 作业当场红: `Str` 的串槽本来归 §11.264 的 `vb6_StrStr`（它登记的
        //   形参档是 Long，被这一臂先折成整数 ⇒ 那条出口收不到串），另有工程编出
        //   `vb6_NumVal(<vb6_VARIANT>)`（arg 静态档判 String、C 文本却是变体）= C2440。
        //   名单外的（含 Str/Hex/Oct/Val/Asc/MsgBox 等）一个不动，它们的槽各有主人或尚未量过。
        // 两处排除仍在: ① Date 档归 §B207；② `String(n, charCode)` 的 charCode 位是**首字符**不是数值。
        bool numericSlotOwner265 = false;
        if (callee == "vb6_Space" || callee == "vb6_Chr" || callee == "vb6_Mid"
            || callee == "vb6_Left" || callee == "vb6_Right"
            || callee == "vb6_Tab" || callee == "vb6_Spc") {
            numericSlotOwner265 = true;
        } else if (callee == "vb6_String") {
            numericSlotOwner265 = (i == 0);   // 计数位；charCode 位不是数值
        }
        if (numericSlotOwner265 && !isByRef
            && i < calleeParams.size() && i < node.positional.size()
            && node.positional[i] && !calleeParamIsArray
            && calleeParams[i].type != Vb6Type::Date) {
            const Vb6Type argT265 = inferExprType(*node.positional[i]);
            if (argT265 == Vb6Type::String) {
                stringArgToNumericBridge(calleeParams[i].type, argVal, /*allowDate=*/false);
            } else if (argT265 == Vb6Type::Single || argT265 == Vb6Type::Double
                       || argT265 == Vb6Type::Currency) {
                // 浮点实参交进整数槽 = CLng 那一档 (半到偶)，不是 C 截断。
                // 真机 P302 C16: `Space(2.7)` = 3 空格；旧形隐式转 int32_t ⇒ 2 空格。
                switch (calleeParams[i].type) {
                    case Vb6Type::Long:    argVal = "vb6_CLng(" + argVal + ")"; break;
                    case Vb6Type::Integer: argVal = "vb6_CInt(" + argVal + ")"; break;
                    case Vb6Type::Byte:    argVal = "vb6_CByte(" + argVal + ")"; break;
                    default: break;
                }
            }
        }
        if (isByRef) {
            // 账 #118 续: 工程内 `ByRef s As String` 形参收到 UDT 定长串字段
            // (ClsTreeExplorer 的 `StripNulls(tSHFI.szDisplayName)`)。字段是
            // char[N], 形参要 BSTR* —— 用复合字面量造一只临时 BSTR 指向字段内容
            // (生存期覆盖本次调用, 与既有 &(vb6_VARIANT){...} 同族)。
            if (!isDeclareAnsiCall && argIsUdtFixedField && i < calleeParams.size()
                && calleeParams[i].type == Vb6Type::String
                && !calleeParamIsArray) {
                argVal = "&(BSTR){vb6_FixedStrToBSTR(" + argVal + ", " + argFsLen + ")}";
                isByRef = false;
            }
        }
        if (isByRef) {
            // Fix 158b: ByRef **数组**形参 (C 形参 vb6_SafeArray1D**) 收到"整体数组引用"
            // 实参. 1 维 arr() (空括号) 在 prelude 生成 VB6_SA_AT(T, arr, 0) (元素左值);
            // 直接作为 ByRef 数组实参会落入下方复合字面量 (&(vb6_SafeArray1D**){元素}),
            // 元素 T 与 ** 指针类型不符 → C2440 (VBFlexGrid.ctl SortGrid/MergeSort:
            //   TextDisplayMergeSortRec(..., Data(), ...) — ReDim Data(Row1 To Row2)
            //   As TINDIRECTMERGESORTDATA 局部数组). 正确语义: 传调用方数组指针
            //   变量/成员的地址 &arr / &me->field. 已是当前函数 ByRef 数组参数的
            //   (*Data) 形态由下方 (*x) 分支还原为 Data, 不在此处处理 (其还原走
            //   calleeParamIsArray 分支把 (*x) → x).
            bool wholeArr158 = false;
            // b878: 整体数组实参已由 prelude 发成载体左值（arr / me->field / VB6_SA_AT(...).field）
            // 时，ByRef 数组形参要的是「载体槽地址」。上方 Fix 158b 只覆盖 VB6_SA_AT(T, arr, 0)
            // 的三段形，这里统一为整枚数组左值取址，避免又落回复合字面量临时对象。
            if (calleeParamIsArray && node.positional[i]
                && isWholeArrayRef(node.positional[i].get())
                && !(argVal.size() > 3 && argVal.substr(0, 2) == "(*" && argVal.back() == ')')) {
                argVal = "&(" + argVal + ")";
                wholeArr158 = true;
            }
            if (calleeParamIsArray && !wholeArr158 && argVal.rfind("VB6_SA_AT(", 0) == 0) {
                std::string inner158 = argVal.substr(10);
                if (!inner158.empty() && inner158.back() == ')') inner158.pop_back();
                std::vector<std::string> parts158;
                size_t cut158 = 0;
                for (size_t k158 = 0; k158 <= inner158.size(); k158++) {
                    if (k158 == inner158.size() || inner158[k158] == ',') {
                        parts158.push_back(inner158.substr(cut158, k158 - cut158));
                        cut158 = k158 + 1;
                    }
                }
                std::string name158, idx158;
                if (parts158.size() == 3) {
                    name158 = parts158[1];
                    idx158 = parts158[2];
                    size_t b158 = name158.find_first_not_of(" \t");
                    if (b158 == std::string::npos) b158 = 0;
                    size_t e158 = name158.find_last_not_of(" \t");
                    if (e158 != std::string::npos) name158 = name158.substr(b158, e158 - b158 + 1);
                    b158 = idx158.find_first_not_of(" \t");
                    if (b158 == std::string::npos) b158 = 0;
                    e158 = idx158.find_last_not_of(" \t");
                    if (e158 != std::string::npos) idx158 = idx158.substr(b158, e158 - b158 + 1);
                }
                // 仅字面 0 下标 (= 空括号整体引用) 时重写. 两种形态:
                //   1. 名字是标识符 (Data / me->field / _vb6_with_N->field) → &name.
                //   2. 名字是 (*X) — 当前函数内 ByRef 数组参数的还原形态 (X 已是
                //      vb6_SafeArray1D**), 直接传 X, 不加 & (否则成 *** C2440).
                //       (MergeSortRec 递归: Call MergeSortRec(..., Data(), Sort))
                if (idx158 == "0" && !name158.empty()) {
                    if (name158.size() > 3 && name158[0] == '('
                        && name158[1] == '*' && name158.back() == ')') {
                        // 判 X 是纯标识符(|->|链 也允许, 如 (*me->Arr))
                        std::string inner158 = name158.substr(2, name158.size() - 3);
                        bool innerOk158 = !inner158.empty()
                            && (std::isalpha(static_cast<unsigned char>(inner158[0])) || inner158[0] == '_');
                        if (innerOk158) {
                            argVal = inner158;
                            wholeArr158 = true;
                        }
                    } else if (std::isalpha(static_cast<unsigned char>(name158[0]))) {
                        argVal = "&" + name158;
                        wholeArr158 = true;
                    }
                }
            }
            // Task #44 根因3: UDT 内 inline 定长数组作为整体数组引用传给动态数组
            // 形参 (`sByteArrayToString(tLogFont.lfFaceName())`, 形参
            // `abBytes() As Byte` → C 形参 vb6_SafeArray1D**)。inline uint8_t[N]
            // 的地址被硬当 SafeArray 载体指针的指针 → 函数体内 (*abBytes) 把
            // lfFaceName 前 4 字节 "MS S" (0x5320534d, comdlg32 写回的字体名)
            // 当指针解引用 → 0xC0000005 (SSTabEx 字体对话框 IDOK 确认实测)。
            // 修复: 调用点包装栈上临时 SafeArray 头 (复合字面量, full-expression
            // 生存期覆盖调用, 与既有 &(vb6_VARIANT){...} 手法同族) 指向 inline
            // 存储 —— LBound/UBound/元素访问全部语义正确。
            // 判定三要件: 实参是空括号整体引用 + callee 是 UDT 字段访问 + 该成员
            // 在 UDT 符号表里 arraySize>0 (inline 定长)。UDT 内动态数组成员
            // (isArrayDynamic, C 字段是 vb6_SafeArray1D*) 与类实例数组字段
            // (me->X) 不命中, 走各自正确路径不受影响。
            // lBound=0 与 UDT 定长数组的元素访问口径一致 (cgen 生成 lfFaceName[i]
            // 直接 C 下标, 不做 lower 偏移), elemSize 用 sizeof(首元素) 对 UDT
            // 元素同样成立。
            if (calleeParamIsArray && !wholeArr158 && node.positional[i]
                && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
                auto& callWrap44 = static_cast<IndexOrCallExpr&>(*node.positional[i]);
                if (callWrap44.positional.empty() && callWrap44.callee
                    && callWrap44.callee->kind == ASTNodeKind::MemberAccessExpr) {
                    auto& maWrap44 = static_cast<MemberAccessExpr&>(*callWrap44.callee);
                    if (maWrap44.object) {
                        std::string udtCType44 = inferUdtTypeOfExpr(*maWrap44.object);
                        const std::string prefix44 = "vb6_type_";
                        if (udtCType44.size() > prefix44.size()
                            && udtCType44.compare(0, prefix44.size(), prefix44) == 0) {
                            Symbol* udtSym44 = symTab_.lookupModule(
                                udtCType44.substr(prefix44.size()));
                            if (udtSym44 && udtSym44->kind == SymbolKind::UserDefinedType) {
                                std::string memWrap44 = Symbol::toLower(maWrap44.memberName);
                                for (auto& mi44 : udtSym44->udtMembers) {
                                    if (Symbol::toLower(mi44.name) != memWrap44) continue;
                                    if (mi44.arraySize > 0) {
                                        // 字段序: cDims, fFeatures, elemSize, elemType,
                                        // data, count, lBound, uBound, isDynamic
                                        // (vb6rtl_array.h vb6_SafeArray1D；首字段已由
                                        //  magic `signature` 换成 OLE 兼容的 cDims)。
                                        // 个数用 sizeof(数组)/sizeof(元素) 由 C 编译器
                                        // 自算 —— 语义层 UdtMemberInfo.arraySize 目前
                                        // 只是"是定长数组"的占位 (=1), 不是元素个数。
                                        // 账 #262: 那"一层 [0]"要按**秩**剥到底 —— 秩 2 的成员
                                        // C 类型是 `T f[r][c]`，`(f)[0]` 是一**行**，拿它算元素
                                        // 尺寸会把整行当一个元素 (秩 1 时逐字不变，所以语料零 churn)。
                                        // ⚠ 载体仍是 1-D 的 vb6_SafeArray1D：把多维成员整体交给
                                        // 一维描述符这一形语料里 0 处、也没实测过，这里只保证
                                        // "数出来的格数与字节"是对的，别把它读成"多维 ByRef 已支持"。
                                        Vb6Type elemT44 = static_cast<Vb6Type>(
                                            static_cast<uint16_t>(calleeParams[i].type)
                                            & ~static_cast<uint16_t>(Vb6Type::Array));
                                        std::string deep44 = "(" + argVal + ")";
                                        int32_t lay44 = mi44.arrayRank;
                                        if (lay44 < 1) lay44 = 1;
                                        for (int32_t d44 = 0; d44 < lay44; d44++) {
                                            deep44 += "[0]";
                                        }
                                        std::string cnt44 =
                                            "(int32_t)(sizeof(" + argVal
                                            + ")/sizeof(" + deep44 + "))";
                                        // 形参是 vb6_SafeArray1D** (指向"载体指针变量"
                                        // 的指针), 函数体 (*abBytes) 先解一层。所以不能
                                        // 只传 &(结构字面量) (那是 SafeArray1D*, 解一层
                                        // 会把描述符首 WORD 当指针 → AV 读 0x1 或 0xa1d1,
                                        // 首版实测) —— 外面再包一层"1 元素指针数组字面量"
                                        // 取址, 得到真正的 SafeArray1D**。两个复合字面量
                                        // 都在最外层 full-expression 内生存, 覆盖调用。
                                        // ⚠ 位置初始化器: 字段序 = vb6rtl_array.h 里
                                        //    { cDims, fFeatures, elemSize, elemType, data,
                                        //      count, lBound, uBound, isDynamic }。
                                        //    cDims/fFeatures 是 OLE SAFEARRAY 兼容前缀
                                        //    (1 / 0xA1D1), VB6 侧会把这块内存当 SAFEARRAY*
                                        //    读 .cDims —— 必须填对。
                                        argVal = std::string("&(vb6_SafeArray1D*[]){&(vb6_SafeArray1D){1, 0xA1D1, ")
                                            + "(int32_t)sizeof(" + deep44 + ")"
                                            + ", " + mapSaElemType(elemT44)
                                            + ", (void*)(" + argVal + ")"
                                            + ", " + cnt44 + ", 0, (" + cnt44 + " - 1), 0}}";
                                        wholeArr158 = true;
                                    }
                                    break;
                                }
                            }
                        }
                    }
                }
            }
            if (wholeArr158) {
                // 已重写为单个取址形式, 跳过下方 ByRef 分发.
            } else if (argVal.size() > 3 && argVal.substr(0, 2) == "(*" && argVal.back() == ')') {
                // (*x) → depends on callee param type:
                // If callee param is array (vb6_SafeArray1D**), arg (*x) means x is already vb6_SafeArray1D**,
                // so pass x directly (not &x which would be ***).
                // If callee param is non-array, (*x) → depends on whether x is a ByRef param of current function:
                //   - If x is a current-function ByRef param (C type T*), then (*x) is T, and callee expects T*.
                //     Since x itself is already T*, pass x directly (not &x which would be T**).
                //   - Otherwise (e.g. local variable holding a pointer), (*x) → &x to restore the pointer.
                std::string innerName = argVal.substr(2, argVal.size() - 3);
                if (calleeParamIsArray) {
                    argVal = innerName;
                } else {
                    // Fix 079: check if innerName is a ByRef param of the current function
                    bool isCurrentByRefParam = false;
                    Vb6Type curPType189 = Vb6Type::Unknown;
                    if (currentProc_) {
                        for (auto& p : currentProc_->P().params) {
                            if (Symbol::toLower(p.name) == Symbol::toLower(innerName) && !p.isByVal && !p.isParamArray) {
                                bool paramIsArray = (static_cast<uint16_t>(p.type) & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                                if (!paramIsArray) {
                                    isCurrentByRefParam = true;
                                    curPType189 = p.type;
                                }
                                break;
                            }
                        }
                    }
                    if (isCurrentByRefParam) {
                        // ByRef param of current function → already T*, pass directly
                        // Fix 189: 例外 — 被调方形参是 ByRef Variant (C: vb6_VARIANT*)
                        // 时不能直传 T*: 被调方 vb6_VariantFromValue((*p)) 会把 T 的
                        // 字节当 VARIANT.vt 解析 → 字段错位 → 解引用垃圾 BSTR →
                        // 0xC0000005. 按当前形参的 VB 类型重打包为字段式 VARIANT.
                        // 账 #305 §B218 (甲) 形A (第一百四十四刀): **工程类槽不在这个例外里** ——
                        // resolveTypeOrDefault 把类名折成 Variant, 于是 `Sub Take(p As <工程类>)`
                        // 也答真, 链形调用 (`Sub Outer(x As CB): Take x`) 被发成
                        //   vb6_Take((&(vb6_VARIANT){… vb6_ComObject_FromInstance(…, (void*)(*x))}))
                        // = 一枚 vb6_VARIANT* 喂进 vb6_cls_CB** (cl 只按不兼容指针放过) ⇒ 被调方一写
                        // 就打在那枚复合字面量的 vt 头上, 调用行之后没人写回 x, 而且每调用多铸一枚
                        // 没人放手的拥有型包装器 (实测 L1-after-chain term=0 = 调用者那枚再也拆不掉)。
                        // 判据与 092r / 下面 875 那一臂同一个口径: cParamClassPtrType。
                        // 判据与 092r / 下面 875 那一臂同一个口径: 只有**实参那一格自己也是工程类形参**
                        // (链 = 上游那一格的地址) 才直传; 泛对象 / Variant 那一格喂工程类槽仍按今天那样
                        // 打包 (§B187 待拍那一族, 本刀刻意不吃 —— 改了会把静默的错值变成响的堆损坏)。
                        std::string rep189;
                        if (i < calleeParams.size()
                            && (calleeParams[i].type == Vb6Type::Variant
                                || calleeParams[i].type == Vb6Type::Empty)
                            && !(!cParamClassPtrType(calleeParams[i]).empty()
                                 && procClassFormals_.count(Symbol::toLower(innerName)))) {
                            rep189 = wrapByRefVariantParamArg(innerName, curPType189);
                        }
                        argVal = rep189.empty() ? innerName : rep189;
                    } else {
                        // Local pointer variable → restore pointer with &
                        argVal = "&" + innerName;
                    }
                }
            } else if (argVal.size() > 2 && argVal.substr(0, 2) == "me" && argVal[2] == '-') {
                // me->field → &(me->field) (类成员字段取地址)
                argVal = "&(" + argVal + ")";
            } else {
                // Fix 064: As Any (Vb6Type::Unknown) ByRef 参数 — 传 void* 指针,
                // 不包装为 VARIANT. VB6 中 As Any 表示"任意类型指针",
                // 对数组元素应传 &(VB6_SA_AT(...)) 即首元素地址.
                // UDT ByRef 参数同理 — C 函数签名已是 UDT*, 传 &argVal 即可.
                bool isAsAnyParam = (i < calleeParams.size() && calleeParams[i].type == Vb6Type::Unknown);
                bool isUdtByRefParam = (i < calleeParams.size() && calleeParams[i].type == Vb6Type::UserDefinedType);

                // Fix 164x: 左值判定必须先剥离 UDT 字段链的注释后缀
                // "  /* udt objfield <CType> */" (cgen_util_classtype.cpp:392 追加).
                // 否则 Release.IUnk 判为字段链时因含空格/星号落入强转分支,
                // CopyMemory 的第一实参生成 (void*)(intptr_t)(Release.IUnk) —
                // 传字段值而非字段地址 → 运行时空指针写崩溃.
                // 仅剥离用于左值判断, 输出仍用原样 argVal 保留注释.
                std::string argValLv = argVal;
                size_t lvCmPos = argValLv.find("  /* udt objfield ");
                if (lvCmPos != std::string::npos) {
                    argValLv = argValLv.substr(0, lvCmPos);
                }

                // Fix 064b: VB6_SA_AT(...) 数组元素作为 ByRef 实参时,
                // 不应包装为 VARIANT 复合字面量, 应直接取地址.
                // 典型: PolyPolygon(hDC, uPoints(0), aSizes(0), nCount)
                //   uPoints(0) → VB6_SA_AT(vb6_type_POINTAPI, uPoints, 0)
                //   应生成 (void*)&(VB6_SA_AT(...)) 而非 (&(vb6_VARIANT){.bstrVal=...})
                bool isSaAtExpr = (argValLv.find("VB6_SA_AT(") == 0
                                   || argValLv.find("VB6_SA_ND_AT2(") == 0
                                   || argValLv.find("VB6_SA_ND_AT3(") == 0
                                   || argValLv.find("VB6_SA_ND_AT4(") == 0);
                if (isSaAtExpr && !isAsAnyParam && !isUdtByRefParam) {
                    // 数组元素作为 ByRef 参数: 当 calleeParams 缺失或类型不匹配时,
                    // 对 Declare 函数的 As Any 参数一律传 void*
                    if (calleeIsDeclare || i >= calleeParams.size()) {
                        isAsAnyParam = true;
                    }
                }

                if (isAsAnyParam || isUdtByRefParam) {
                    // As Any ByRef / UDT ByRef: 左值取地址, 非左值(字面量等)强转为void*
                    // Fix 069b: 对字面量(如 0)不能取地址 &(0) → C2101,
                    //   应直接强转 (void*)(intptr_t)(0).
                    bool isSimpleIdent = !argValLv.empty() && (std::isalpha(static_cast<unsigned char>(argValLv[0])) || argValLv[0] == '_');
                    if (isSimpleIdent) {
                        for (char c : argValLv) {
                            if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') {
                                isSimpleIdent = false;
                                break;
                            }
                        }
                    }
                    // Fix 056b: UDT字段链 (uFile.Data.ftLastWriteTime) 也是左值,
                    // 作为 ByRef UDT/AsAny 实参应取地址 &(x) 而非强转 (void*)(intptr_t)(x)
                    // Fix 084m: 字段链须允许 -> — With变量展开 (._vb6_with_2->SendBuffer)
                    // 也是左值字段链, 若判为非左值会生成 (void*)(intptr_t)(udt) → C2440
                    // Fix 190: 再允许 [] 下标 — 定长数组元素也是左值。VBFlexGrid.ctl:28348
                    //   CopyMemory .szText(0), ByVal StrPtr(Text), LenB(Text)
                    // 经 With 展开成 _vb6_with_776->szText[0]; 旧判定因含方括号视其为非左值,
                    // 落入下方 (void*)(intptr_t)(expr) 兜底 → 把首元素的**值**当成目的地址。
                    // NMTTDI 已清零, 该值即 0 → RtlMoveMemory 写 0x0, 鼠标悬停即 0xC0000005。
                    // 方括号内是下标表达式(右值, 任意写法), 括号外仍只允许 标识符/./->
                    bool isUdtFieldChain = !argValLv.empty() && (std::isalpha(static_cast<unsigned char>(argValLv[0])) || argValLv[0] == '_');
                    int chainSubscriptDepth = 0;
                    if (isUdtFieldChain) {
                        for (size_t ci = 0; ci < argValLv.size(); ci++) {
                            char c = argValLv[ci];
                            if (c == '[') { chainSubscriptDepth++; continue; }
                            if (c == ']') {
                                if (chainSubscriptDepth == 0) { isUdtFieldChain = false; break; }
                                chainSubscriptDepth--; continue;
                            }
                            if (chainSubscriptDepth > 0) continue;
                            if (std::isalnum(static_cast<unsigned char>(c)) || c == '_' || c == '.') continue;
                            if (c == '-' && ci + 1 < argValLv.size() && argValLv[ci + 1] == '>') { ci++; continue; }
                            isUdtFieldChain = false;
                            break;
                        }
                        if (chainSubscriptDepth != 0) isUdtFieldChain = false;
                    }
                    bool isSaAt = (argValLv.find("VB6_SA_AT(") == 0
                                   || argValLv.find("VB6_SA_ND_AT2(") == 0
                                   || argValLv.find("VB6_SA_ND_AT3(") == 0
                                   || argValLv.find("VB6_SA_ND_AT4(") == 0);
                    // Fix 086: 宏常量/NULL 不是左值 — TLS_LOCAL_LEGACY_VERSION 是
                    // #define, &(宏) → C2101; NULL 同理.
                    bool isConstMacro = (argValLv == "NULL") || isConstIdent(argValLv);
                    // Fix 090k: (*uFile).BufferArray / (*uFile)->field — ByRef UDT
                    // 参数解引用的字段链也是左值 (As Any / CopyMemory 实参应取地址
                    // &(field), 而非下方 else 的 (void*)(intptr_t)(expr) 强转 —
                    // Variant 字段值强转指针 → C2440 "无法从 vb6_VARIANT 转 intptr_t").
                    bool isDerefFieldChain = false;
                    if (!argValLv.empty() && argValLv[0] == '(' && argValLv.size() > 2 && argValLv[1] == '*') {
                        size_t depth090k = 0;
                        for (size_t ci090k = 0; ci090k < argValLv.size(); ci090k++) {
                            char c090k = argValLv[ci090k];
                            if (c090k == '(') depth090k++;
                            else if (c090k == ')') {
                                depth090k--;
                                if (depth090k == 0) {
                                    if (ci090k + 1 < argValLv.size() &&
                                        (argValLv[ci090k + 1] == '.' ||
                                         (argValLv[ci090k + 1] == '-' && ci090k + 2 < argValLv.size()
                                          && argValLv[ci090k + 2] == '>'))) {
                                        isDerefFieldChain = true;
                                    }
                                    break;
                                }
                            }
                        }
                    }
                    // P2 (A8): 「这段 C 是不是整只槽」只在这里问一次, 供进入判定与
                    // 取址方式 (临时变量 vs 复合字面量) 共用, 免得两半各问一套。
                    bool argIsSlot160h = false;
                    bool isLValue = (isSimpleIdent || isUdtFieldChain || isSaAt || argValLv.find("me->") == 0
                        || (argValLv.size() > 4 && argValLv[0] == '(' && argValLv[1] == '*' && argValLv.back() == ')')
                        || isDerefFieldChain)
                        && !isConstMacro;
                    // 工程内**返回 UDT 的函数调用** (ComplexNumbers.c_add(...)) 也是 UDT 右值,
                    // 与 090q 的 Declare 那一档同形 —— funcUdtRetCType_ 只登记 Declare/已知表,
                    // 内部函数不在其中, 于是落进下面的 intptr_t 兜底:
                    //   intptr_t _vb6_anytmp0 = (intptr_t)(vb6_ComplexNumbers_c_add(...));
                    // → C2440 'type cast': cannot convert from 'vb6_type_ComplexNumber' to
                    // 'intptr_t' (PhotoDemon Filters_Area.c 3673…, FormDroste.c 1044…).
                    // 用 AST 直接问 UDT 类型, 有就按 090q 同一条路落 UDT 临时再取址。
                    std::string argUdtCtype090q = argUdtRetCType090q;
                    if (argUdtCtype090q.empty() && i < node.positional.size() && node.positional[i]) {
                        argUdtCtype090q = inferUdtTypeOfExpr(*node.positional[i]);
                    }
                    if (isLValue) {
                        // 左值: 变量名、数组元素、me->field、(*ptr) 解引用 — 可以取地址
                        // 账 #305 §B218 (甲) 腿④ 第二道夹: 把一个**标识符**格子的地址交给外部
                        // Declare ⇒ 这一格从此由外面写, 本过程没经自己的主人拿过它。若它正好在
                        // 出口放手那张表里 (工程类那一档), 就把这一条撤掉 (只动类档, 视图档不动)。
                        if (isSimpleIdent) dropClassSlotRelease(argValLv);
                        argVal = "(void*)&(" + argVal + ")";
                    } else if (!argUdtCtype090q.empty()) {
                        // Fix 090q: 实参是返回 UDT 的函数调用 — VB6 把返回值拷入临时
                        // UDT 再传址 (As Any ByRef). C 不能直接强转 struct 值
                        // ((void*)(intptr_t)(struct) → C2440), 也不能用复合字面量
                        // 内联初始化 ((T){fnRetUdt()} MSVC C 报 C2440 "初始化…无法从
                        // T 转换") — 只能先求值到已声明临时再取址. 声明行挂 pending,
                        // 在包含本实参的语句行输出前落地 (CodeEmitter::flushPending),
                        // 保证 "声明先于引用". 例: cZipArchive pvVfsSetEof 内
                        // SetFileTime(..., pvToFileTime(dLastWriteTime)) (FILETIME).
                        std::string tmpAny090q = "_vb6_anytmp" + std::to_string(tempCounter_++);
                        c_.addPending(argUdtCtype090q + " " + tmpAny090q
                                      + " = " + argVal + ";");
                        argVal = "(void*)&" + tmpAny090q;
                    } else if (isConstMacro && argVal != "NULL") {
                        // Fix 086: 宏常量 → 用对应类型的复合字面量承载地址
                        std::string ccType = mapType(constIdentType(argVal));
                        if (ccType.empty() || ccType == "vb6_VARIANT") ccType = "int32_t";
                        argVal = "(void*)&(" + ccType + "){" + argVal + "}";
                    } else if (isVariantSlotElemRead(argVal)) {
                        // Fix 158f: Variant 数组元素整体引用作为 As Any ByRef 实参
                        // (VTableHandle.bas: VariantCopy ArgListRev(i),
                        // ArgList(UBound(ArgList) - i)). 元素是右值 (vb6_VariantArrayGet
                        // 返回值), (void*)(intptr_t)(vb6_VARIANT) → C2440. 用 RTL
                        // vb6_VariantArrayElemPtr(数组, 下标) 取底层槽位地址 — dest/src
                        // 都指向真实元素, VariantCopy 读写落位正确.
                        argVal = variantSlotElemAddrRead(argVal);
                    } else if ((argIsSlot160h = isVariantSlot(argVal, node.positional[i].get()))) {
                        // P2 (A8): 问句是「这段 C 是不是整只槽」。改前的两半各自为政：
                        // 进这一支问的是 isDefinitelyVariantExpr (类型), 决定取址方式问的
                        // 却是文本前缀表 isVariantSlot(argVal, nullptr) —— 裸 Variant 局部
                        // (`Dim v: v = Array(1,2,3)`) 的类型答 true、文本答 false, 于是落进
                        // 复合字面量 `(&(vb6_VARIANT){v})`, 用 v 去初始化首个成员 `.vt`
                        // ⇒ C2440。现在两半共用同一个带 AST 的槽问句。
                        // Fix 158g: Variant 值 (Variant 属性读取函数返回) 作为 As Any
                        // ByRef 实参 — VBFlexGrid.ctl: VariantCopy Cell, .CellTag
                        // (CellTag As Variant → vb6_VBFlexGrid_prop_get_CellTag(me)
                        // 返回 vb6_VARIANT). VB6 传临时副本地址; 复合字面量
                        // (&(vb6_VARIANT){expr}) 编译且运行时正确 (src 以值拷贝),
                        // (void*)(intptr_t)(vb6_VARIANT 结构值) → C2440.
                        // Fix 160-H: 上面那句"编译正确"只对**标量**实参成立。
                        // `(vb6_VARIANT){x}` 是**位置**初始化 → 用 x 初始化首个成员
                        // `.vt` (vb6_vartype 枚举), 而不是整体拷贝。实参本身就是
                        // vb6_VARIANT 时 → VBFlexGrid.c:22606
                        //   C2440 "初始化: 无法从 vb6_VARIANT 转换为 vb6_vartype"。
                        // 本文件其它分支要么用指定初始化器 (.vt=VT_BSTR,.bstrVal=…)
                        // 要么用 {0}, 只有此处漏了。改走 Fix 090q 的成熟套路:
                        // 求值到已声明临时再取址, 声明行挂 pending 保证先于引用。
                        if (argIsSlot160h) {
                            std::string tmpVar160h = "_vb6_vartmp" + std::to_string(tempCounter_++);
                            c_.addPending("vb6_VARIANT " + tmpVar160h + " = " + argVal + ";");
                            argVal = "(void*)&" + tmpVar160h;
                        } else if (node.positional.size() > i
                                   && isVariantType(node.positional[i].get())) {
                            // P2 (A8/C1): 类型是 Variant 但 C 是数组本体 (Array/Split/Filter、
                            // Variant() 返回) —— 不是槽, 不能位置初始化, 也不能把载体当
                            // void* 传。按 SafeArray 臂装箱到临时, 再把那个槽的地址交出去。
                            std::string tmpVar160h = "_vb6_vartmp" + std::to_string(tempCounter_++);
                            c_.addPending("vb6_VARIANT " + tmpVar160h + " = vb6_VariantFromValue("
                                          + argVal + ");");
                            argVal = "(void*)&" + tmpVar160h;
                        } else {
                            argVal = "(&(vb6_VARIANT){" + argVal + "})";
                        }
                    } else {
                        // 合并口径: 本 else 兜底两侧各自加了判别, 两者互斥可共存 ——
                        // 数值字面量取复合字面量地址 (上游 Fix 182), Variant 值取整型
                        // 载荷 (我们的 Fix 160w), 其余维持裸强转。
                        // Fix 182: As Any ByRef 的实参是数值字面量时, VB6 先把字面量求值到
                        // 临时存储, 再把该存储的地址传给形参. 直接强转 (void*)(intptr_t)(v)
                        // 是把数值本身当成指针 — cAsyncSocket 的
                        // ws_setsockopt(m_hSocket, ucsSolTCP, ucsSsoNoDelay, 1&, 4)
                        // 形参为 int32_t*, 收到地址 0x1 → WSAEFAULT(10014),
                        // Create 失败并关闭 socket, 后续 Bind 报 WSAENOTSOCK.
                        // 实测对照: optval=(char*)1 → ret=-1 wsaerr=10014;
                        //           optval=&(int32_t){1} → ret=0.
                        // 0 保持原有 (void*)0 行为 (Fix 069b 场景需要 NULL 指针),
                        // 其余复杂表达式维持原样, 控制影响面.
                        std::string litBody = argVal;
                        char litSuffix = 0;
                        if (!litBody.empty() && (litBody.back() == 'L' || litBody.back() == 'l'
                                                 || litBody.back() == 'f' || litBody.back() == 'F')) {
                            litSuffix = litBody.back();
                            litBody.pop_back();
                        }
                        bool isNumericLiteral = !litBody.empty();
                        for (char c : litBody) {
                            if (!std::isdigit(static_cast<unsigned char>(c))
                                && c != '.' && c != 'e' && c != 'E') {
                                isNumericLiteral = false;
                                break;
                            }
                        }
                        if (isNumericLiteral && litBody != "0") {
                            std::string ccType = "int32_t";
                            if (litBody.find('.') != std::string::npos
                                || litBody.find('e') != std::string::npos
                                || litBody.find('E') != std::string::npos) {
                                ccType = "double";
                            } else if (litSuffix == 'f' || litSuffix == 'F') {
                                ccType = "float";
                            }
                            argVal = "(void*)&(" + ccType + "){" + argVal + "}";
                        } else if (isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                            // Fix 160w: Variant 值 (COM 属性读取 vb6_VariantFromComResult 等)
                            // 作为 As Any ByRef 实参的非左值兜底 — (void*)(intptr_t)(struct)
                            // → C2440, 裸传 → C2172 (MainForm.c OleCreatePropertyFrame 参 8
                            // ByVal Pages.pElems: Web 后端该 Variant 的整型载荷即指针值).
                            // 用 vb6_VariantToLongPtr 取整型载荷再按值压回指针形参.
                            argVal = "(void*)(intptr_t)vb6_VariantToLongPtr(" + argVal + ")";
                        } else {
                            // Fix <vbeclipse>: **复杂右值表达式** 作为 ByRef(As Any/UDT)
                            // 实参 —— VB6 对 ByRef 形参一律传"一个存储的地址", 右值先求值
                            // 落临时再传址. 原先裸强转 `(void*)(intptr_t)(expr)` 是把
                            // **值**当指针, 被调方沿该"地址"读写 → 越界访问.
                            // 实测根因: MagneticWnd.cls
                            //   Private Sub zPatchRel(ByVal nAddr As Long, ...)
                            //       Call RtlMoveMemory(ByVal nAddr + nOffset, _
                            //                          nTargetAddr - nAddr - nOffset - 4, 4)
                            // 第 2 形参是 ByRef As Any, 拿到 (void*)(intptr_t)(rel) 后
                            // RtlMoveMemory 从地址 =rel 读 4 字节 (rel 常是负数/小值)
                            // → 0xC0000005 av read target=0xFEE3A55A; 补丁没写进机器码桩,
                            // 桩里跳 0 → 后续崩溃/堆损坏 (VbEclipse play78.exe 实测).
                            // 与 Fix 090q / Fix 160-H 同一套路: 声明行挂 pending, 保证先于引用.
                            // 例外: "0" 仍是 (void*)0 —— Fix 069b 场景要 NULL 指针语义.
                            if (argVal == "0" || litBody == "0") {
                                /* VB6: 字面量/常量传 ByRef As Any = 传装着该值的临时地址, 无指针语义 (ComCtlsDemo PtrToObj 实测: 旧特例发 (void*)0, RtlMoveMemory 读地址 0 启动即 AV) */
                                argVal = "(void*)&(int32_t){" + argVal + "}";
                            } else {
                                std::string tmpAnyRel = "_vb6_anytmp" + std::to_string(tempCounter_++);
                                c_.addPending("intptr_t " + tmpAnyRel
                                              + " = (intptr_t)(" + argVal + ");");
                                argVal = "(void*)&" + tmpAnyRel;
                            }
                        }
                    }
                } else {
                // Fix 072b: ByVal 覆盖 As Any 参数 — 传 (void*)(intptr_t)(val),
                // 不走复合字面量路径. 典型: SHCreateMemStream(ByVal 0, 0) 中
                // pInit As Any 是 ByRef, 但 ByVal 0 覆盖为传值, 应生成 (void*)0.
                bool isAsAnyByVal = (i < calleeParams.size() && calleeParams[i].type == Vb6Type::Unknown)
                                    && argHasByValOverride;
                if (isAsAnyByVal) {
                    // Fix 160w: ByVal 覆盖 As Any 的实参恰为 vb6_VARIANT (COM 属性
                    // 结果, 如 MainForm.frm:579 OleCreatePropertyFrame(..., ByVal
                    // Pages.pElems, ...) → 实参 vb6_VariantFromComResult(vb6_ComGetProp(
                    // Pages, L"pElems"))). (void*)(intptr_t)(vb6_VARIANT 结构值) →
                    // C2440 "无法从 vb6_VARIANT 转换到 long", 且按位强转也丢指针.
                    // pElems 底层是 Long 载荷的指针值 (IFontDisp** 数组头), 用
                    // vb6_VariantToLongPtr 取整型载荷再按原样压回 void* 实参.
                    if (isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                        argVal = "(void*)(intptr_t)vb6_VariantToLongPtr(" + argVal + ")";
                    } else {
                        argVal = "(void*)(intptr_t)(" + argVal + ")";
                    }
                } else {
                // 变量/非左值 → 复合字面量取地址; 变量 → &变量
                // 检查是否是简单标识符 (变量名, 以字母/下划线开头)
                bool isSimpleIdent = !argVal.empty() && (std::isalpha(static_cast<unsigned char>(argVal[0])) || argVal[0] == '_');
                if (isSimpleIdent) {
                    for (char c : argVal) {
                        if (!std::isalnum(static_cast<unsigned char>(c)) && c != '_') {
                            isSimpleIdent = false;
                            break;
                        }
                    }
                }
                if (argVal == "vb6_UserControl_ScaleWidth"
                    || argVal == "vb6_UserControl_ScaleHeight") {
                    // 宏展开是函数调用, 不可取址 — 走复合字面量分支.
                    isSimpleIdent = false;
                }
                if (isSimpleIdent && !argVal.empty()) {
                    // Fix 079: If the simple identifier is a ByRef param of the current function,
                    // it's already a pointer (T*) — pass directly, don't add &.
                    bool argIsCurrentByRefParam = false;
                    Vb6Type argCurPType189 = Vb6Type::Unknown;
                    if (currentProc_) {
                        for (auto& p : currentProc_->P().params) {
                            if (Symbol::toLower(p.name) == Symbol::toLower(argVal) && !p.isByVal && !p.isParamArray) {
                                argIsCurrentByRefParam = true;
                                argCurPType189 = p.type;
                                break;
                            }
                        }
                    }
                    if (argIsCurrentByRefParam) {
                        // ByRef param of current function → already T*, pass directly
                        // Fix 189: ByRef Variant 形参时需重打包 (同 (*x) 路径, 见上).
                        // 账 #305 §B218 (甲) 形A (第一百四十四刀): **工程类那一档不在这个口径里** ——
                        // `resolveTypeOrDefault` 把类名折成 Variant (类名只留在 typeRefName), 所以
                        // 上一行那道闸对 `Sub Take(p As <工程类>)` 同样答真, 于是链形调用
                        // (`Sub Outer(x As CB): Take x`) 发出
                        //   vb6_Take((&(vb6_VARIANT){.vt=VT_DISPATCH, .pdispVal=(IDispatch*)
                        //            vb6_ComObject_FromInstance(vb6_FindCoClassDesc("CB"), (void*)(*x))}))
                        // = 一枚 vb6_VARIANT* 喂进 vb6_cls_CB** 形参 (cl 只按不兼容指针放过), 被调方
                        // 一写就打在那枚复合字面量的 vt 头上, 而调用行之后没有任何东西写回 x; 每调用还
                        // 多铸一枚没人放手的拥有型包装器 (实测 L1-after-chain term=0 = 调用者那枚再也
                        // 拆不掉)。下面那条 092r 的同名守卫 (cParamClassPtrType) 就是为同一个根因设的,
                        // 这一臂欠它一道 —— 补上: 类槽那一档 x 本身就是 vb6_cls_X** (形参地址), 原样递出去。
                        std::string rep189b;
                        if (i < calleeParams.size()
                            && (calleeParams[i].type == Vb6Type::Variant
                                || calleeParams[i].type == Vb6Type::Empty)
                            && !(!cParamClassPtrType(calleeParams[i]).empty()
                                 && procClassFormals_.count(Symbol::toLower(argVal)))) {
                            rep189b = wrapByRefVariantParamArg(argVal, argCurPType189);
                        }
                        if (!rep189b.empty()) argVal = rep189b;
                    } else if (isConstIdent(argVal)) {
                        // Fix 084aa: 常量是 #define 宏 (vb6_BSTR_FromStr(...) 或数值字面量),
                        // 取址 &ERR_X 展开为函数结果取址 → C2102. 按形参类型复合字面量包装.
                        Vb6Type pType = Vb6Type::Variant;
                        if (i < calleeParams.size()) pType = calleeParams[i].type;
                        argVal = wrapConstArgForByRef(argVal, pType);
                    } else if (argVal == "NULL" || argVal == "nullptr") {
                        // Fix 092l: NULL/nullptr 字面量不可取址 — &NULL 触发
                        // C2101 "常量上的 &" (cTlsSocket 440:
                        //   FireOnCertificate(me, &NULL) → 应为 (&(vb6_VARIANT){0})).
                        // 按形参类型改用 C11 复合字面量.
                        std::string ct092l = "vb6_VARIANT";
                        if (i < calleeParams.size()) ct092l = mapType(calleeParams[i].type);
                        argVal = "(&(" + ct092l + "){0})";
                    } else if (i < calleeParams.size()
                               && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
                               && calleeParams[i].type == Vb6Type::Variant
                               && !cParamClassPtrType(calleeParams[i]).empty()) {                        // Fix <vbeclipse> (回归修复): `p.type == Variant` 有**两种**槽 ——
                        // 真 Variant 槽, 和**工程类槽** (`Sub UseCircle(c As Circle)`:
                        // resolveTypeOrDefault 把类名折成 Variant, 类名只留在 typeRefName,
                        // 而类模块发的是 `vb6_cls_ShapeAct** c`)。后者不是 Variant 槽:
                        // 落进下面的 092y default 分支会被装箱成 vb6_VARIANT*, 与形参
                        // 声明的 vb6_cls_ShapeAct** ABI 不符 → 被调方 `c.Move 1` 拿
                        // Variant 当类指针解引用 → 段错误 (实测 cc_act: 打印完 CC1:OK
                        // 即 rc=139, 门 #112/#116 两条红)。
                        // 判据用 cParamClassPtrType —— 它是"这个槽收不收类实例指针"的
                        // **唯一**口径 (走 cTypeForDeclaredTypeName → mapTypeRef, 与类模块
                        // 发定义那一份同一映射), ByVal 侧 Fix 091t 已在用; 这里补齐 ByRef 侧。
                        //
                        // Fix <vbeclipse> rev7: 交付方式与下游复合字面量路径的同名守卫**统一**
                        // —— 都先落临时再取址。原来这里直接 `"&" + deliverToClassSlot(...)`,
                        // 而 deliverToClassSlot 在实参是 Variant 值时会返回
                        // `(vb6_cls_X*)vb6_ComObject_GetInstance(vb6_VariantToObjectVal(v))`
                        // —— 那是**右值**, &(右值) = C2102。走落临时后两侧生成码同形。
                        // 账 #305 §B218 (甲) 形A (第一百四十四刀): **持有者直传** —— 实参那一格自己
                        // 就握着它交出去的那一枚引用时，把它的地址原样交给被调方，被调方的写回当场落在
                        // 调用者那一格上 (退旧由 腿② 那一臂做)，副本与「调用行之后没人写回」这两件事一起消失。
                        // 判据只有一处 = argHoldsProjectRefInOwnSlot（**问所有权，不问可寻址性**：ByVal
                        // 工程类形参照样寻址得到，可它从不 claim，退旧就是拆调用方还在用的实例 ⇒ 那一档
                        // 必须继续走临时量）。交付被 deliverToClassSlot 改写过的两形（Variant / 包装器槽
                        // = §B187 待拍那一族）压根不进这一臂。
                        {
                            const std::string clsSlot092r = cParamClassPtrType(calleeParams[i]);
                            // 账 #305 第二百零五刀: 这一站也交 AST —— 视图槽的「借来」那一形 (裸类变量)
                            // 由交付侧的主人认出实参的声明档是工程类实例，铸成带 NULL 守卫的视图。
                            const ASTNode* act092r = (i < node.positional.size())
                                ? node.positional[i].get() : nullptr;
                            if (argHoldsProjectRefInOwnSlot(argVal, clsSlot092r)
                                && deliverToClassSlot(clsSlot092r, argVal, act092r) == argVal) {
                                argVal = "&" + argVal;
                            } else {
                                const std::string tmpCls092r = classSlotTempName(clsSlot092r, tempCounter_++);
                                c_.addPending(clsSlot092r + " " + tmpCls092r + " = "
                                              + deliverToClassSlot(clsSlot092r, argVal, act092r) + ";");
                                // 账 #305 §B218 (甲) 形A (第一百四十四刀): 落临时量这一臂交出去的是
                                // **借来**的一枚 (ByVal 形参 / 泛对象槽 / 按名剥出来的实例)，而被调方
                                // 那一格从本刀起按 腿② 的形状**当场退旧** ⇒ 这一臂必须自己先付一枚，
                                // 调用行之后再把被调方留在临时量里的那一枚交回 (两位主人都在 cgen_com.cpp)。
                                registerClassArgRefCopyIn(clsSlot092r, tmpCls092r);
                                registerClassArgRefHandback(clsSlot092r, tmpCls092r);
                                argVal = "&" + tmpCls092r;
                            }
                        }
                    } else if (i < calleeParams.size()
                               && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
                               && calleeParams[i].type == Vb6Type::Variant
                               && node.positional[i]
                               && node.positional[i]->kind == ASTNodeKind::LiteralExpr
                               && (static_cast<const LiteralExpr*>(node.positional[i].get())->literalKind == LiteralKind::Null
                                || static_cast<const LiteralExpr*>(node.positional[i].get())->literalKind == LiteralKind::Empty)) {
                        // 账 #611: Null / Empty 字面量作 **ByRef Variant** 实参。
                        // 它们的 C 表达 `vb6_VariantNull()` / `vb6_VariantEmpty()` 已经
                        // 是整枚 vb6_VARIANT 值, 但 inferExprType 对这两个 LiteralKind
                        // 缺省答 Long (与 cgen_util_com.cpp 的 Empty/Null 注释同一格),
                        // 于是下面 Fix 092y 的分档落 Long 臂 ⇒
                        //   `(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(vb6_VariantNull())})`
                        // ⇒ cl C2440, 语义上还把 Null 变成了 Long。
                        // 例: `writer.Add "optionalTag", Null` (JSonWrite.Add 的 vValue
                        // 是 ByRef Variant)。用数组复合字面量取首元素地址, 把 RTL 构造
                        // 出的那枚 VARIANT 原样交给 ByRef 槽, 不猜 vb6_vt* 枚举值。
                        argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                    } else if (i < calleeParams.size()
                               && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
                               && calleeParams[i].type == Vb6Type::Variant) {
                        // Fix 092y: ByRef Variant 形参 + 简单标识符实参.
                        // C 签名为 vb6_VARIANT*, 直接 &(BSTR) 会把字符串当 Variant
                        // 解析 → 字段错位 → lDataLen=0、QR 段为空 (mdQRTest2_url).
                        // 与 2039 M22 分支一致: 按实参 VB 类型构造字段式复合字面量.
                        // 账 #305 §B161 (第四十九刀): 「这枚实参是不是数组本体」这一问必须在下面那条按
                        // VB 类型分档的 switch **之前**问完 —— inferExprType 对**模块级**数组答的是**元素**档
                        // (Long/Byte/String/Boolean), 分档于是走标量那几臂, 把描述符指针塞进标量槽:
                        // `.lVal=(int32_t)(arr)`, 而 String() 那一臂连 cast 都没有 (`.bstrVal=arr`)。实测被调方
                        // 读数 3/"Long"、17/"Byte"、8/"String", 元素读静默答 evt=0 val=0 (x64/x86 两台同形),
                        // 而 VB6 交的是 8195/"Long()" 这一族。第四十八刀把这条判据放在 default 里, 只打到了
                        // 过程内 Dim 的数组 (那才落 default) —— 判据没错, 位置错; 语料里 VBHacks.IsArrayInitialized
                        // 那 26 行走的全是标量臂。探针矩阵 .build/k48probe/P49Main.bas 八条形状全录在案。
                        // 这里只答一次「是不是数组」, 装箱本身发在分档之后 (下面那段); 类数组 (arrayClassElemTypes_)
                        // 与晚绑定对象/工程类实例仍归原来那两条臂。
                        std::string arrLs92y = argVal;
                        std::transform(arrLs92y.begin(), arrLs92y.end(),
                                       arrLs92y.begin(), ::tolower);
                        // 分档那几臂对数组答的是元素档, 那个结果一律丢掉 —— 装箱吃的是**进来那一枚** argVal,
                        // 所以这里先把原样存下。
                        const std::string arrRaw92y = argVal;
                        // 第五十刀: 这一问收进唯一出口 isArrayCarrierArgName (cgen_util_type.cpp) ——
                        // COM 实参打包那一格问的是同一句话, 两处各写一遍就是下一次漏档的现场。
                        const bool arrArg92y = isArrayCarrierArgName(arrLs92y, argVal);
                        Vb6Type argVbType92y = inferExprType(*node.positional[i]);
                        switch (argVbType92y) {
                            case Vb6Type::String:
                                // filterList 刀: 实参已经是一枚**按值交回的 vb6_VARIANT**
                                // (槽元素读 / 运行期判档读) 时不能当 BSTR 装箱 —— 那会把
                                // 一整只 Variant 塞进 .bstrVal，下游按 BSTR 步长读 = 垃圾指针。
                                // 推断说 String 是因为 `rs(x)` 这类默认成员读在无类型库时
                                // 回落 String 档，实际交回的是 Variant，故这里认文本。
                                if (isVariantValueText(argVal))
                                    argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                else
                                    argVal = "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=" + argVal + "})";
                                break;
                            case Vb6Type::Long:
                            case Vb6Type::Integer:
                                // 账 #611: Null/Empty 常量的 C 表达已是整枚 vb6_VARIANT
                                // 值 (`vb6_VariantNull()`), inferExprType 却缺省答 Long
                                // ⇒ `(int32_t)(vb6_VARIANT)` cl C2440, 且把 Null 变 Long。
                                if (argVal == "vb6_VariantNull()" || argVal == "vb6_VariantEmpty()")
                                    argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                else
                                    argVal = "(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Double:
                            case Vb6Type::Single:
                                argVal = "(&(vb6_VARIANT){.vt=VT_R8, .dblVal=(double)(" + argVal + ")})";
                                break;
                            case Vb6Type::Boolean:
                                argVal = "(&(vb6_VARIANT){.vt=VT_BOOL, .boolVal=(int16_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Byte:
                                argVal = "(&(vb6_VARIANT){.vt=VT_UI1, .bVal=(uint8_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Date:
                                argVal = "(&(vb6_VARIANT){.vt=VT_DATE, .dblVal=(double)(" + argVal + ")})";
                                break;
                            default: {
                                // Fix <vbeclipse>: 实参是**晚绑定对象** (C 类型 void* =
                                // IDispatch*) 时, `&argVal` 交出去的是 `void**` —— 只有 4
                                // 字节, 而被调方按 `vb6_VARIANT*` 解析: x86 上 vb6_VARIANT
                                // 是 16 字节, 于是 `vb6_VariantFromValue((*Item))` 读到
                                // **越界的栈字节**; 若这些字节恰好凑出 vt=VT_BSTR/VT_DISPATCH,
                                // 随后的 vb6_VariantClear 会 free 一个垃圾指针 → 堆损坏
                                // (实测 play78.exe: 0xC0000374, 之前是 NULL 数组的 0xC0000005)。
                                // VB6 语义: 非 Variant 实参传给 ByRef Variant 形参要**拷进
                                // 临时 Variant** 再传址。用 vb6_VariantFromValue 装箱 ——
                                // 它是 _Generic, 且对 void* 选 vb6_VariantObject (VT_DISPATCH),
                                // 正是 knownObjectVars_ 那一族在 C 侧的表示。
                                // 实证: ucPerspective.AddView 的 `m_Views.Add ViewId, l_View`
                                // (List.Add(ByVal Key, ByRef Item As Variant, …)),
                                // l_View 由 Fix 179a 装成 IDispatch 后落进 knownObjectVars_。
                                std::string argLs92y = argVal;
                                std::transform(argLs92y.begin(), argLs92y.end(),
                                               argLs92y.begin(), ::tolower);
                                // 两条不同的装箱路径, 顺序不能反:
                                // (1) knownObjectVars_ = 晚绑定对象, C 侧就是 IDispatch* (void*)
                                //     → 直接 vb6_VariantFromValue。
                                // (2) 工程类实例: C 侧是**裸结构体指针** vb6_cls_<C>*, 不是
                                //     IDispatch。直接装箱成 VT_DISPATCH 的话, List/Variant 里
                                //     存的是裸结构体地址, 后续 vb6_VariantClear/Release 会把
                                //     它的首字段 (__comObj) 当 vtable 解引用 → **堆损坏**
                                //     (实测 Perspective.AddFolder 的
                                //      `m_Folders.Add FolderId, AddFolder`, 返回变量是
                                //      `vb6_cls_Folder*`)。必须先经 vb6_ComObject_FromInstance
                                //      包成真 IDispatch —— 与 cgen_setlet Fix 179a 同口径。
                                //     FromInstance 的 1 个引用按头文件说明直接转移给 VARIANT。
                                //     判据 inferClassTypeOfExpr (与 Fix 101 同源)。
                                const bool isObjVar92y = knownObjectVars_.count(argLs92y) > 0;
                                // 账 #305 第一百七十二刀 站E: 实参本身是一枚**视图**
                                // (`Dim/形参 As <legacy 接口>`) ⇒ 问第一百七十一刀那位唯一主人
                                // `legacyViewBoxExpr`，与 wrapVariantValue / boxToVariant 那两站共用
                                // 同一句答案 (身份按指针查 `vb6_VariantFromProjectInstance`)。
                                // 为什么这一站单独欠着: inferClassTypeOfExpr 对视图槽答的是**接口宿主
                                // 名** (Ray.vbp 实测 = "RayTraceable")，于是下面那句按类名包的
                                // `vb6_FindCoClassDesc("RayTraceable")` 查不中 desc，还把整枚值结构体
                                // `(void*)(TargetObj)` 喂进形参 = C2440 + C2198 (RayTrace.c(158))。
                                // 所有权口径与 §B217 那条一字相同: 装箱多取的那一枚仍登记给语句末。
                                {
                                    const std::string viewBox172e =
                                        legacyViewBoxExpr(node.positional[i].get(), argVal);
                                    if (!viewBox172e.empty()) {
                                        const std::string tmp172e = "_vb6_vararg_"
                                            + std::to_string(ansiCounter_++);
                                        c_.emitLine("vb6_VARIANT " + tmp172e + " = " + viewBox172e
                                                    + ";  /* Fix <vbeclipse>: ByRef Variant 实参装箱 */");
                                        boxTempsToClear_.push_back({tmp172e, c_.indentLevel()});
                                        argVal = "&" + tmp172e;
                                        break;
                                    }
                                    // 账 #305 (R4 收口): 同一站的**新式**视图档 (薄指针)。
                                    const std::string viewBoxR4 =
                                        ivrefViewBoxExpr(node.positional[i].get(), argVal);
                                    if (!viewBoxR4.empty()) {
                                        const std::string tmpR4 = "_vb6_vararg_"
                                            + std::to_string(ansiCounter_++);
                                        c_.emitLine("vb6_VARIANT " + tmpR4 + " = " + viewBoxR4
                                                    + ";  /* Fix <vbeclipse>: ByRef Variant 实参装箱 */");
                                        boxTempsToClear_.push_back({tmpR4, c_.indentLevel()});
                                        argVal = "&" + tmpR4;
                                        break;
                                    }
                                }
                                std::string argCls92y =
                                    isObjVar92y ? std::string()
                                                : inferClassTypeOfExpr(*node.positional[i]);
                                // Fix <vbeclipse>: **本函数的返回值变量** (实参 C 名正是
                                // currentReturnVar_, 如 vb6_ret_AddPerspective)。它的 C 类型是
                                // 原生 `vb6_cls_<C>*`, 不是 IDispatch, 而上面两条判据都够不着它:
                                //   - knownObjectVars_ 里没有 (它不是 void*, 是 vb6_cls_*)
                                //   - inferClassTypeOfExpr 按**裸 VB 名**查类, 返回值变量在符号表
                                //     里叫 vb6_ret_<N>, 名字对不上 → 返回空
                                // 于是回落 `&argVal` —— 把 4 字节槽当 16 字节 vb6_VARIANT*
                                // (x64 是 8 vs 24) 交出去, 数组里存进**越界读来的垃圾 Variant**。
                                // 实证: Perspective.AddPerspective 的
                                //   `m_Perspectives.Add PerspectiveId, AddPerspective`
                                // → ShowPerspective 里 `Contains(id)` 为真但 `Item(id)` 返回
                                //   Nothing ⇒ 项目自己 Err.Raise 1 "No perspective found!"
                                //   ⇒ 未处理 ⇒ ExitProcess(1)。
                                // 用 currentReturnCType_ (Fix 054 保存的返回类型 C 名) 判类,
                                // 与 cgen_with.cpp 的 With-返回值变量修复同口径 —— 天然只在本
                                // 过程内成立。
                                if (!isObjVar92y && argCls92y.empty()
                                    && !currentReturnVar_.empty() && argVal == currentReturnVar_
                                    && currentReturnCType_.rfind("vb6_cls_", 0) == 0) {
                                    argCls92y = currentReturnCType_.substr(8);
                                    if (!argCls92y.empty() && argCls92y.back() == '*') argCls92y.pop_back();
                                }
                                // C2065 族① (`cmdFlyoutLock`): 整枚**控件数组**作 ByRef Variant
                                // 实参 (`UserControls.ThemeFlyoutControls cmdFlyoutLock`, 13 个
                                // Toolpanel 各一处)。单枚控件走下面 FromInstance 那条; 控件数组
                                // 在 VB6 里交给 Variant 的是**一枚 Variant 数组** (元素是各控件
                                // 对象)。照单枚口径包会把数组描述符当实例:
                                // `(void*)(cmdFlyoutLock)` —— C 里只有 `vb6_arr_cmdFlyoutLock`,
                                // 没有这个名字 ⇒ C2065。判据问 knownControlArrays_ (当前窗体
                                // 的设计期控件数组表), 不认名字清单; 载体出口是
                                // vb6_CtrlArrToVariantArray (与单枚同源, 借出包装器)。
                                if (!isObjVar92y && !argLs92y.empty()
                                    && knownControlArrays_.count(argLs92y)) {
                                    // 数组变量名按设计期拼写（声明就是 `vb6_arr_<设计名>`）；
                                    // 源码里 `Text1` 与设计名 `text1` 大小写不同，直接发源码拼写会 C2065。
                                    auto itCaCanon = knownFormControlOriginalNames_.find(argLs92y);
                                    const std::string caOrig92y = (itCaCanon != knownFormControlOriginalNames_.end())
                                        ? itCaCanon->second : argVal;
                                    const std::string tmpCA92y = "_vb6_vararg_"
                                        + std::to_string(ansiCounter_++);
                                    c_.emitLine("vb6_VARIANT " + tmpCA92y
                                        + ";  /* C2065 族①: 整枚控件数组 → Variant 数组 */");
                                    c_.emitLine("vb6_CtrlArrToVariantArray(&" + tmpCA92y + ", &vb6_arr_"
                                        + caOrig92y + ", "
                                        + (argCls92y.empty() ? std::string("NULL")
                                                             : ("\"" + argCls92y + "\""))
                                        + ");");
                                    boxTempsToClear_.push_back({tmpCA92y, c_.indentLevel()});
                                    argVal = "&" + tmpCA92y;
                                    break;
                                }
                                // Fix <VBFlexGridDemo>: 已知 **Variant 变量**不能走这两条
                                // 装箱。cExprIsVariant 只认函数表达式 (vb6_VariantXxx( 前缀),
                                // 裸变量名一律 false; 而 knownObjectVars_ 全程不清空, 别的
                                // 模块 `Dim Value As Object` 会把 "value" 留在里面 ⇒
                                // isObjVar92y 为真 ⇒ 把 vb6_VARIANT 强转 (void*) 装箱
                                // ⇒ C2440 "无法从 vb6_VARIANT 转换为 void *"
                                // (VBFlexGrid.c prop_set_CellTag / prop_let_CellText 等 6 处)。
                                // BASE(8c3e981) 发的是 `&Value` (形参本身可寻址), 这里补上
                                // knownVariantVars_ 判据后正好回到那条 else 分支。
                                // fix fl-rs-variant: **前期绑定 COM 接口变量** (`Dim rs As New Recordset`
                                // → `vb6_ComIface__Recordset*`) 也落在这条 default 臂里: 它不在
                                // knownObjectVars_ (那是 void* 晚绑定档), inferClassTypeOfExpr 也答空
                                // (不是工程类) ⇒ 旧口径走 else 的 `&argVal`, 把 4/8 字节的接口指针槽
                                // 当 16/24 字节的 `vb6_VARIANT*` 交出去。实证 filterList:
                                // `lvFilter.LoadRecordset rs` 的形参是无类型 Variant, 被调方
                                // TypeName(rs) 读到 "Variant" ⇒ 直接弹
                                // "FilterList.LoadRecordset unexpected type: Variant" 并 Exit Function。
                                // 判据问 knownTypedComVars_ (cgen_with.cpp Fix 043b 的同一句口径),
                                // 装箱口径与 void* 档一致: vb6_VariantFromValue 的 void* 臂自己 AddRef,
                                // 多取那一枚由 boxTempsToClear_ 在语句末收回。
                                const bool isTypedCom92y = knownTypedComVars_.count(argLs92y) > 0;
                                if ((isObjVar92y || isTypedCom92y || !argCls92y.empty())
                                    && !isVariantSlot(argVal, nullptr)  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                                    && !knownVariantVars_.count(argLs92y)) {
                                    // 落一个**具名** Variant 临时再传址 ——
                                    // 不能用复合字面量 `(vb6_VARIANT){vb6_VariantFromValue(x)}`:
                                    // 那是聚合初始化, 第一个初始化式会去初始化首成员 `vt`
                                    // (类型 vb6_vartype) → C2440 "无法从 vb6_VARIANT 转换为
                                    // vb6_vartype" (实测 Perspective.c:115 等 7 处)。
                                    // 具名临时也正是 VB6 语义 (非 Variant 实参拷进临时 Variant)。
                                    std::string tmp92y = "_vb6_vararg_" +
                                    std::to_string(ansiCounter_++);
                                    std::string boxed92y = (isObjVar92y || isTypedCom92y)
                                        ? ("(void*)(" + argVal + ")")
                                           : ("(void*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc(\""
                                           + argCls92y + "\"), (void*)(" + argVal + "))");
                                    c_.emitLine("vb6_VARIANT " + tmp92y
                                        + " = vb6_VariantFromValue(" + boxed92y
                                        + ");  /* Fix <vbeclipse>: ByRef Variant 实参装箱 */");
                                    // 账 #305 §B217 (第一百二十一刀): `vb6_VariantFromValue` 落到
                                    // void* 那一臂 = `vb6_VariantObject`, 它**自己就 AddRef**
                                    // (vb6rtl_variant.h:243-248), 而上面那句 `From*Instance` 已经
                                    // 取过一枚 ⇒ 每次调用两枚。站点自己只该留下一枚(实例自己的那一枚,
                                    // 归属由唯一发码处答), 装箱多取的这一枚登记下来, 由 emitStmt 在
                                    // 这条语句末收回 —— 与 ansiOutParams_/ansiTempsToFree_ 同一条道。
                                    boxTempsToClear_.push_back({tmp92y, c_.indentLevel()});
                                    argVal = "&" + tmp92y;
                                } else {
                                    // Variant 变量 / UDT 字段: 值已是 vb6_VARIANT 且可寻址。
                                    argVal = "&" + argVal;
                                }
                                break;
                            }
                        }
                        if (arrArg92y) {
                            // §B161: 交出去的是装箱后的槽 —— 仍走 vb6_VariantFromValue, _Generic 认
                            // vb6_SafeArray1D*/ND* 那一档 = 第四十六刀的载体出口, 标签问描述符自己。必须落
                            // **具名**临时: 复合字面量 (vb6_VARIANT){vb6_VariantFromValue(x)} 是聚合初始化,
                            // 第一个初始化式会去初始化 vt 字段 → C2440。ByRef 回写刻意不做 (§B160 口径)。
                            std::string tmpArr92y = "_vb6_arrarg_" + std::to_string(ansiCounter_++);
                            // filterList 刀: 装箱走**带元素档**那一口。`vb6_VariantFromValue` 在描述符
                            // 不在时 (首次 ReDim 之前的 `Dim f() As String`) 只写得出
                            // vtArray|vtVariant —— 声明档 String 就在这一步丢掉了, 被调方
                            // `ReDim ary(0)` 于是建成 Variant(), 回写后调用方按 BSTR 步长读 = AV 0x4。
                            // argVbType92y 对数组答的**不一定是**元素档: 过程内 `Dim f() As String`
                            // 的 inferExprType 答 Variant (只有模块级那几格答元素档)。声明档住
                            // arrayElemTypes_ 里, 与访问侧 VB6_SA_AT 同一张表 —— 问同一个出口
                            // resolveReDimElemType (cgen_redim 的元素档也是它给的)。
                            Vb6Type elemT92y = arrArg92y
                                ? resolveReDimElemType(arrLs92y, nullptr)
                                : argVbType92y;
                            std::string saElem92y = mapSaElemType(elemT92y);
                            c_.emitLine("vb6_VARIANT " + tmpArr92y + " = vb6_VariantArrayTyped("
                                + arrRaw92y + ", " + saElem92y
                                + ");  /* Fix <vbeclipse> §B161: ByRef Variant 数组实参装箱 (带声明元素档) */");
                            // 账 §B161 补 (filterList 刀): 装箱走的是深拷副本，被调方
                            // `ReDim Preserve ary(...)` 改的是副本 —— 调用行之后把副本交回
                            // 调用方那一格，否则 `push f, x` 之后 UBound(f) 报 9（实测）。
                            // 只在实参真是**数组变量**时回写（arrArg92y 的判据就是
                            // isArrayCarrierArgName，右值/成员链一律不进来）。
                            //
                            // ★排序不能靠 addPostLine: 它的语义是「下一条 emitLine 之后」——
                            // 实参提升的临时量（`_ag10` / `_eg9`）恰好在那之前发，回写就落在
                            // **调用之前**：实测 RS2 探针 f 永远是 NULL，`For Each x In f`
                            // 报 9，filterList 里被 On Error Resume Next 吞掉 ⇒ 0 行。
                            // 语句位置（comPropWriteWindow_）改挂 comPropWrites_ 那张表 ——
                            // 它的 setter 就在 visit(CallStmt) 的调用行**之后**发。
                            // 表达式位置（`y = foo(arr)`）没有“调用之后”这个位置，仍走旧道。
                            const std::string wbLine = "vb6_VariantArrayWriteBack(&" + tmpArr92y
                                + ", &" + arrRaw92y + ");  /* 账 §B161 补: ByRef Variant 数组实参回写 */";
                            if (comPropWriteWindow_) {
                                comPropWrites_.push_back(ComPropWriteBack{"", wbLine, ""});
                            } else {
                                c_.addPostLine(wbLine);
                            }
                            argVal = "&" + tmpArr92y;
                        }
                    } else if (calleeIsDeclare && i < calleeParams.size()
                               && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
                               && calleeParams[i].type != Vb6Type::Variant
                               && calleeParams[i].type != Vb6Type::Unknown
                               && calleeParams[i].type != Vb6Type::UserDefinedType
                               && !(static_cast<uint16_t>(calleeParams[i].type) & static_cast<uint16_t>(Vb6Type::Array))
                               && argVal.size() > 1 && argVal[0] != '_'
                               && (std::isalpha(static_cast<unsigned char>(argVal[0])))
                               && (isVariantSlot(argVal, nullptr)  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                                   || knownVariantVars_.count(Symbol::toLower(argVal)) > 0)) {
                        // Fix 133: Variant 变量作为 Declare 标量 ByRef 出参
                        // (Dim hFont: GdipCreateFont(..., hFont), hFont 是 Variant)。
                        // C 签名是 int32_t*, 直接 &hFont 会把字体句柄写进 VARIANT.vt
                        // → 出参永远读不回来 (Charts 2020: GdipMeasureString rc=2,
                        // 标题高度 0 → 标题与绘图区重叠)。
                        // VB6 语义: 传临时标量, 调用后回写 Variant。
                        // Fix 133x: ByRef LongPtr 形参时临时变量必须是 intptr_t,
                        // 否则 GdipCreateFont 把 64 位 GDI+ Font 指针写进 int32 → 截断,
                        // 后续 GdipMeasureString 解引用坏指针 → x64 下 0xC0000005
                        // (Charts 2020 ucChartArea/ucPieChart GetTextSize, 标题文字崩溃)。
                        bool isLp133x = (i < calleeParams.size()
                                        && (calleeParams[i].type == Vb6Type::LongPtr
                                            || calleeParams[i].type == Vb6Type::ULong));
                        std::string vref = "_vbvref" + std::to_string(tempCounter_++);
                        if (isLp133x) {
                            c_.addPending("intptr_t " + vref
                                          + " = vb6_VariantToLongPtr(" + argVal + ");");
                            c_.addPostLine("vb6_VariantSetI8(&" + argVal + ", " + vref + ");");
                        } else {
                            c_.addPending("int32_t " + vref
                                          + " = (int32_t)vb6_VariantToDouble(" + argVal + ");");
                            c_.addPostLine("vb6_VariantSetI4(&" + argVal + ", " + vref + ");");
                        }
                        argVal = "&" + vref;
                    } else {
                        // 账 #305 §B187 第五腿: ByRef 泛对象形参那一座桥 —— 判据与两句发码
                        // 全在 bridgeByRefLateSlotArg 一处 (为什么这里得按**运行期的值**问、
                        // 为什么装箱与剥回都只许动调用方自己那一格, 见定义处注释)。
                        if (i < calleeParams.size() && i < node.positional.size()) {
                            bridgeByRefLateSlotArg(calleeParams[i], argVal,
                                                   node.positional[i].get());
                        }
                        /* ucTreeView: 实参是一枚**用户控件**实例名, 而它在生成的 C 里
                           根本没有同名变量 (控件以 vb6_hwnd_<名> 句柄表示)。此前直接
                           `&TVP` ⇒ C2065 (Form2.c:240 `cTE.Init TVP`)。这里按被调方
                           形参的类指针类型 (cParamClassPtrType) 造一个复合字面量临时槽,
                           其值取该控件实例指针。 */
                        {
                            std::string lvName = argVal;
                            const size_t sp = lvName.find("  /*");
                            if (sp != std::string::npos) lvName = lvName.substr(0, sp);
                            bool bareIdent = !lvName.empty()
                                && (std::isalpha((unsigned char)lvName[0]) || lvName[0] == '_')
                                && lvName.find_first_of(".(>[") == std::string::npos;
                            std::string clsPtr = (i < calleeParams.size())
                                ? cParamClassPtrType(calleeParams[i]) : std::string();
                            auto itUcv = bareIdent
                                ? knownUserControlCtrlVars_.find(Symbol::toLower(lvName))
                                : knownUserControlCtrlVars_.end();
                            /* 成员调用 (`cTE.Init TVP, …`) 的形参表可能不在 calleeParams
                               里 (那条路单独解析), 这里按 callee 的类成员再查一遍。
                               仍拿不到时, 只要实参确实是 UC 实例名就按控件注册表里的
                               .ctl 类名拼 vb6_cls_<类名>* —— 控件在 C 侧没有同名变量,
                               除「本类实例指针」外没有别的正确形态 (发 `&TVP` 必然 C2065)。 */
                            if (itUcv != knownUserControlCtrlVars_.end()) {
                                std::vector<ParameterInfo> mp092;
                                bool mb092 = false;
                                if (clsPtr.empty() && node.callee
                                    && node.callee->kind == ASTNodeKind::MemberAccessExpr) {
                                    auto& ma092 = static_cast<MemberAccessExpr&>(*node.callee);
                                    std::string mcls092 = ma092.object
                                        ? inferClassTypeOfExpr(*ma092.object) : std::string();
                                    if (!mcls092.empty()
                                        && findClassMemberCallParams(mcls092, ma092.memberName,
                                                                     mp092, mb092)
                                        && i < mp092.size()) {
                                        clsPtr = cParamClassPtrType(mp092[i]);
                                        if (clsPtr.empty() && !mp092[i].typeRefName.empty()
                                            && Symbol::toLower(mp092[i].typeRefName)
                                                   == Symbol::toLower(itUcv->second)) {
                                            clsPtr = "vb6_cls_" + itUcv->second + "*";
                                        }
                                    }
                                }
                                if (clsPtr.empty() && i < calleeParams.size()
                                    && !calleeParams[i].typeRefName.empty()
                                    && Symbol::toLower(calleeParams[i].typeRefName)
                                           == Symbol::toLower(itUcv->second)) {
                                    clsPtr = "vb6_cls_" + itUcv->second + "*";
                                }
                                if (clsPtr.empty()) clsPtr = "vb6_cls_" + itUcv->second + "*";
                            }
                            if (!clsPtr.empty() && itUcv != knownUserControlCtrlVars_.end()) {
                                argVal = "&((" + clsPtr + "){ "
                                       + ucInstanceThisPtrExpr(clsPtr, "vb6_hwnd_" + cIdent(lvName))
                                       + " })";
                                goto byrefArgDone1259;
                            }
                        }
                        argVal = "&" + argVal;
                    }
                    byrefArgDone1259:;
                } else {
                    // Fix 092z: 左值字段链 (With对象 _vb6_with_N->字段 / me->字段 /
                    // 虚UDT字段) 也是可寻址左值 → 生成 &(字段) 而非复合字面量.
                    // With 前 ByRef Long 字段 (QRCodegenMakeAlphanumeric →
                    // pvAppendBitsToBuffer ..., .Data, .BitLength) 若走复合字面量
                    // 会复制字段值到临时 int32, 被调方 (*lBitLen)++ 只改临时值 →
                    // 字段永不增长 → 位写入偏移全零 (HELLO WORLD 无法解码).
                    // Fix 164x: 同样先剥离 "  /* udt objfield */" 注释后缀再判左值.
                    std::string argValLv092z = argVal;
                    size_t lvCmPos092z = argValLv092z.find("  /* udt objfield ");
                    if (lvCmPos092z != std::string::npos) {
                        argValLv092z = argValLv092z.substr(0, lvCmPos092z);
                    }
                    bool isLvChain092z = !argValLv092z.empty() && (std::isalpha(static_cast<unsigned char>(argValLv092z[0])) || argValLv092z[0] == '_');
                    // b903 (VBDX9 CWLoadPic: D3DXCreateTextureFromFileExW(..., Pic.Tex)):
                    // 解引用字段链 `(*p).Field` 同样可寻址。旧扫描不认括号，会把上面
                    // Fix 090k 判出的 true 又扫回 false，落到 `(&(intptr_t){(*Pic).Tex})`
                    // 复合字面量副本 —— 出参纹理指针写进临时量即丢，Pic.Tex 永远 NULL。
                    size_t scanStart092z = 0;
                    if (!isLvChain092z && argValLv092z.size() > 2 && argValLv092z[0] == '(' && argValLv092z[1] == '*') {
                        // Fix 090k: (*ptr)->field / (*ptr).field 解引用字段链也是左值
                        int depth092z = 0;
                        for (size_t ci092z = 0; ci092z < argValLv092z.size(); ci092z++) {
                            char c092z = argValLv092z[ci092z];
                            if (c092z == '(') depth092z++;
                            else if (c092z == ')') {
                                depth092z--;
                                if (depth092z == 0) {
                                    if (ci092z + 1 < argValLv092z.size() &&
                                        (argValLv092z[ci092z + 1] == '.' ||
                                         (argValLv092z[ci092z + 1] == '-' && ci092z + 2 < argValLv092z.size()
                                          && argValLv092z[ci092z + 2] == '>'))) {
                                        isLvChain092z = true;
                                        scanStart092z = ci092z + 1;  // 跳过 (*...) 组，只校验后续字段链
                                    }
                                    break;
                                }
                            }
                        }
                    }
                    // Fix 113f: VB6_SA_AT(TYPE, arr, idx).field / ->field — UDT 数组
                    // 元素字段访问也是**可寻址左值** (VB6_SA_AT 是 RTL 中唯一产出左值
                    // 的函数式宏, 展开为 ((T*)arr->data)[idx - arr->lBound] 元素).
                    // 必须生成 &(expr) 而非复合字面量**副本**: 否则被调方对 ByRef 数组
                    // 形参 ReDim/写回只改临时副本, 调用方字段永不更新.
                    // Charts 2020 ucTreeMaps.Draw: Squarified m_Serie(i).Values,
                    //   m_Serie(i).Rects, ... 内部 ReDim Rects(...) 写 (*Rects) →
                    //   原走 (&(vb6_SafeArray1D**){...Rects}) 临时副本 →
                    //   me->m_Serie[i].Rects 仍为 NULL → 随后绘制循环
                    //   VB6_SA_AT(vb6_type_RectF, _vb6_with_N->Rects, j) 空指针崩溃
                    //   (0xC0000005 @ ucTreeMaps_Draw, edx=0).
                    // 括号配对后须紧跟 '.' 或 '->' 才算字段链; 且**必须跳过**下方的
                    // 简单字符扫描 — 该扫描不认括号, 会把本形态又判回非左值 (曾因此
                    // 使本 Fix 首次落地无效, 生成代码未变而困惑).
                    bool isSaAtField113f = false;
                    if (argVal.rfind("VB6_SA_AT(", 0) == 0) {
                        int depth113f = 1;
                        for (size_t ci113f = 10; ci113f < argVal.size(); ci113f++) {
                            char c113f = argVal[ci113f];
                            if (c113f == '(') depth113f++;
                            else if (c113f == ')') {
                                depth113f--;
                                if (depth113f == 0) {
                                    if (ci113f + 1 < argVal.size()
                                        && (argVal[ci113f + 1] == '.'
                                            || (argVal[ci113f + 1] == '-'
                                                && ci113f + 2 < argVal.size()
                                                && argVal[ci113f + 2] == '>'))) {
                                        isSaAtField113f = true;
                                    }
                                    break;
                                }
                            }
                        }
                    }
                    // UC 文件顶部把这两个宏定义成 vb6_UC_Scale*Of((void*)me), 不是左值, 不能取址.
                    if (argValLv092z == "vb6_UserControl_ScaleWidth"
                        || argValLv092z == "vb6_UserControl_ScaleHeight") {
                        isLvChain092z = false;
                    }
                    if (isSaAtField113f) isLvChain092z = true;
                    if (isLvChain092z && !isSaAtField113f) {
                        for (size_t ci092z = scanStart092z; ci092z < argValLv092z.size(); ci092z++) {
                            char c092z = argValLv092z[ci092z];
                            if (std::isalnum(static_cast<unsigned char>(c092z)) || c092z == '_' || c092z == '.') continue;
                            if (c092z == '-' && ci092z + 1 < argValLv092z.size() && argValLv092z[ci092z + 1] == '>') { ci092z++; continue; }
                            isLvChain092z = false;
                            break;
                        }
                    }
                    // ---------------------------------------------------------------
                    // Fix <c3-menu3d-title>: **ByRef Variant 形参 ← 字段链左值实参**
                    //   (Menu.select / With 的 .field / 结构体字段链).
                    // 下面的 lvalue 快捷路直接发 `&(左值)`, 隐含假设"形参的 C 类型
                    // == 实参的 C 类型"; 对 ByRef Variant (C 形参是 `vb6_VARIANT*`)
                    // 这条假设不成立 —— 被调方按 16 字节 VARIANT 解析一块 4 字节
                    // Long: `.vt` 读到的是**数值本身** (7, 而不是 VT_I4=3), 整型
                    // 载荷落在相邻内存上, 于是 `vb6_VariantToLong((*Num))` 恒返回 0。
                    // 实测: 3DMenu 的 `Private Sub TitoloTrasparente(Num)` (无 As
                    // 子句 ⇒ Variant 形参) 被 `TitoloTrasparente (Menu.select)` 调用
                    // 时 Num 恒为 0 ⇒ `ImgTitolo.Picture = ImgTit(0)` 永远贴第 0 张
                    // 标题图, 点击不换标题 (真 VB6 每点一次换一张)。
                    // 口径与上面 isSimpleIdent 分支的 Fix 092y 完全一致: 落一个只读
                    // 的 Variant 临时再传址; 实参**本身就是 Variant 字段**时不装
                    // (那种情况 &(字段) 正确, 见本文件 M22 default 档同一判据)。
                    // ---------------------------------------------------------------
                    bool lvArgIsVariantField092t = false;
                    if (i < node.positional.size()) {
                        // 账 #305 §B171: 同一枚「这是不是一枚可寻址的槽字段」—— 工程类那一族以前
                        //   够不着 (这一问只认 UDT 字段), 于是下面那条「非 Variant 左值 ⇒ 落临时再装箱」
                        //   会把整只槽再装一层 (vt 压成 8、回写丢)。三格问的是同一句话。
                        lvArgIsVariantField092t =
                            (inferUdtFieldVb6Type(node.positional[i].get()) == Vb6Type::Variant)
                            || cExprIsVariantSlotFieldRead(argVal);
                    }
                    if (isLvChain092z && !lvArgIsVariantField092t
                        && i < calleeParams.size()
                        && !calleeParams[i].isByVal && !calleeParams[i].isParamArray
                        && calleeParams[i].type == Vb6Type::Variant
                        && cParamClassPtrType(calleeParams[i]).empty()
                        && i < node.positional.size()
                        && !isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                        const std::string tmpLvVar092t =
                            "_vb6_argvar" + std::to_string(tempCounter_++);
                        c_.addPending("vb6_VARIANT " + tmpLvVar092t + " = "
                                      + boxToVariant(node.positional[i].get(), argVal) + ";");
                        argVal = "&" + tmpLvVar092t;
                    } else if (isLvChain092z) {
                        argVal = "&(" + argVal + ")";
                    } else {
                    // 字面量或复杂表达式: 使用C11复合字面量
                    // &(int32_t){10} 或 &(double){3.14}
                    std::string cType = "int32_t";
                    // Fix <vbeclipse> rev7: 命中 ByRef 工程类槽 = 本实参已按"类指针的地址"
                    // 交付完毕 (下面已落临时并 &temp), 后续所有装箱/复合字面量加工都必须跳过。
                    bool isClassSlot092r = false;
                    if (i < calleeParams.size()) {
                        cType = mapType(calleeParams[i].type);
                        // 与定义侧 makeParamCType 同口径: 标准控件类形参 (As TextBox) 的
                        // 符号表 type 被折成 Variant, mapType 给出 vb6_VARIANT; 实际 C
                        // 形参是 void**。控件数组元素 `TxtShow(Index)` / 裸控件实参必须
                        // 按声明名映射成 void*, 否则被被调方按 void** 解引用时读到的是
                        // VARIANT 的 vt 字段而非控件句柄 (API_Bible GetWord 悬停 AV)。
                        if (paramObjLike387 && cType == "vb6_VARIANT"
                            && !calleeParams[i].typeRefName.empty()) {
                            const std::string declaredCtlType =
                                cTypeForDeclaredTypeName(calleeParams[i].typeRefName);
                            if (declaredCtlType == "void*") cType = declaredCtlType;
                        }
                        // Fix 092e: ByRef 数组形参 (如 cToolsUtf8.Decode(ByRef
                        // Utf() As Byte)) 的 C 形参是 vb6_SafeArray1D** (Fix 078
                        // rev2), 复合字面量类型必须一致 — mapType(Byte|Array)
                        // 只给出 "uint8_t*" → (&(uint8_t*){Variant}) C2440
                        // "无法从 vb6_VARIANT 转换为 uint8_t *"
                        // (cHttpClient 418: ToolsUtf8.Decode(Inst.ResponseBody)).
                        bool isArrP092e = (static_cast<uint16_t>(calleeParams[i].type)
                                           & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                        if (isArrP092e && !calleeParams[i].isByVal
                            && !calleeParams[i].isParamArray) {
                            cType = "vb6_SafeArray1D**";
                        }
                        // Fix <vbeclipse> rev7: **ByRef 工程类形参 + 非左值实参** ——
                        // 092e 数组守卫的对称 counterpart, 判据同一个口径
                        // (cParamClassPtrType = "这个槽收不收类实例指针")。
                        //
                        // 为什么必须在这里再判一次: 上游 787 那个类槽分支只在
                        // **isSimpleIdent**(实参是裸标识符) 时才有机会命中; 实参一旦是
                        // 函数调用/属性读, 就落到本复合字面量路径, 而 mapType(Variant)
                        // 给出的 "vb6_VARIANT" 会把它装成
                        //   (&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString(...)})
                        // 送进本该收 vb6_cls_View** 的槽 → 被调方把 vb6_VARIANT* 当
                        // 类指针解引用 → 堆损坏 (实测 vbeclipse ucPerspective.CreateFolder
                        // → ucFolder.AddView: 触发 vb6_heapCorruptVEH, 崩点漂到
                        // vb6_List_Item+0x23A, av read target=0x3c4000)。
                        //
                        // 口径对称性就是本条的判据纪律: 一个"ByRef + 类槽"的形参,
                        // 无论实参是标识符还是表达式, 都不该走进 M22 装箱 switch。
                        const std::string clsSlotP092r =
                            (i < calleeParams.size() && !calleeParams[i].isByVal
                             && !calleeParams[i].isParamArray)
                                ? cParamClassPtrType(calleeParams[i]) : std::string();
                        if (!clsSlotP092r.empty()) {
                            // ByRef 类形参 = 传**类指针的地址**。实参是右值(函数调用等),
                            // 不能直接 & —— 必须先落一个临时再取址, 否则 &(右值) C2102。
                            // 落临时这一层与 Fix 161d 的 ByRef(As Any/UDT) 复杂右值同源。
                            const std::string tmpCls092r = classSlotTempName(clsSlotP092r, tempCounter_++);
                            // 账 #305 第二百零四刀: 把实参那棵 AST 交给交付侧 —— 槽是视图档时
                            // 它才答得出「右值是不是一枚自己交出引用的实例」(见 deliverToClassSlot)。
                            const ASTNode* actP092r = (i < node.positional.size())
                                ? node.positional[i].get() : nullptr;
                            c_.addPending(clsSlotP092r + " " + tmpCls092r + " = "
                                          + deliverToClassSlot(clsSlotP092r, argVal,
                                                               actP092r) + ";");
                            argVal = "&" + tmpCls092r;
                            // ⚠ argVal 就位后必须让**下面整段** (Fix 120 → M22/090d → 收尾
                            // `&(cType){argVal}`) 全部跳过, 否则它们会再包一层:
                            //   (&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=&vb6_argtmp_...})
                            // 或 (&(vb6_cls_View*){&vb6_argtmp_...}) —— 类指针的地址被当
                            // BSTR 塞进 Variant, 或者把"地址"再取址一次。实测第一版只改
                            // argVal 时就是 (&(vb6_VARIANT){...bstrVal=&vb6_argtmp_...})。
                            //
                            // 做法 = 把这一整段包进 if (!isClassSlot092r) —— 与数组槽 092e
                            // 的处理方式同构 (它靠 cType 改成 vb6_SafeArray1D** 让所有
                            // 分支自然落空; 这里类槽类型不含 "**" 后缀, 与任何既有
                            // cType 都不重合, 所以只能显式短路)。
                            isClassSlot092r = true;
                            cType = clsSlotP092r;   // 供下方 090d 的 void* 判定等留个一致的读数
                            // 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): 本站已经落好一枚只活到
                            // 这条语句的临时量 —— 实参自带移交的对价时就在那枚临时量上登记交回
                            // (借来的实参问句答 false ⇒ 一个字节都不发)。裸标识符那一支 (上面 092r)
                            // 按契约问句自己的规则压根答不出移交 (既不是 New 也不是调用), 不补。
                            if (i < node.positional.size() && node.positional[i]) {
                                // 账 #305 §B218 (甲) 形A (第一百四十四刀): 移交来的那一枚自带对价 ⇒ 只交回
                                // (第一百三十八刀那一形)；借来的一枚要先在这一格付钱，因为被调方现在当场退旧。
                                const bool ownedP144 = argHandsOverProjectRef(*node.positional[i], clsSlotP092r);
                                if (!ownedP144) registerClassArgRefCopyIn(clsSlotP092r, tmpCls092r);
                                registerClassArgRefHandback(clsSlotP092r, tmpCls092r);
                            }
                        }
                    }
                    // Fix 120: ByRef 具体数值形参 ← 裸 COM 结果 (void* 承载 COM VARIANT*)
                    // 不能把指针直接截断成数值 —— 取到的是指针低位, 于是颜色/数值全成噪声:
                    //   Charts 2020 ucChartArea.AddLineSeries(..., ByRef SerieColor As OLE_COLOR)
                    //   调用处 cPalette(j) 是 vb6_ComCall(...) → 生成
                    //   &(int32_t){vb6_ComCall(...)} → 面积图系列变成洋红/紫随机色.
                    // 先解出 Variant 的值再放进复合字面量 (Fix 029 只覆盖 ByVal 路径).
                    {
                        bool comRes120 = (argVal.compare(0, 12, "vb6_ComCall(") == 0)
                            || (argVal.compare(0, 20, "vb6_ComCallByDispid(") == 0)
                            || (argVal.compare(0, 15, "vb6_ComGetProp(") == 0)
                            || (argVal.compare(0, 21, "vb6_ComGetObjectProp(") == 0);
                        if (comRes120) {
                            std::string ex120 = "vb6_VariantFromComResult(" + argVal + ")";
                            if (cType == "int32_t")
                                argVal = "(int32_t)vb6_VariantToDouble(" + ex120 + ")";
                            else if (cType == "int16_t")
                                argVal = "(int16_t)vb6_VariantToDouble(" + ex120 + ")";
                            else if (cType == "double")
                                argVal = "vb6_VariantToDouble(" + ex120 + ")";
                            else if (cType == "float")
                                argVal = "(float)vb6_VariantToDouble(" + ex120 + ")";
                        }
                    }
                    // M22: VARIANT类型需要指定字段初始化 (.vt=VT_xxx, .field=value)
                    // Fix <vbeclipse> rev7: `!isClassSlot092r` 是显式护栏 —— 理论上命中类槽时
                    // cType 已被改成 vb6_cls_X*, 本 if 自然不成立; 但这里是"绝不能装箱"的
                    // 语义关口, 不该只依赖 cType 的取值巧合 (类槽类型与任何既有 cType 都不
                    // 重合, 可一旦将来新增某档 cType 恰好撞上, 就会静默回归成装 Variant)。
                    if (cType == "vb6_VARIANT" && !isClassSlot092r) {
                        // 推断实参的VB6类型来决定VARIANT字段
                        Vb6Type argVbType = inferExprType(*node.positional[i]);
                        switch (argVbType) {
                            case Vb6Type::String:
                                // Fix 027b: 外层加括号让预处理器把 {a,b} 内的逗号视为同一参数
                                // (避免宏调用时 #define RtlCopyMemory(D,s,l) memcpy(D,s,l) 把复合字面量
                                //  内部的逗号错算成宏实参分隔符 → C4002 参数过多)
                                // filterList 刀: 槽元素读 / 运行期判档读交回的已经是**按值**
                                // vb6_VARIANT，不能当 BSTR 装箱（一整只 Variant 塞进 .bstrVal）。
                                if (isVariantValueText(argVal))
                                    argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                else
                                    argVal = "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=" + argVal + "})";
                                break;
                            case Vb6Type::Long:
                            case Vb6Type::Integer:
                                // 账 #611: Null/Empty 常量的 C 表达已是整枚 vb6_VARIANT
                                // 值 (`vb6_VariantNull()`), inferExprType 却缺省答 Long
                                // ⇒ `(int32_t)(vb6_VARIANT)` cl C2440, 且把 Null 变 Long。
                                if (argVal == "vb6_VariantNull()" || argVal == "vb6_VariantEmpty()")
                                    argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                else
                                    argVal = "(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Double:
                            case Vb6Type::Single:
                                argVal = "(&(vb6_VARIANT){.vt=VT_R8, .dblVal=(double)(" + argVal + ")})";
                                break;
                            case Vb6Type::Boolean:
                                argVal = "(&(vb6_VARIANT){.vt=VT_BOOL, .boolVal=(int16_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Byte:
                                argVal = "(&(vb6_VARIANT){.vt=VT_UI1, .bVal=(uint8_t)(" + argVal + ")})";
                                break;
                            case Vb6Type::Date:
                                argVal = "(&(vb6_VARIANT){.vt=VT_DATE, .dblVal=(double)(" + argVal + ")})";
                                break;
                            case Vb6Type::Object: {
                                // 2026-11-07 (ucTreeView 五窗出图复验): VB6 的值语义 —— 对象表达式
                                // 交给 Variant 形参时取该对象的**默认属性**。StdPicture 的默认成员
                                // 是 Handle (OLE_HANDLE → Long), 所以这里必须交 vt=VT_I4:
                                // 夹具的 LoadPictureEx 按 VarType 分派, `Case vbLong` 的注释就是
                                // 'StdPicture.handle; vt=VT_DISPATCH(9) 落不进任何分支 ⇒ Agenda 的
                                // 66 枚头像一张都不进 ImageList (真 VB6 基准 avatar=9793, C3 读 0)。
                                // 也不能靠 VT_DISPATCH 走 GDI+ 流: IPicture 不是 IStream, 实测
                                // GdipLoadImageFromStream 收到 IPicture 指针直接打崩进程 (0xC0000409)。
                                if (lastExprIsComPicture_
                                    && node.positional[i]
                                    && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
                                    lastExprIsComPicture_ = false;  // consume the flag
                                    argVal = "(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(intptr_t)"
                                             "vb6_PictureHandleOf((void*)(" + argVal + "), (int32_t*)0)})";
                                    break;
                                }
                                // ucTreeView (2026-11-06): **对象档实参不许按 BSTR 装箱**。
                                // 实证 Form6.frm:113 `ucTreeViewPlus1.ImageListAddImage
                                // GetContactImgProfile(ArrContacts(i), lColor)`，被调方形参是
                                // `SrcImg As Variant`（ByRef ⇒ vb6_VARIANT*），而返回值是
                                // `As StdPicture`（语义层 Fix 040a 判 Object ⇒ C 侧 void*）。
                                // 改前发 (&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=<IPicture*>})，
                                // 被调方拿图片指针当 BSTR 解引用 ⇒ 0xC0000005。
                                // 口径与上面 default 里「工程类实例必须经 FromInstance 包装」一字相同：
                                // 晚绑定/内建对象（void* = IDispatch*）就是真 IDispatch；
                                // 工程类实例的裸结构体指针必须先包成真 IDispatch，否则
                                // vb6_VariantClear 会把首字段当 vtable 解引用（堆损坏）。
                                // 这里**只借值、不取引用**：VB6 把非左值实参交给临时 Variant，
                                // 临时量的引用由调用点自己的语句管；被调方要留就 VariantCopy/Set 自己加。
                                // 因此不登记 boxTempsToClear_ —— 那条道的 authority 钉死"两站"
                                // (knife 121 + 第一百七十二刀站E)，第三站会红 check_box_temp_reclaim。
                                // 晚绑定调用的结果静态类型是 **Variant**, 不是对象 ——
                                // `coll(idx)` 的声明类型只能告诉你「这个成员是个对象」
                                // (Collection), 交回来的却是堆上 VARIANT* (BSTR/数值/对象都
                                // 有可能)。按 Object 装成 {vt=VT_DISPATCH, pdispVal=<VARIANT*>}
                                // 等于把 VARIANT 结构体地址当 IDispatch: Charts 2020 ucTreeMaps 的
                                // `DrawText(..., Labels(j), ...)` 里 StrPtr(text) 读到 vt/保留字段
                                // ⇒ 每个色块的项名一个都不出 (该控件自己的诊断一直只是在等值)。
                                // 与 boxToVariant / Fix 113l 同一条口径: 所有权交给
                                // vb6_VariantFromComResult, 整枚 Variant 值原样递下去。
                                {
                                    size_t csO = 0;
                                    while (csO < argVal.size()
                                           && (argVal[csO] == '(' || argVal[csO] == ' '
                                               || argVal[csO] == '\t' || argVal[csO] == '\n'
                                               || argVal[csO] == '\r')) csO++;
                                    const size_t restO = argVal.size() - csO;
                                    if ((restO >= 12 && argVal.compare(csO, 12, "vb6_ComCall(") == 0)
                                        || (restO >= 20 && argVal.compare(csO, 20, "vb6_ComCallByDispid(") == 0)
                                        || (restO >= 15 && argVal.compare(csO, 15, "vb6_ComGetProp(") == 0)) {
                                        argVal = "&((vb6_VARIANT[]){vb6_VariantFromComResult("
                                               + argVal + ")})[0]";
                                        break;
                                    }
                                }
                                const std::string argClsObj =
                                    inferClassTypeOfExpr(*node.positional[i]);
                                const std::string boxedObj = argClsObj.empty()
                                    ? ("(IDispatch*)(" + argVal + ")")
                                    : ("(IDispatch*)vb6_ComObject_FromInstance(vb6_FindCoClassDesc(\""
                                       + argClsObj + "\"), (void*)(" + argVal + "))");
                                argVal = "(&(vb6_VARIANT){.vt=VT_DISPATCH, .pdispVal=" + boxedObj + "})";
                                break;
                            }
                            default:
                                // Fix 054: Variant 或未知类型
                                // 1. 实参是 UDT 的 Variant 字段 (With 成员如 .SourceFile,
                                //    .FileName 等 As Variant) → 值已是 vb6_VARIANT,
                                //    ByRef Variant 形参直接取地址 &(...), 不要包装成
                                //    {.vt=VT_BSTR, .bstrVal=...} (Variant→BSTR C2440).
                                // 2. C 表达式已是 Variant (vb6_VariantArrayGet 等),
                                //    提取 BSTR 值到 .bstrVal (避免 VARIANT→BSTR C2440)
                                // 3. 其他未知类型保持原样 (UDT 等单独处理)
                                //
                                // 账 #611 第346刀: **Variant 数组的裸元素**作 ByRef Variant 实参。
                                // `m_ViewArr(i)` (`Private m_ViewArr() As Variant`) 发出来就是
                                // `VB6_SA_AT(vb6_VARIANT, me->m_ViewArr, i)`, 而那一格**自己就是**
                                // 可寻址的 vb6_VARIANT 左值 —— 问句归账 #305 §B164 收口的那一枚主人
                                // (元素档逐字等于形参档才答是)。
                                // 原先进下面 isVariantSlot 那一臂被压成
                                //   (&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString(元素)})
                                // ⇒ vt 身份当场丢掉: 嵌套数组交 ""、Boolean 交 "True"、日期/数值
                                // 全变字面串。实测 JSonFast #7 (按钮 7):
                                //   WriteArrayValue 里 `WriteVariantValue m_ViewArr(0&)` 递归,
                                //   roles/owner 两个 String() 交 ""、active 交 "True"。
                                // 取址直传后被调方拿到的是**元素本身**, vt 原样、ByRef 写回也落在元素上。
                                const std::string addrElem611 =
                                    byRefElementAddressExpr(argVal, "vb6_VARIANT");
                                if (!addrElem611.empty()) {
                                    argVal = addrElem611;
                                } else if ((i < node.positional.size()
                                     && inferUdtFieldVb6Type(node.positional[i].get()) == Vb6Type::Variant)
                                    || cExprIsVariantSlotFieldRead(argVal)) {
                                    // 账 #305 §B171 (第六十二刀): 工程类里那枚 Variant 字段读走的是
                                    //   同一条 UDT 那一格 —— 值本来就是可寻址的 vb6_VARIANT, 直传地址。
                                    //   实测在此之前它落进下面那条「按文本认槽」那一问: 认不出 ⇒ 兜底把
                                    //   整只槽塞进 .bstrVal (cl C2440); 光把尾注教进 cExprIsVariant 又只
                                    //   剩下 vb6_VariantToString 那一档 —— 串值对 ([8|withform])、数值槽
                                    //   静默压成串 ([8|7], VB6 交 [3|7])、回写整个丢 (Mutate 之后再读还是
                                    //   旧值)。地址那一档三样都保住, 且与 Variant 变量作实参同形 (&w)。
                                    argVal = "&(" + argVal + ")";
                                } else if (isVariantSlot(argVal, nullptr)) {  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                                    // 账 #611 第346刀: **槽元素读右值** (`vb6_VariantArrayGet` /
                                    // `vb6_VariantArrayGetND`, 见 isVariantSlotElemRead 那张收口表)
                                    // 交出来的就是整枚 vb6_VARIANT **值**, 不是 BSTR —— 压成
                                    // `.vt=VT_BSTR, .bstrVal=vb6_VariantToString(...)` 把 vt 身份
                                    // 当场丢掉, 于是元素是嵌套数组 ⇒ ""、Boolean ⇒ "True"、
                                    // 日期/数值 ⇒ 字面串; 被调方按 BSTR 走, 后续 VarType 分派全错。
                                    // VB6 交的是「一枚装着原值的临时 Variant」—— 数组复合字面量取
                                    // 首元素地址正是这一形 (与上面 Null/Empty 那条同姿势), 用的是
                                    // 按值返回的那一枚 C 表达, 不必知道槽里的数组是 Variant 档还是
                                    // 强类型档 (强类型档拿不到 vb6_VARIANT* 的真地址, ElemPtr 那一族
                                    // 对非 vb6_sa_variant 的槽一律交 NULL)。
                                    // 实测 JSonFast #7: WriteTypedArrayFallback 里
                                    //   `WriteVariantValue vArr(i)` 递归, roles/owner 交 ""、
                                    //   active 交 "True" (参考 exe 交 ["admin","auditor"] 与 true)。
                                    // EBuilder ExpEvaluate: `Push Op2 - Op1` emits the variant
                                    // value as `(vb6_VarSubV(Op2, Op1))` — isVariantValueText
                                    // does not see the leading '('. Route it through the
                                    // vb6_CVar value wrapper so the original value arm below
                                    // takes the compound-literal path (identity for VARIANT).
                                    if (!isVariantValueText(argVal) && node.positional[i]
                                        && node.positional[i]->kind == ASTNodeKind::BinaryExpr) {
                                        argVal = "vb6_CVar(" + argVal + ")";
                                    }
                                    if (isVariantValueText(argVal)) {
                                        argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                    } else {
                                        argVal = "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=vb6_VariantToString(" + argVal + ")})";
                                    }
                                } else if (argVal.compare(0, 12, "vb6_ComCall(") == 0
                                           || argVal.compare(0, 20, "vb6_ComCallByDispid(") == 0
                                           || argVal.compare(0, 15, "vb6_ComGetProp(") == 0
                                           || argVal.compare(0, 21, "vb6_ComGetObjectProp(") == 0) {
                                    // Fix 113l: **裸 COM 结果** (void*, 承载 COM
                                    // VARIANT*) 填入 VT_BSTR 槽时必须先
                                    // vb6_VariantFromComResult 再 vb6_VariantToString;
                                    // 原样把 void* 塞进 .bstrVal 会让 GDI+ 把垃圾当
                                    // 字符串 → 渲染成一排"豆腐块"空框.
                                    //   Charts 2020 ucTreeMaps 项名标签:
                                    //     DrawText(..., Labels.Item(j), ...) (text As Variant)
                                    //   → 原生成 (&(vb6_VARIANT){.vt=VT_BSTR,
                                    //       .bstrVal=vb6_ComCall(...Labels..., L"Item", ...)}).
                                    argVal = "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal="
                                           + std::string("vb6_VariantToString(vb6_VariantFromComResult(")
                                           + argVal + "))})";
                                } else {
                                    // filterList 刀: 同上 —— 已是 vb6_VARIANT 值的表达式不能当 BSTR 装。
                                    if (isVariantValueText(argVal))
                                        argVal = "&((vb6_VARIANT[]){" + argVal + "})[0]";
                                    else
                                        // EBuilder ExpEvaluate: `Push Op2 ^ Op1` — static VB type
                                        // is Variant (inferExprType Pow w/ Variant operand) but the
                                        // emitted C is `vb6_Pow(double,double)`. Old arm wrapped it
                                        // as VT_BSTR/.bstrVal=double → C2440. Box by the actual C
                                        // value type via the _Generic constructor.
                                        argVal = "&((vb6_VARIANT[]){vb6_VariantFromValue(" + argVal + ")})[0]";
                                }
                                break;
                        }
                    } else {
                        // Fix 090d: ByRef 具体类型形参 + 实参是 vb6_VARIANT 值 —
                        // 复合字面量初始化 (&(double){vb6_VARIANT}) 触发 C2440
                        // (vb6_VARIANT→double/BSTR/... 初始化失败). 按 cType 先提取.
                        // 例: cHttpServerCookies Encode: FormatHttpDate(CK.Expires)
                        //     (形参 ByRef Date, Expires As Variant 属性 →
                        //     vb6_cHttpServerCookieAttr_prop_get_Expires 返回 vb6_VARIANT);
                        //     cHttpServerResponse File: ComputeETag(fileInfo.DateLastModified,
                        //     ...) (COM 属性 → vb6_VariantFromComResult(...) vb6_VARIANT).
                        // P2 (A9): 下面的提取全部以「argVal 是整只槽」为前提
                        // (vb6_VariantToDouble/String/Long/SafeArray1D 都收 vb6_VARIANT)。
                        // 数组本体不是槽, 由 isVariantSlot 的 !isArr 那一半排除。
                        bool argIsVariant090d = isVariantSlot(argVal, node.positional[i].get());
                        // Fix <vbeclipse> rev7: 类槽已交付 (&temp) —— 整段 Variant 提取
                        // 跳过。cType 此时是 vb6_cls_X* / vb6_ivref_X*, 上面的 case 都不
                        // 匹配, 但留显式护栏: 将来若给类指针加 case 也不会静默吃掉它。
                        if (argIsVariant090d && !isClassSlot092r) {
                            if (cType == "double" || cType == "float") {
                                argVal = "vb6_VariantToDouble(" + argVal + ")";
                            } else if (cType == "BSTR") {
                                argVal = "vb6_VariantToString(" + argVal + ")";
                            } else if (cType == "int32_t" || cType == "int16_t"
                                       || cType == "uint8_t" || cType == "int64_t"
                                       || cType == "LONG") {
                                argVal = "vb6_VariantToLong(" + argVal + ")";
                            } else if (cType == "vb6_SafeArray1D*"
                                       || cType == "vb6_SafeArray1D**") {
                                argVal = "vb6_VariantToSafeArray1D(" + argVal + ")";
                            } else if (cType == "void*") {
                                // 账 §11.294: 同上 —— 对象实参 expr 本身是对象指针时不包。
                                // 实测 filterList：`getMainListItemFor(lvFilter.ListItems(i))`
                                //   ⇒ vb6_VariantToObjectVal(vb6_ComCallObject(...)) C2440 ×2。
                                if (!isObjectReturningCallText293(argVal)) {
                                    argVal = "vb6_VariantToObjectVal(" + argVal + ")";
                                }
                            }
                        }
                        // Fix 027b: 同样加外层括号防止预处理器把复合字面量 `{a, b}` 内的逗号算成宏实参分隔符.
                        // Fix <vbeclipse> rev7: 类槽已交付 (&temp, 见上) —— 绝不能再包一层
                        // (&(vb6_cls_View*){&temp}) : 那是"把地址的地址"当类指针传。
                        if (!isClassSlot092r) {
                            // 账 #305 §B164 (第二百五十三刀): 先问那位主人 —— 答得出就**直递那一格的地址**
                            //   (写回落进数组元素本身, 被调方退旧退的也是它自己那一枚), 答不出才落副本。
                            //   原样落副本 = 递出去的是元素当前值的拷贝, 被调方 `BSTR_Assign(&(*p),…)`
                            //   退掉的是元素自己那枚串 (实测靶工程 BSTR 档 48 处, 判据见 cgen_util_type.cpp)。
                            {
                                /* 账 #305 §11.148 (第一百六十六刀): 属性读当 ByRef 实参 ——
                                 * **早绑定这一族**也走读-改-写。改前这里发的是
                                 * `(&(int32_t){vb6_X_prop_get_Tag(b)})`：拷进去了没有拷回来，
                                 * 被调方的写回落在复合字面量上就没了 (实测 b.Inc b.Tag ⇒ 40)。
                                 * 问句与晚绑定那一族同一处 (comPropReadWriteArg)，登记也进
                                 * 同一张账，两行由 visit(CallStmt) 那条尾巴发。
                                 * 账 #305 §11.152 (第一百七十刀): 型不一致那一格也接了 ——
                                 * wantCType 传形参 C 型，陌生自己在内部按「形参型临时量 +
                                 * 两向换算」发 (真 VB6 对这一格就是拷临时量再换算)，
                                 * 所以这里不再自己比 mapType。 */
                                bool propRW148 = false;
                                if (i < node.positional.size() && node.positional[i]
                                    && !isClassSlot092r) {
                                    Vb6Type pvt148 = Vb6Type::Unknown;
                                    std::string pvar148;
                                    if (comPropReadWriteArg(*node.positional[i], argVal,
                                                            pvt148, pvar148, cType,
                                                            i < calleeParams.size()
                                                                ? calleeParams[i].type
                                                                : Vb6Type::Unknown)) {
                                        argVal = "&" + pvar148;
                                        propRW148 = true;
                                    }
                                }
                                if (!propRW148) {
                                    const std::string addr253 = byRefElementAddressExpr(argVal, cType);
                                    if (addr253.empty()) {
                                        // Fix (5.1 综合测试 vkFrame 渐变全白/饱和): Declare 的 ByRef 数值标量实参
                                        // （典型 `MoveToEx hdc, x, y, 0&`，声明是 ByRef Long，但 GDI 按
                                        // POINT*(8 字节) 写 lpPoint）—— 原先发 `&(int32_t){0L}` 只有 4 字节，
                                        // API 回写 8/16 字节会踩掉编译器紧邻摆放的其它局部量（实测踩掉
                                        // FillGradientW 的 lSigne/斜率，渐变退化成纯色或 4px 内饱和成白）。
                                        // VB6 的 ByRef 临时量是带余量的实栈存储，这里同样落一枚 16 字节、
                                        // 8 字节对齐的实临时，先按形参类型写入初值再取址，语义不变且不再越界。
                                        bool padByRefDeclare = false;
                                        if (calleeIsDeclare && !isClassSlot092r) {
                                            padByRefDeclare = (cType == "int32_t" || cType == "int16_t"
                                                || cType == "int8_t" || cType == "uint32_t"
                                                || cType == "uint16_t" || cType == "uint8_t"
                                                || cType == "int64_t" || cType == "uint64_t"
                                                || cType == "float" || cType == "double"
                                                || cType == "bool");
                                        }
                                        if (padByRefDeclare) {
                                            std::string padTmp = "_vb6_argpad" + std::to_string(tempCounter_++);
                                            c_.addPending("union { int64_t _i[2]; double _d[2]; unsigned char _b[16]; } "
                                                          + padTmp + " = {0};");
                                            c_.addPending("*(" + cType + "*)" + padTmp + "._b = (" + cType
                                                          + ")(" + argVal + ");");
                                            argVal = "((" + cType + "*)" + padTmp + "._b)";
                                        } else {
                                            argVal = "(&(" + cType + "){" + argVal + "})";
                                        }
                                    } else {
                                        argVal = addr253;
                                    }
                                }
                            }
                        }
                    }
                    }
                }
                } // end Fix 072b else (As Any ByVal override)
                    } // end Fix 064 else
            }
        } // Fix 024 P2: ByVal Variant 参数 — 调用点用 vb6_VariantFromValue 包装实参.

        // Fix <vbeclipse> 2026-10-12: 类实例实参 → 新式接口 (ivref) 形参 — 传**薄接口
        // 视图**。cType 在上方作用域已销毁, 这里按形参类型重算。
        std::string cTypeIvfix = (i < calleeParams.size())
            ? ivrefCType(calleeParams[i].typeRefName) : std::string();
        // 视图** (&expr->__iv_I), 不是类基址。Fix 215 的 `ObjPtr(This)`/`PtrToObj`
        // 裸指针往返假设存取双方都是薄指针 (B04: 薄指针 = &obj->__iv_<I>); 调用点把
        // 类基址原样传给 ivref 形参, 回调里 `This->vt` 读到的就是类结构首字段
        // __refcount (ComCtlsDemo ComCtlsSubclassProc 实测: av read 0xC 崩在
        // Release, StatusBar UC 创建期 100% 复现)。
        if (cTypeIvfix.rfind("vb6_ivref_", 0) == 0 && i < node.positional.size()
            && node.positional[i]
            && ifaceViewOfExpr(*node.positional[i]).empty()
            // 账 #305 第一百九十六刀: ByRef ivref 形参 (C 型 `vb6_ivref_I**`) 的实参
            // 已由腿⑤/类槽站落成 `&vb6_argtmp_vb6_ivref_I_N` —— 临时名由形参 C 型派生,
            // 见到它即「地址已按形参类型交付」; 再剥一层 `->__iv_I` 是对薄指针取成员
            // (VbEclipse ucPerspective.SetScheme 实测 C2039 + C2198)。
            && argVal.rfind("&vb6_argtmp_", 0) != 0) {
            // §56.69: 窗体模块里 `Me` 作接口实参 —— 窗体不是类实例, 默认发码是窗口句柄
            // (`vb6_hwnd_<Form>`); 对窗体 Implements 的接口必须换成静态薄接口单例。
            // 实证 PhotoDemon Startup_Splash.frm:267 `VBHacks.StartSubclassing Me.hWnd, Me`:
            // 旧码把 HWND 塞进 `As ISubclass`, 回调里 `uIdSubclass->vt` 读的就是 hWnd
            // (冒烟 av read target=0x10236)。单例由 emitFormIfaceImplTables 发在同一 TU。
            if (isFormModule_ && !formImplIfaces_.empty()
                && node.positional[i]->kind == ASTNodeKind::MeExpr
                && cTypeIvfix.find("**") == std::string::npos) {
                const std::string ivMeName = ivrefNameOfCType(cTypeIvfix);
                if (!ivMeName.empty()
                    && std::find(formImplIfaces_.begin(), formImplIfaces_.end(),
                                 Symbol::toLower(ivMeName)) != formImplIfaces_.end()) {
                    argVal = "&vb6_ivref_" + cIdent(ivMeName) + "_for_" + cIdent(moduleName_);
                }
            }
            // 账 #305 §B221 (形③): 实参本身已经是视图 (`Take MakeDirect()`) ⇒ 值就是那枚
            // 薄指针，再取一次 `->__iv_<I>` 是剥第二层皮 (实测 C2039 + C2198)，所以这一问
            // 由 ifaceViewOfExpr 在闸上答一次，站点不另写判据。
            std::string argCls = inferClassTypeOfExpr(*node.positional[i]);
            if (!argCls.empty()) {
                const IfaceView* ivFix = ivLookupIface(ivrefNameOfCType(cTypeIvfix));
                if (ivFix) {
                    std::string ivField = "__iv_" + cIdent(ivFix->name);
                    argVal = "(vb6_ivref_" + cIdent(ivFix->name) + "*)&((" + argVal
                           + ")->" + ivField + ")";
                }
            }
        }

        // KafraDesk 运行期验收: 窗体 `Me` 传给 legacy/typelib COM 接口形参
        // (`mySubClass.Subclass Me.hWnd, Me`, 形参 `Owner As WinSubHook.iSubclass`,
        // C 侧 `vb6_ComIface_iSubclass**`)。旧发码把 `&vb6_hwnd_frmPopup` (HWND 的
        // 地址) 直接顶成接口指针 ⇒ cSubclass 里 `ObjPtr(Owner)` 解引用 HWND 崩 AV。
        // 改成交 `emitFormLegacyComIfaceImplTables` 发在同 TU 的静态薄接口对象指针
        // 变量的地址 (ByVal 则传其值), 槽 7/8 的 stdcall thunk 接住壳代码回调。
        if (isFormModule_ && !formImplIfaces_.empty()
            && i < calleeParams.size()
            && node.positional[i] && node.positional[i]->kind == ASTNodeKind::MeExpr
            && cTypeIvfix.empty() && !calleeParams[i].typeRefName.empty()
            && !ivLookupIface(calleeParams[i].typeRefName)) {
            const std::string ifaceRaw = calleeParams[i].typeRefName;
            const std::string ifaceLow = Symbol::toLower(ifaceRaw);
            const size_t lastDot = ifaceRaw.rfind('.');
            const std::string ifaceShort =
                (lastDot == std::string::npos) ? ifaceRaw : ifaceRaw.substr(lastDot + 1);
            const std::string ifaceShortLow = Symbol::toLower(ifaceShort);
            const bool formImpl =
                std::find(formImplIfaces_.begin(), formImplIfaces_.end(), ifaceLow)
                    != formImplIfaces_.end()
                || std::find(formImplIfaces_.begin(), formImplIfaces_.end(), ifaceShortLow)
                    != formImplIfaces_.end();
            const bool isComIface = !cParamTypedComIfaceCType(calleeParams[i]).empty();
            if (formImpl && isComIface) {
                const std::string ifVar = "vb6_comiface_" + cIdent(moduleName_) + "_"
                                        + cIdent(ifaceShort);
                argVal = calleeParams[i].isByVal ? ifVar : ("&" + ifVar);
            }
        }

        // b855: 类/用户控件模块 `Me` 传给 legacy COM 接口形参 (cSubclass.Subclass 等)。
        // 这些调用最终由壳代码按真 COM 对象布局
        // (`[obj]==vtbl`, 槽 7/8 = 0x1c/0x20) 回调, 不能交裸 `vb6_cls_*`
        // 也不能交栈上的 `vb6_iface_*` 值结构体。类结构体里每接口有一枚
        // `__legacy_com_<I>`, 这里只把 Me 换成它的持久适配视图指针。
        if (isClassModule_ && i < calleeParams.size()
            && node.positional[i] && node.positional[i]->kind == ASTNodeKind::MeExpr
            && cTypeIvfix.empty() && !calleeParams[i].typeRefName.empty()
            && !ivLookupIface(calleeParams[i].typeRefName)) {
            const std::string comCT = cParamTypedComIfaceCType(calleeParams[i]);
            if (!comCT.empty()) {
                const std::string ifaceRaw = calleeParams[i].typeRefName;
                std::string ifaceShort = ifaceRaw;
                const size_t dotPos = ifaceRaw.rfind('.');
                if (dotPos != std::string::npos) ifaceShort = ifaceRaw.substr(dotPos + 1);
                bool moduleImpl = false;
                if (currentModule_) {
                    for (auto& impl : currentModule_->implements) {
                        if (!impl) continue;
                        const std::string& iname = impl->interfaceName;
                        const size_t d = iname.rfind('.');
                        const std::string ishort = (d == std::string::npos) ? iname : iname.substr(d + 1);
                        if (Symbol::toLower(iname) == Symbol::toLower(ifaceRaw)
                            || Symbol::toLower(ishort) == Symbol::toLower(ifaceShort)) {
                            moduleImpl = true;
                            break;
                        }
                    }
                }
                const bool hasSlots = !legacyIfaceSlots(ifaceRaw).empty()
                    || !legacyIfaceSlots(ifaceShort).empty();
                if (moduleImpl && hasSlots) {
                    const std::string ifaceId = cIdent(ifaceShort);
                    const std::string helper = "vb6_legacy_com_iface_" + cIdent(moduleName_) + "_" + ifaceId;
                    const std::string asIface = "(vb6_ComIface_" + ifaceId + "*)";
                    if (calleeParams[i].isByVal) {
                        argVal = asIface + helper + "(me)";
                    } else {
                        argVal = "&(vb6_ComIface_" + ifaceId + "*){ " + asIface + helper + "(me) }";
                    }
                }
            }
        }




