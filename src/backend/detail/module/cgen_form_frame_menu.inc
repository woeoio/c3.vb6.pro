// cgen_form_frame_menu.inc - emitFormFramework 函数体片段：Frame 子控件 / 控件子类化安装 / Win32 菜单构建
// 由 src/backend/module/cgen_form.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1773~1937 行，逐行未改。

    // Task #41: 控件数组成员的句柄形态 — 声明侧 (emitControlHandleDecls) 对
    // knownControlArrays_ 命中者只发 static vb6_CtrlArr vb6_arr_<名>, 不发
    // vb6_hwnd_<名>。此前创建/引用一律直写 vb6_hwnd_<名> → C2065
    // (SSTabEx frmTest: SSTabEx1 页容器 Picture2 是数组 → 4 处 C2065)。
    // 创建改 vb6_CtrlArr_SetAt, 引用改 vb6_CtrlArr_GetAt (与
    // cgen_form_create_controls.inc 的 UserControl 数组形态一致)。
    // 定义在函数体层级: P14.4.2 容器子控件与 P18-F 子类化两块共用。
    auto childHwndRead = [&](const FrmControl& c) -> std::string {
        std::string cLower = Symbol::toLower(c.controlName);
        if (knownControlArrays_.count(cLower)) {
            return "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(c.controlName) + ", "
                 + std::to_string(c.index >= 0 ? c.index : 0) + ")";
        }
        // 账 #305 第四百六刀: ImageList 类控件的槽是实例指针 vb6_com_<name>, 不是 HWND。
        // 声明侧 emitControlHandleDecls (cgen_form.cpp:172) 与创建侧 emitUserControlChild
        // (本文件 :112) 都按 `controlType == ImageList → vb6_com_` 走; 但 childHwndRead 此前
        // 一律回 vb6_hwnd_<name>。于是**嵌套在容器(如 SSTab)里**的工程内 ImageList 型 UserControl
        // (McListBox Hybrid 的 McImageList1: Begin ListBox.McImageList, 建到 vb6_com_McImageList1)
        // 的 HostObj_Register(:374)/父窗口递归(:387)/设计期属性(Style/State/Font)全部指向
        // 从未声明的 vb6_hwnd_McImageList1 → C2065。此处与声明/创建同一判据; 顶层与原生 ImageList
        // 亦从不拥有 vb6_hwnd_ 声明, 故此改不会让任何现通过项退回去。
        if (c.controlType == FrmControlType::ImageList) {
            return "vb6_com_" + cIdent(c.controlName);
        }
        return "vb6_hwnd_" + cIdent(c.controlName);
    };

    // Fix <vbeclipse> 2026-10-12 (账 #257 第十八层): 容器(CoolBar 等工程内 UserControl)内嵌套的
    // UserControl —— 此前 emitChildControls 仅认 controlTypeToWin32Class()!=NULL 的原生控件,
    // .ctl 类 childClass==NULL 在下面 `if (!childClass) continue` 被跳过 ⇒ 从不创建 ⇒
    // vb6_hwnd_<X> 恒 NULL ⇒ Form_Load 里 `<X>.<属性>` 解引用 NULL 崩 (av read target=0x64)。
    // 这里补齐与顶层 vb6_UC_HostCreate 完全一致的发射路径, 父窗口换成容器 hwnd。
    auto emitUserControlChild = [&](const FrmControl& uc, const std::string& parentHwnd) -> void {
        std::string ctlClass = knownUserControlCtrlVars_[Symbol::toLower(uc.controlName)];
        c_.emitLine("{ extern void vb6_" + cIdent(ctlClass) + "_RegisterHost(void);"
                  + " vb6_" + cIdent(ctlClass) + "_RegisterHost(); }");
        int ucL = 0, ucT = 0, ucW = 1000, ucH = 300;
        auto ucP = c3FindProp(uc.properties, "Left");
        if (ucP != uc.properties.end()) ucL = (int)ucP->second.intValue;
        ucP = c3FindProp(uc.properties, "Top");
        if (ucP != uc.properties.end()) ucT = (int)ucP->second.intValue;
        ucP = c3FindProp(uc.properties, "Width");
        if (ucP != uc.properties.end()) ucW = (int)ucP->second.intValue;
        ucP = c3FindProp(uc.properties, "Height");
        if (ucP != uc.properties.end()) ucH = (int)ucP->second.intValue;

        std::string ctlLower = Symbol::toLower(uc.controlName);
        auto emitUcFrmFontObj = [&](const FrmPropertyBlock& blk, const std::string& varName) {
            std::string nm = "MS Sans Serif";
            double sz = 8.25;
            long weight = 400, charset = 0;
            long bBold = 0, bItalic = 0, bUnder = 0, bStrike = 0;
            auto it = blk.properties.find("Name");
            if (it != blk.properties.end()) {
                nm = it->second.rawText;
                if (nm.size() >= 2 && nm.front() == '"' && nm.back() == '"')
                    nm = nm.substr(1, nm.size() - 2);
            }
            it = blk.properties.find("Size");
            if (it != blk.properties.end())
                sz = (it->second.type == FrmValueType::Float) ? it->second.floatValue
                                                              : (double)it->second.intValue;
            it = blk.properties.find("Weight");
            if (it != blk.properties.end()) weight = (long)it->second.intValue;
            it = blk.properties.find("Charset");
            if (it != blk.properties.end()) charset = (long)it->second.intValue;
            it = blk.properties.find("Bold");
            if (it != blk.properties.end()) bBold = (long)it->second.intValue;
            it = blk.properties.find("Italic");
            if (it != blk.properties.end()) bItalic = (long)it->second.intValue;
            it = blk.properties.find("Underline");
            if (it != blk.properties.end()) bUnder = (long)it->second.intValue;
            it = blk.properties.find("Strikethrough");
            if (it != blk.properties.end()) bStrike = (long)it->second.intValue;
            if (weight >= 700) bBold = -1;
            c_.emitLine("{ vb6_ComIface_Font* " + varName
                      + " = (vb6_ComIface_Font*)vb6_UC_NewFont();");
            c_.emitLine("  if (" + varName + ") {");
            c_.emitLine("    " + varName + "->Name = vb6_BSTR_FromStr(L\"" + escapeWideCString(nm) + "\");");
            c_.emitLine("    " + varName + "->Size = " + floatSingleLiteral(sz, 4) + ";");
            c_.emitLine("    " + varName + "->Weight = " + std::to_string(weight) + ";");
            c_.emitLine("    " + varName + "->Charset = " + std::to_string(charset) + ";");
            c_.emitLine("    " + varName + "->Bold = " + std::to_string(bBold) + ";");
            c_.emitLine("    " + varName + "->Italic = " + std::to_string(bItalic) + ";");
            c_.emitLine("    " + varName + "->Underline = " + std::to_string(bUnder) + ";");
            c_.emitLine("    " + varName + "->Strikethrough = " + std::to_string(bStrike) + ";");
        };
        for (const auto& blk : uc.propertyBlocks) {
            if (_stricmp(blk.blockName.c_str(), "Font") != 0) continue;
            emitUcFrmFontObj(blk, "_vb6_f119");
            c_.emitLine("    vb6_UC_SetPendingFont(_vb6_f119);");
            c_.emitLine("  } }");
        }
        bool ucIsArr = knownControlArrays_.count(ctlLower) != 0;
        bool ucSkipInitProps = false;
        // 账 #305 第二百五十八刀: 与顶层那条创建路同一问 (invisible_at_runtime.hpp)。
        const FrmFile* spUc258 = findUserControlSpec(ctlClass);
        const bool ucWindowless258 = ucInvisibleAtRuntime(spUc258);
        if (spUc258)
            ucSkipInitProps = Symbol::toLower(spUc258->codeSection)
                                  .find("sub usercontrol_readproperties") != std::string::npos;
        std::string hwndExpr;
        if (ucIsArr) {
            int idx = uc.index >= 0 ? uc.index : 0;
            if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(1);");
            if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(1);");
            c_.emitLine("{ void* vb6_uc_h = vb6_UC_HostCreate(\"" + ctlClass + "\", "
                + std::to_string(ucL) + ", " + std::to_string(ucT) + ", "
                + std::to_string(ucW) + ", " + std::to_string(ucH)
                + ", " + parentHwnd + ", hInstance, \"" + cIdent(uc.controlName) + "_" + std::to_string(idx)
                + "\", " + std::to_string(idx) + ");");
            c_.emitLine("  vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(uc.controlName) + ", "
                       + std::to_string(idx) + ", vb6_uc_h); }");
            if (ucIsControlContainer(spUc258))
                c_.emitLine("vb6_UC_SetControlContainer(vb6_CtrlArr_GetAt(&vb6_arr_"
                          + cIdent(uc.controlName) + ", " + std::to_string(idx) + "));");
            if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(0);");
            if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(0);");
            hwndExpr = "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(uc.controlName) + ", "
                     + std::to_string(idx) + ")";
        } else {
            std::string slot220 = (uc.controlType == FrmControlType::ImageList
                                   ? "vb6_com_" : "vb6_hwnd_")
                                + cIdent(uc.controlName);
            if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(1);");
            if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(1);");
            c_.emitLine(slot220 + " = vb6_UC_HostCreate(\""
                + ctlClass + "\", " + std::to_string(ucL) + ", " + std::to_string(ucT) + ", "
                + std::to_string(ucW) + ", " + std::to_string(ucH)
                + ", " + parentHwnd + ", hInstance, \"" + uc.controlName + "\", -1);");
            if (ucWindowless258) c_.emitLine("vb6_UC_SetWindowless(0);");
            if (ucSkipInitProps) c_.emitLine("vb6_UC_SetSkipInitProps(0);");
            if (ucIsControlContainer(spUc258))
                c_.emitLine("vb6_UC_SetControlContainer(" + slot220 + ");");
            hwndExpr = slot220;
        }
        {
            static const char* kSkip[] = {"Left", "Top", "Width", "Height", "Index",
                "TabIndex", "TabStop", "Visible", "Enabled", "Name", "_ExtentX",
                "_ExtentY", "Tag", "ToolTipText", "WhatisThis", "HelpContextID",
                "Font", "IconFont", "TitleFont", "Caption1_Font", "Caption2_Font",
                "Images", "ListImages", "MouseIcon"};
            c_.emitLine("vb6_UC_Enter(" + hwndExpr + ");");
            std::string ucRpCodeLower;
            if (const FrmFile* spRp = findUserControlSpec(ctlClass))
                ucRpCodeLower = Symbol::toLower(spRp->codeSection);
            for (const auto& blk : uc.propertyBlocks) {
                std::vector<ParameterInfo> fp119;
                bool isSet119 = false;
                if (findClassMemberWriteParams(ctlClass, blk.blockName, false, fp119)
                    && !fp119.empty()) {
                    isSet119 = false;
                } else if (findClassMemberWriteParams(ctlClass, blk.blockName, true, fp119)
                           && !fp119.empty()) {
                    isSet119 = true;
                } else {
                    continue;
                }
                bool fontName119 = false;
                {
                    std::string bn = Symbol::toLower(blk.blockName);
                    if (bn == "font" || (bn.size() >= 4
                        && bn.compare(bn.size() - 4, 4, "font") == 0))
                        fontName119 = true;
                }
                if (!fontName119) continue;
                std::string canonF = canonicalClassMemberName(ctlClass, blk.blockName);
                if (canonF.empty()) canonF = blk.blockName;
                std::string setterF = "vb6_" + cIdent(ctlClass) + "_"
                                    + propFnSegment(isSet119 ? "prop_set_" : "prop_let_", canonF);
                emitUcFrmFontObj(blk, "_vb6_f119");
                if (isSet119) {
                    std::string getterF = "vb6_" + cIdent(ctlClass) + "_"
                                        + propFnSegment("prop_get_", canonF);
                    c_.emitLine("    vb6_UC_FontAssign((void*)" + getterF
                              + "((vb6_cls_" + cIdent(ctlClass) + "*)vb6_UC_InstanceOf("
                              + hwndExpr + ")), _vb6_f119);");
                } else {
                    c_.emitLine("    " + setterF + "((vb6_cls_" + cIdent(ctlClass)
                              + "*)vb6_UC_InstanceOf(" + hwndExpr + "), _vb6_f119);");
                }
                c_.emitLine("  } }");
            }
            for (const auto& kv : uc.properties) {
                const std::string& pn = kv.first;
                bool skip = false;
                for (const char* sk : kSkip) if (_stricmp(pn.c_str(), sk) == 0) { skip = true; break; }
                if (skip) continue;
                if (!ucRpCodeLower.empty()
                    && ucRpCodeLower.find(".readproperty(\"" + Symbol::toLower(pn) + "\"")
                           != std::string::npos) {
                    continue;
                }
                std::vector<ParameterInfo> wp114;
                if (!findClassMemberWriteParams(ctlClass, pn, false, wp114) || wp114.empty())
                    continue;
                std::string canonPn = canonicalClassMemberName(ctlClass, pn);
                if (canonPn.empty()) canonPn = pn;
                std::string setter = "vb6_" + cIdent(ctlClass) + "_"
                                   + propFnSegment("prop_let_", canonPn);
                const ParameterInfo& p114 = wp114.back();
                const std::string p114RefLower = Symbol::toLower(p114.typeRefName);
                const bool p114RealVariant =
                    p114.type == Vb6Type::Variant
                    && (p114.typeRefName.empty() || p114RefLower == "variant");
                std::string meExpr = "(vb6_cls_" + cIdent(ctlClass)
                                   + "*)vb6_UC_InstanceOf(" + hwndExpr + ")";
                std::string textVal;
                bool isStr = false;
                if (kv.second.type == FrmValueType::String) {
                    isStr = true;
                    textVal = kv.second.rawText;
                } else if (kv.second.type == FrmValueType::FrxReference) {
                    if (frxLoaded) {
                        FrxTextData ds114 = FrxReader::readDocString(kv.second.frxOffset);
                        if (!ds114.text.empty()) { isStr = true; textVal = ds114.text; }
                    }
                    if (!isStr) continue;
                }
                // 刀A 边界收口 #111: 这一趟真的发出了类 setter 的属性 = 已消费
                c3UsedProps.insert(pn);
                if (isStr) {
                    if (textVal.size() >= 2 && textVal.front() == '"' && textVal.back() == '"')
                        textVal = textVal.substr(1, textVal.size() - 2);
                    std::string lit = "vb6_BSTR_FromStr(L\"" + escapeWideCString(textVal) + "\")";
                    if (p114RealVariant && p114.isByVal) {
                        lit = "vb6_VariantFromValue(" + lit + ")";
                    }
                    if (p114.isByVal) {
                        c_.emitLine(setter + "(" + meExpr + ", " + lit + ");");
                    } else {
                        c_.emitLine("{ BSTR _lp114 = " + lit + "; "
                                  + setter + "(" + meExpr + ", &_lp114); }");
                    }
                } else {
                    std::string valExpr = kv.second.rawText.empty()
                            ? std::to_string(kv.second.intValue) : kv.second.rawText;
                    if (p114RealVariant && p114.isByVal) {
                        valExpr = "vb6_VariantFromValue(" + valExpr + ")";
                    }
                    if (!p114.isByVal && p114.type != Vb6Type::Variant) {
                        const std::string cType114 = mapComType(p114.type);
                        if (!cType114.empty() && cType114 != "void" && cType114 != "void*") {
                            c_.emitLine("{ " + cType114 + " _v114 = (" + cType114 + ")("
                                      + valExpr + "); " + setter + "(" + meExpr
                                      + ", &_v114); }");
                            continue;
                        }
                    }
                    c_.emitLine(setter + "(" + meExpr + ", " + valExpr + ");");
                }
            }
            {
                auto itAtt114 = ucEventAttach_.find(ctrlElemKey(uc.controlName, uc.index));
                if (itAtt114 != ucEventAttach_.end() && !getenv("C3_NO_EVENTS")) {
                    std::string shortCls114 = ctlClass;
                    size_t dotCls114 = shortCls114.rfind('.');
                    if (dotCls114 != std::string::npos) shortCls114 = shortCls114.substr(dotCls114 + 1);
                    c_.emitLine("{ /* UC events */");
                    for (const auto& al : itAtt114->second.lines) c_.emitLine("  " + al);
                    c_.emitLine("  ((vb6_cls_" + cIdent(shortCls114) + "*)vb6_UC_InstanceOf(" + hwndExpr + "))->events = &" + itAtt114->second.sinkVar + ";");
                    c_.emitLine("}");
                }
            }
            {
                const FrmFile* ucSpec114 = findUserControlSpec(ctlClass);
                bool hasReadProps114 = false;
                if (ucSpec114) {
                    std::string lowerCode = Symbol::toLower(ucSpec114->codeSection);
                    hasReadProps114 =
                        lowerCode.find("sub usercontrol_readproperties") != std::string::npos;
                }
                static const char* noBagCls = getenv("C3_NO_BAG_CLS");
                static const char* onlyBagCls = getenv("C3_ONLY_BAG_CLS");
                bool bagBlocked = (noBagCls && strstr(noBagCls, Symbol::toLower(ctlClass).c_str()))
                    || (onlyBagCls && strstr(onlyBagCls, Symbol::toLower(ctlClass).c_str()) == nullptr);
                if (hasReadProps114 && !getenv("C3_NO_BAG") && !bagBlocked) {
                    c_.emitLine("extern void vb6_" + cIdent(ctlClass) + "_UC_ReadProps(void* me, void** PropBag);");
                    c_.emitLine("{ void* _bag = vb6_UC_PropBagCreate();");
                    // Fix: .frx 属性包块 (UserControl 持久化 PropertyBag) —— 交原始字节,
                    // 运行期由 RTL 的 PropertyBag.Contents 解析 (见 uc_propbag.c)。
                    auto emitFrxBagBlob = [&](const std::string& putFn,
                                              const std::string& litName,
                                              const std::vector<uint8_t>& bytes,
                                              const std::string& tail = "") {
                        c_.emitLine(putFn + "(_bag, " + litName + ",");
                        std::string line = "\"";
                        for (unsigned char b : bytes) {
                            if (b == '"')        line += "\\\"";
                            else if (b == '\\')  line += "\\\\";
                            else if (b >= 0x20 && b < 0x7F) line += (char)b;
                            else {
                                line += '\\';
                                line += (char)('0' + ((b >> 6) & 7));
                                line += (char)('0' + ((b >> 3) & 7));
                                line += (char)('0' + (b & 7));
                            }
                            if (line.size() >= 900) { c_.emitLine(line + "\""); line = "\""; }
                        }
                        c_.emitLine(line + "\",");
                        c_.emitLine(std::to_string(bytes.size()) + tail + ");");
                    };
                    for (const auto& kvb : uc.properties) {
                        const std::string& pn114 = kvb.first;
                        bool skip114 = false;
                        for (const char* sk : kSkip) if (_stricmp(pn114.c_str(), sk) == 0) { skip114 = true; break; }
                        if (skip114) continue;
                        // 刀A 边界收口 #111: PropertyBag 通道整体消费
                        c3UsedProps.insert(pn114);
                        std::string litName = "L\"" + escapeWideCString(pn114) + "\"";
                        if (kvb.second.type == FrmValueType::Integer) {
                            c_.emitLine("vb6_UC_BagPutInt(_bag, " + litName + ", " + std::to_string((int)kvb.second.intValue) + ");");
                        } else if (kvb.second.type == FrmValueType::Float) {
                            c_.emitLine("vb6_UC_BagPutDbl(_bag, " + litName + ", " + std::to_string(kvb.second.floatValue) + ");");
                        } else if (kvb.second.type == FrmValueType::String) {
                            std::string tv = kvb.second.rawText;
                            if (tv.size() >= 2 && tv.front() == '"' && tv.back() == '"')
                                tv = tv.substr(1, tv.size() - 2);
                            c_.emitLine("vb6_UC_BagPutStr(_bag, " + litName + ", L\"" + escapeWideCString(tv) + "\");");
                        } else if (kvb.second.type == FrmValueType::Identifier) {
                            std::string idl = Symbol::toLower(kvb.second.rawText);
                            if (idl == "true")  c_.emitLine("vb6_UC_BagPutBool(_bag, " + litName + ", -1);");
                            else if (idl == "false") c_.emitLine("vb6_UC_BagPutBool(_bag, " + litName + ", 0);");
                        } else if (kvb.second.type == FrmValueType::FrxReference && frxLoaded) {
                            FrxBlobBytes spB114 = FrxReader::readStdPicturePayload(kvb.second.frxOffset);
                            if (spB114.found) {
                                emitFrxBagBlob("vb6_UC_BagPutPicture", litName, spB114.bytes);
                                continue;
                            }
                            FrxPropBagBlob pbB114 = FrxReader::readPropBagBlob(kvb.second.frxOffset);
                            if (pbB114.found) {
                                emitFrxBagBlob("vb6_UC_BagPutBin", litName, pbB114.bytes);
                            } else {
                            /* Fix ucSlider 2026-11-08: 容器内子控件的二进制属性 (`arrimgknob`
                               这类图片槽) 走的是 .frx 的 **DocProperty** 块, 负载是 PNG/JPEG
                               原始字节。此前这一路只试 DocString, 二进制过不了"UTF-16 可打印"
                               校验 ⇒ 落到 BagPutStr 发成 `L"\uE874\uF9B1…"` 乱码 ⇒ 图片旋钮
                               加载失败 (Picture1 里那颗 ucSlider 的旋钮变白色占位块)。与顶层
                               同类分支 (cgen_form_create_controls.inc 的 dbB114) 同一判据:
                               只有 detectFormat 认出图片格式才按原始字节进 bag。 */
                            FrxBlobBytes dbB114 = FrxReader::readDocBlobBytes(kvb.second.frxOffset);
                            if (dbB114.found && FrxReader::detectFormat(dbB114.bytes.data(), dbB114.bytes.size())
                                    != FrxImageFormat::Unknown) {
                                emitFrxBagBlob("vb6_UC_BagPutBinLB", litName, dbB114.bytes,
                                               ", " + std::to_string(dbB114.lBound));
                            } else {
                            FrxTextData dsB114 = FrxReader::readDocString(kvb.second.frxOffset);
                            if (!dsB114.text.empty()) {
                                std::string tvB = dsB114.text;
                                if (tvB.size() >= 2 && tvB.front() == '"' && tvB.back() == '"')
                                    tvB = tvB.substr(1, tvB.size() - 2);
                                c_.emitLine("vb6_UC_BagPutStr(_bag, " + litName + ", L\"" + escapeWideCString(tvB) + "\");");
                            }
                            }
                            }
                        }
                    }
                    c_.emitLine("vb6_" + cIdent(ctlClass) + "_UC_ReadProps((vb6_cls_" + cIdent(ctlClass)
                          + "*)vb6_UC_InstanceOf(" + hwndExpr + "), &_bag);");
                    c_.emitLine("vb6_UC_PropBagFree(_bag); }");
                }
            }
            // 刀A 边界收口 #111: 容器子控件(UC 子)的 UNHANDLED 兜底 —— 设计器声明
            // 但整条创建链(几何 find / 类 setter 通用趟 / PropertyBag 通道)都未
            // 消费的属性同样曝光, 与顶层控件同一判据。
            for (const auto& kvPr : uc.properties) {
                if (c3UsedProps.count(kvPr.first) || c3BaselineUsed.count(kvPr.first)) continue;
                if (kvPr.first.size() >= 10 && _strnicmp(kvPr.first.c_str(), "TabCaption", 10) == 0) continue;
                c3UnhandledCount++;
                std::string vraw = kvPr.second.rawText;
                if (vraw.size() >= 2 && vraw.front() == '"' && vraw.back() == '"')
                    vraw = vraw.substr(1, vraw.size() - 2);
                fprintf(stderr, "[C3_DESIGN_PROP_UNHANDLED cls=%s name=%s value=%s]\n",
                        uc.controlTypeName.c_str(), kvPr.first.c_str(), vraw.c_str());
            }
            if (ucSkipInitProps) c_.emitLine("vb6_UC_ActivateHost(" + hwndExpr + ");");
        }
    };

    // P14.4.2: 容器控件(Frame/PictureBox) - 创建容器的子控件(以容器 HWND 为父窗口)
    // 关键: .frm 中子控件坐标已是"相对容器的缇值", 且 vb6_CreateControl 内部会做缇→像素换算,
    //       因此这里必须直传原始缇值 —— 既不能减去容器偏移, 也不能再乘 15/10.
    {
        int childCtrlId = 200;  // 容器子控件ID起始值(避免与顶层 100-199 冲突)
        auto emitChildControls = [&](auto&& self, const FrmControl& container,
                                     const std::string& containerHwnd) -> void {
            // Task #44 (SSTabEx): `Tab(n).Control(i) = "名(下标)"` 是 VB6 IDE 写进 .frm
            // 的**显式页归属**。SSTabEx 这类 Tabbed 控件把非活动页子控件**统一**停在
            // real-75000 (与页码无关) —— 纯靠 Left 反推页码必错 (frmTest: 全推成 1,
            // 真值 0/2/3/4)。先收集归属表, 键 = 小写 "名" 或 "名(下标)"。
            std::map<std::string, int> tabMember44;
            if (container.controlType == FrmControlType::SSTab) {
                for (const auto& kv44 : container.properties) {
                    const std::string& k44 = kv44.first;
                    if (_strnicmp(k44.c_str(), "Tab(", 4) != 0) continue;
                    size_t cl44 = k44.find(')');
                    if (cl44 == std::string::npos
                        || _strnicmp(k44.c_str() + cl44 + 1, ".Control(", 9) != 0) continue;
                    int pg44 = atoi(k44.c_str() + 4);
                    if (kv44.second.type != FrmValueType::String) continue;
                    std::string v44 = kv44.second.rawText;
                    if (v44.size() >= 2 && v44.front() == '"' && v44.back() == '"')
                        v44 = v44.substr(1, v44.size() - 2);
                    if (v44.empty()) continue;
                    std::transform(v44.begin(), v44.end(), v44.begin(), ::tolower);
                    tabMember44[v44] = pg44;
                }
            }
            // 账 #160: 容器里的 TabIndex 是**这套号自己从 0 编**（VB6 就是这样编号 —— 框架里的
            // 控件不占窗体那一串的号）。没写的那几枚用同一父窗内的声明序号兜底。
            long childTi = -1;
            for (const auto& child : container.children) {
                childTi++;
                if (child.controlType == FrmControlType::Menu) continue;
                // Fix <vbeclipse> 2026-10-12 (账 #257 第十八层): 嵌套的工程内 UserControl
                // (CoolBar 的 band 里的 ImageCombo 等) —— 先走这条, 否则下面
                // `if (!childClass) continue` 会把它跳过 (childClass==NULL)。
                if (findUserControlSpec(child.controlTypeName)) {
                    emitUserControlChild(child, containerHwnd);
                    c_.emitLine("vb6_HostObj_Register((void*)" + childHwndRead(child) + ", \""
                                + child.controlName + "\", \"" + child.controlTypeName + "\", 0, "
                                + std::to_string(child.index) + ");  /* VB identity */");
                    {
                        std::string childNameLower = child.controlName;
                        std::transform(childNameLower.begin(), childNameLower.end(), childNameLower.begin(), ::tolower);
                        knownFormControls_[childNameLower] = child.controlType;
                        knownFormControlOriginalNames_[childNameLower] = child.controlName;
                    }
                    emitControlFrxProps(child);
                    childCtrlId++;
                    if (!child.children.empty()) {
                        if (controlIsContainerType(child) || findUserControlSpec(child.controlTypeName))
                            self(self, child, childHwndRead(child));
                    }
                    continue;
                }
                // b856: 容器内嵌的无窗口 ImageList (如 frmAbout.picPopup 里的 ImageList1)
                // 之前落进 `if (!childClass) continue` → vb6_com_ImageList1 恒 NULL，
                // 运行期 `ImageList1.ListImages("closeoff").Picture` 全 latebind miss。
                // 必须排在工程内 UserControl 判定之后: 名为 MyImageList 的 .ctl 会被
                // controlTypeToWin32Class 归成 ImageList (b406), 不能在这里误认成原生 ImageList。
                if (child.controlType == FrmControlType::ImageList) {
                    emitNativeImageListInit(child);
                    childCtrlId++;
                    continue;
                }
                const char* childClass = FrmParser::controlTypeToWin32Class(child.controlType);
                if (!childClass) continue;
                int cLeft = 0, cTop = 0, cWidth = 2000, cHeight = 300;
                auto clIt = child.properties.find("Left");
                if (clIt != child.properties.end()) cLeft = (int)clIt->second.intValue;
                auto ctIt = child.properties.find("Top");
                if (ctIt != child.properties.end()) cTop = (int)ctIt->second.intValue;
                auto cwIt = child.properties.find("Width");
                if (cwIt != child.properties.end()) cWidth = (int)cwIt->second.intValue;
                auto chIt = child.properties.find("Height");
                if (chIt != child.properties.end()) cHeight = (int)chIt->second.intValue;
                // ---- P20-42: SSTab 容器 —— 页码只能从 Left 反推 ----
                // VB6 把每页的子控件摆在同一份坐标里, 靠把**非活动页**子控件的 Left
                // **减 75000 缇**推出可见区来隐藏 (微软 KB Q187562 / Q206904 明写)。
                // .frm 里因此没有任何页号字段, 只能反推:
                //       storedLeft = realLeft - 75000 * page
                // 取让 realLeft 落回 [0, 75000) 的那个 page。阈值取 -37500 而不是 0,
                // 是为了不把本来就有小负值 Left 的控件误判到下一页。
                // 反推后**必须把 Left 改回真值**, 否则子控件会被摆到屏幕外 —— 这点
                // 和 VB6 不同: VB6 运行时真的靠挪 Left 来切页, 我们改成登记页号 +
                // ShowWindow, Left 保持设计期值, `Label1.Left` 才读得对。
                int tsPage = 0;
                if (container.controlType == FrmControlType::SSTab && cLeft < -37500) {
                    tsPage = (int)(((long)(-cLeft) + 37500) / 75000);
                    if (tsPage < 0) tsPage = 0;
                    cLeft += 75000 * tsPage;
                }
                // Task #44: 显式 Tab(n).Control(i) 归属优先于 Left 反推。
                // Left 公式对"统一停 -75000"的 SSTabEx 恰好也能还原坐标 (恒得 1 页),
                // 但**页号**必须以 .frm 声明为准。
                if (container.controlType == FrmControlType::SSTab && !tabMember44.empty()) {
                    std::string mk44 = Symbol::toLower(child.controlName);
                    if (child.index >= 0) mk44 += "(" + std::to_string(child.index) + ")";
                    auto mt44 = tabMember44.find(mk44);
                    if (mt44 != tabMember44.end()) tsPage = mt44->second;
                }
                // C29-1a: Line 子控件的矩形 = 四端点的包围盒 (容器缇值)。不这样算会拿
                // 默认的 2000x300 盖在兄弟控件上面 (顶层那条路同一个口径)。
                if (child.controlType == FrmControlType::Line) {
                    lineRectFromEndpoints(child, cLeft, cTop, cWidth, cHeight);
                }
                long childStyle = 0x40000000L | 0x10000000L;  // WS_CHILD | WS_VISIBLE
                childStyle |= controlTypeStyleBits(child);  // 类型样式与顶层控件一致 (SS_NOTIFY/BS_GROUPBOX 等)
                childStyle |= controlTabStopStyleBit(child);  // 账 #83(a): TabStop 默认位与顶层同一处判断
                // 账 #158: 按钮族的焦点通知同样要这一位（两条创建路共用一个出口）
                childStyle |= controlButtonNotifyStyleBit(child);
                // Fix 162d-extlist: Caption 缺省 = "" 与顶层路径 (create_controls.inc
                // Fix 162c) 同口径 —— VB6 只在 Caption 非默认时写盘, 缺省回落空串。
                std::string childCaption;
                auto ccIt = child.properties.find("Caption");
                if (ccIt != child.properties.end() && ccIt->second.type == FrmValueType::String) {
                    std::string raw = ccIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == 0x22 && raw.back() == 0x22) childCaption = raw.substr(1, raw.size() - 2);
                } else if (ccIt != child.properties.end()
                           && ccIt->second.type == FrmValueType::FrxReference && frxLoaded) {
                    auto capTxt = FrxReader::readText(ccIt->second.frxOffset);
                    if (!capTxt.text.empty()) childCaption = capTxt.text;
                }
                auto ctIt2 = child.properties.find("Text");
                if (ctIt2 != child.properties.end() && ctIt2->second.type == FrmValueType::String) {
                    std::string raw = ctIt2->second.rawText;
                    if (raw.size() >= 2 && raw.front() == 0x22 && raw.back() == 0x22) childCaption = raw.substr(1, raw.size() - 2);
                }
                if (controlTypeClearsCaption(child)) childCaption = "";
                // 容器内的隐藏型设计控件必须与顶层创建路同口径：去掉 WS_VISIBLE 并置 0 尺寸。
                // Timer 在 VB6 里没有窗口外观，但 C3 用真窗口收 WM_TIMER；漏掉这一步时
                // FrmStats 的 Timer（位于 Frame 内 Top=240）会以默认窗口大小可见地盖在
                // 兄弟 ListView 的表头上（第一列"参数"被灰色 Timer 窗口遮住）。
                if (child.controlType == FrmControlType::Timer
                    || child.controlType == FrmControlType::Winsock
                    || child.controlType == FrmControlType::CommonDialog) {
                    childStyle &= ~0x10000000L;   // ~WS_VISIBLE
                    cWidth = 0;
                    cHeight = 0;
                    childCaption.clear();
                }
                {
                    std::string childLower41 = Symbol::toLower(child.controlName);
                    // 账 #83(b2): 扩展样式与顶层同出口 —— 容器嵌在容器里时，**这一条路**也得给它
                    // WS_EX_CONTROLPARENT，否则嵌在 Frame 里的 Frame 仍然走不进 tab 序。
                    std::string createArgs =
                        "\"" + std::string(childClass) + "\", \"" + escapeCString(childCaption) + "\","
                        + std::to_string(childStyle) + "L, "
                        + std::to_string(controlContainerExStyleBit(child)) + "L,"
                        + std::to_string(cLeft) + ", " + std::to_string(cTop) + ", "
                        + std::to_string(cWidth) + ", " + std::to_string(cHeight) + ","
                        + std::to_string(childCtrlId) + ", " + containerHwnd + ", hInstance";
                    if (knownControlArrays_.count(childLower41)) {
                        // Task #41: 数组成员 — 句柄写进 vb6_arr_<名> (声明侧无
                        // vb6_hwnd_<名> 变量, 直赋值 C2065)
                        c_.emitLine("vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(child.controlName)
                            + ", " + std::to_string(child.index >= 0 ? child.index : 0)
                            + ", vb6_CreateControl(" + createArgs + "));");
                    } else {
                        c_.emitLine("vb6_hwnd_" + cIdent(child.controlName)
                            + " = vb6_CreateControl(" + createArgs + ");");
                    }
                }
                // SSTab: 登记"这个子控件属于第几页", 切页的显隐由 RTL 负责。
                if (container.controlType == FrmControlType::SSTab) {
                    c_.emitLine("vb6_SSTab_RegisterChild((void*)" + containerHwnd
                              + ", (void*)" + childHwndRead(child)
                              + ", " + std::to_string(tsPage) + ");");
                }
                // 账 #252: 第二条创建路同样要记这一次 VB 身份（容器里的控件以前一条也没有）。
                // 句柄表达式走既有出口 ctrlHwndExprForInit —— 与下面几档设计期属性同一个口径，
                // 控件数组的元素句柄在 vb6_arr_<名> 里，拼 vb6_hwnd_<名>_0 会 C2065。
                c_.emitLine("vb6_HostObj_Register((void*)" + ctrlHwndExprForInit(child) + ", \""
                            + child.controlName + "\", \"" + child.controlTypeName + "\", 0, "
                            + std::to_string(child.index) + ");  /* VB identity */");
                // C29-1a: 设计期外观属性 —— Frame / PictureBox 里的 Shape/Line 以前一条都不发
                emitShapeLineProps(child, ctrlHwndExprForInit(child));
                // 设计期 BorderStyle / Alignment (容器子控件)
                emitDesignerStyleProps(child, childHwndRead(child));
                emitImageComboDesignProps(child, childHwndRead(child));  // ImageCombo 第二条创建路
                if (child.controlType == FrmControlType::ImageCombo) {
                    c3UsedProps.insert("Style"); c3UsedProps.insert("Locked");
                    c3UsedProps.insert("Indentation"); c3UsedProps.insert("Text");
                    c3UsedProps.insert("ImageList");
                }

                emitDesignerStateProps(child, childHwndRead(child));  // 账 #125: 与顶层同口径
                emitDesignerStringProps(child, childHwndRead(child));  // 账 #142: 同上（第二条创建路）
                // 注: Enabled/Visible/Value 由上面那条 emitDesignerStateProps 发 (它认
                // CheckBox 的 Grayed(2), 并且先判 properties 的 type 是不是 Integer);
                // 合并 github/dev 时删掉了本批次原先重复发的那一次同参调用。

                emitDesignerFontProps(child, childHwndRead(child));    // 账 #154: 同上（字体两条也两路都发）
                emitFrmFontBlock(child, childHwndRead(child));         // 残差 #8: 容器子控件的 BeginProperty Font

                // Fix 162d-extlist (VbEclipse 批次): 容器子控件此前**从不**走 style_apply
                // 那条路 —— Label2-4.AutoSize=-1 全部落空 (顶层路径 Fix 162c 只覆盖顶层控件)。
                // 这里按同一口径补发 Label 的 AutoSize: 度量文本宽度并 SetWindowPos。
                // 账 #305 第四百十九刀 (blade-425): AutoSize **必须排在字体之后**, 否则
                //   vb6_SetLabelAutoSize 用 GetDC + vb6_ControlFont 量文本, 那一刻窗口还没
                //   有 BeginProperty Font ⇒ vb6_ControlFont 交回 inherited/默认 (小字号),
                //   算出的宽度短一截, SetWindowPos 把 label 收得比目标字体窄 ⇒ SS_LEFTNOWORDWRAP
                //   裁字。McListBox Hybrid frmListBox 顶部 picTop 里 Label14 只画 "McListBox 3.2"、
                //   Label15 尾巴 "and 'ListIcons'" 被切, 现场就是这条。顶层那路 (style_apply.inc
                //   415-416 字体块 / 462 AutoSize 块) 顺序本来就对, 只这条容器支路反了。
                {
                    // LimitInputEditUC Label9/2/6 (AutoSize+WordWrap): WordWrap before AutoSize
                    if (child.controlType == FrmControlType::Label) {
                        auto wwIt2 = child.properties.find("WordWrap");
                        if (wwIt2 != child.properties.end() &&
                            wwIt2->second.type == FrmValueType::Integer) {
                            c_.emitLine("vb6_SetLabelWordWrap((void*)" + childHwndRead(child)
                                      + ", " + (wwIt2->second.intValue != 0 ? "-1" : "0")
                                      + ");  /* design WordWrap */");
                        }
                    }
                    auto asIt162d = child.properties.find("AutoSize");
                    if (asIt162d != child.properties.end() &&
                        asIt162d->second.type == FrmValueType::Integer &&
                        asIt162d->second.intValue != 0 &&
                        child.controlType == FrmControlType::Label) {
                        c_.emitLine("vb6_SetLabelAutoSize((void*)" + childHwndRead(child)
                                  + ", -1);  /* design AutoSize */");
                    }
                    // Fix <c3-menu3d>: 与顶层路径同口径 —— 容器里的 PictureBox/Image
                    // 设计期 AutoSize=True 同样要发 (RT 的 FromCom AutoSize 块读它)。
                    if (asIt162d != child.properties.end() &&
                        asIt162d->second.type == FrmValueType::Integer &&
                        asIt162d->second.intValue != 0 &&
                        (child.controlType == FrmControlType::PictureBox ||
                         child.controlType == FrmControlType::Image)) {
                        c_.emitLine("vb6_SetPictureAutoSize((void*)" + childHwndRead(child)
                                  + ", -1);  /* design AutoSize */");
                    }
                }
                emitDesignerTabIndexProp(child, childHwndRead(child), childTi);  // 账 #160: 第二条创建路同样要发这一句
                emitDesignerScaleModeProp(child, childHwndRead(child));  // 账 #197: 第二条创建路同样要发这一句
                // Fix 187 的第二条创建路: 设计期 ForeColor/BackColor 此前只在**顶层**发
                // (cgen_form_ctrl_style_apply.inc), 容器(Frame/PictureBox/SSTab)里的子控件
                // 一条不发 ⇒ 9 枚 Picture2 色块 (&H00FFE8CC& 等) 全落成 BTNFACE 灰。
                // 口径与顶层逐条相同: 只在 .frm 显式写过且类型为整数时发; 0x8000000n 系统色
                // 原样传负值, 由 RTL 的 GetSysColor 分支解析。
                {
                    auto bcIt187c = child.properties.find("BackColor");
                    if (bcIt187c != child.properties.end() && bcIt187c->second.type == FrmValueType::Integer) {
                        c_.emitLine("vb6_SetControlBackColor((void*)" + childHwndRead(child) + ", "
                                    + std::to_string(frmValueToVbLong(bcIt187c->second.intValue)) + ");  /* design BackColor */");
                    }
                    auto fcIt187c = child.properties.find("ForeColor");
                    if (fcIt187c != child.properties.end() && fcIt187c->second.type == FrmValueType::Integer) {
                        c_.emitLine("vb6_SetControlForeColor((void*)" + childHwndRead(child) + ", "
                                    + std::to_string(frmValueToVbLong(fcIt187c->second.intValue)) + ");  /* design ForeColor */");
                    }
                }
                emitControlFrxProps(child);  // Fix 182: 容器子控件同样加载 .frx 设计期图片/文本/列表
                // C29-SL-o（账 #83 的 Slider 半边）: 设计期值面以前只在顶层那条路发 ——
                // Frame 里的 Slider 光有窗口，Min/Max/Value 那一批整条丢掉。共用同一个出口，
                // 参数序与哨兵口径不写第二份。
                if (child.controlType == FrmControlType::Slider) {
                    emitSliderDesignTimeInit(child, childHwndRead(child));
                }
                // C30-UD-a: 容器里的 UpDown 同型 —— 以前这类控件在第二条创建路上
                // 连量程都不下发（账 #83）。共用同一个出口，不复制参数序。
                if (child.controlType == FrmControlType::UpDown) {
                    emitUpDownDesignTimeInit(child, childHwndRead(child));
                }
                // b1004: 容器里的 Animation / FlatScrollBar 同型，共用同一个出口。
                if (child.controlType == FrmControlType::Animation) {
                    emitAnimationDesignTimeInit(child, childHwndRead(child));
                }
                if (child.controlType == FrmControlType::FlatScrollBar) {
                    emitFlatScrollBarDesignTimeInit(child, childHwndRead(child));
                }
                // 容器里的 ListView 以前完全不过 style_apply：FrmStats 的 5 个 ListView
                // 都在 Frame 里，设计期 View=3 和 ColumnHeader 表头一条都没下发，
                // RTL 侧 colCount/syncedCols 恒为 0，Form_Load 写 SubItems 就被静默丢弃。
                // 与顶层同口径：先 Init 视图/网格属性，再按 .frm 的 BeginProperty
                // ColumnHeader(n) 重建表头（Object.Width 是 himetric，AddColumn 要 twip）。
                if (child.controlType == FrmControlType::ListView) {
                    std::string lvH = childHwndRead(child);
                    auto lvInt = [&](const std::map<std::string, FrmValue>& mp, const std::string& k, int defv) -> int {
                        auto it = c3FindProp(mp, k);
                        if (it == mp.end()) return defv;
                        return (int)it->second.intValue;
                    };
                    auto lvBool = [&](const std::string& k) -> int {
                        return lvInt(child.properties, k, 0) != 0 ? -1 : 0;
                    };
                    int lvView = lvInt(child.properties, "View", 0);
                    if (lvView < 0 || lvView > 3) lvView = 0;
                    c_.emitLine("vb6_ListView_Init((void*)" + lvH + ", "
                              + std::to_string(lvView) + ", "
                              + std::to_string(lvBool("GridLines")) + ", "
                              + std::to_string(lvBool("FullRowSelect")) + ", "
                              + std::to_string(lvBool("MultiSelect")) + ", "
                              + std::to_string(lvBool("CheckBoxes")) + ", "
                              + std::to_string(lvBool("HideColumnHeaders")) + ", "
                              + std::to_string(lvBool("AllowColumnReorder")) + ", "
                              + std::to_string(lvBool("LabelEdit")) + ");");
                    auto lvStr = [&](const std::map<std::string, FrmValue>& mp, const std::string& k) -> std::string {
                        auto it = c3FindProp(mp, k);
                        if (it == mp.end() || it->second.rawText.empty()) return std::string();
                        std::string raw = it->second.rawText;
                        if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"')
                            raw = raw.substr(1, raw.size() - 2);
                        for (char& ch : raw) if (ch == '"') ch = '\'';
                        return raw;
                    };
                    int lvColOrd = 0;
                    for (const auto& block : child.propertyBlocks) {
                        if (_strnicmp(block.blockName.c_str(), "ColumnHeader", 12) != 0) continue;
                        lvColOrd++;
                        int colIdx = lvColOrd;
                        size_t lp = block.blockName.find('('), rp = block.blockName.find(')');
                        if (lp != std::string::npos && rp != std::string::npos && rp > lp + 1)
                            colIdx = atoi(block.blockName.substr(lp + 1, rp - lp - 1).c_str());
                        if (colIdx <= 0) colIdx = lvColOrd;
                        std::string cap = lvStr(block.properties, "Text");
                        int wHm = lvInt(block.properties, "Object.Width", 0);
                        if (wHm <= 0) wHm = lvInt(block.properties, "Width", 0);
                        int wTw = (wHm > 0) ? (int)(((long long)wHm * 1440) / 2540) : 0;
                        int align = lvInt(block.properties, "Alignment", 0);
                        c_.emitLine("vb6_ListViewCtrl_AddColumn((void*)" + lvH + ", "
                                  + std::to_string(colIdx) + ", NULL, L\"" + escapeWideCString(cap) + "\", "
                                  + std::to_string(wTw) + ", " + std::to_string(align) + ");");
                    }
                }
                // 容器里的 TreeView 以前完全不过 style_apply: EPM frmJCDA 的
                // TreeView1 在 PicLEFT 里，Style=7(图标+加减框+树线) 与 LineStyle
                // 一条都没下发，节点前既没有展开框也没有树线。与顶层同口径。
                if (child.controlType == FrmControlType::TreeView) {
                    int tvLineStyle = -999, tvIndent = -999, tvChk = -999, tvHot = -999, tvHide = -999;
                    int tvStyle = -999;
                    auto tvGet = [&](const char* key, int& slot) {
                        auto tvIt = c3FindProp(child.properties, key);
                        if (tvIt != child.properties.end()) slot = (int)tvIt->second.intValue;
                    };
                    tvGet("LineStyle", tvLineStyle);
                    tvGet("Indentation", tvIndent);
                    tvGet("CheckBoxes", tvChk);
                    tvGet("HotTracking", tvHot);
                    tvGet("HideSelection", tvHide);
                    tvGet("Style", tvStyle);
                    std::string tvH = childHwndRead(child);
                    c_.emitLine("vb6_TreeView_Init((void*)" + tvH + ", "
                              + std::to_string(tvLineStyle) + ", " + std::to_string(tvIndent) + ", "
                              + std::to_string(tvChk) + ", " + std::to_string(tvHot) + ", "
                              + std::to_string(tvHide) + ");");
                    if (tvStyle != -999)
                        c_.emitLine("vb6_TreeView_SetStyle((void*)" + tvH + ", "
                                  + std::to_string(tvStyle) + ");");
                }
                // 注册控件名到knownFormControls_(供属性访问)
                {
                    std::string childNameLower = child.controlName;
                    std::transform(childNameLower.begin(), childNameLower.end(), childNameLower.begin(), ::tolower);
                    knownFormControls_[childNameLower] = child.controlType;
                    knownFormControlOriginalNames_[childNameLower] = child.controlName;
                }
                childCtrlId++;
                // 递归处理多层容器(Frame/PictureBox 内再嵌容器)
                if (!child.children.empty() && (controlIsContainerType(child)
                        || findUserControlSpec(child.controlTypeName))) {
                    self(self, child, childHwndRead(child));   // 账 #167：容器清单收成一处
                }
            }
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.children.empty()) continue;
            // Fix <vbeclipse> 2026-10-12 (账 #257 第十八层): 工程内 UserControl 容器
            // (CoolBar 等) 也走这条, 其内部嵌套的 UserControl 才能被 emiUserControlChild 创建。
            if (!controlIsContainerType(ctrl) && !findUserControlSpec(ctrl.controlTypeName)) continue;   // 账 #167
            emitChildControls(emitChildControls, ctrl, childHwndRead(ctrl));
        }
    }

    // P18-F: 安装控件子类化 (在所有控件创建之后)
    {
        // 收集需要子类化的控件名(去重)
        auto needsSubclass = [&](const FrmControl& ctrl) -> bool {
            // C29-SL-n（账 #141）: 这一趟以前自己抄了一份判据，且比发 arm 那一趟少了
            // `_DblClick` 与 `_Paint` ⇒ 只挂这两条之一的控件生成了子类过程却从不被 install。
            // 现在三份（发 arm / 装 / 拆）共用 controlNeedsSubclass 这一处。
            return controlNeedsSubclass(ctrl);
        };
        std::unordered_set<std::string> subEmitted;
        // 顶层控件
        for (const auto& ctrl : frmDesc.formControl.children) {
            std::string ctrlNameLower = ctrl.controlName;
            std::transform(ctrlNameLower.begin(), ctrlNameLower.end(), ctrlNameLower.begin(), ::tolower);
            if (subEmitted.count(ctrlNameLower)) continue;
            subEmitted.insert(ctrlNameLower);
            if (!needsSubclass(ctrl)) continue;
            std::string subProcName = "vb6_ctrl_subproc_" + cIdent(ctrl.controlName);
            if (knownControlArrays_.count(ctrlNameLower)) {
                // P0-4修复: 控件数组遍历所有元素安装子类化
                // 富贵竹 FIX-009 R2a: 每个元素打运行时索引属性, 事件臂才拿得到真实 Index。
                // 存 si+1 (恒非 0) —— SetPropW(...,0) 等于删属性, 元素 0 会丢索引。
                c_.emitLine("{ int vb6_si; for (vb6_si = 0; vb6_si < VB6_CTRLARR_MAX; vb6_si++) {");
                c_.emitLine("  void* vb6_sub_hwnd = vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", vb6_si);");
                c_.emitLine("  if (vb6_sub_hwnd) { SetPropW((HWND)vb6_sub_hwnd, L\"VB6_CtrlArrIndex\", (HANDLE)(INT_PTR)(vb6_si + 1));");
                c_.emitLine("    vb6_InstallControlSubclass(vb6_sub_hwnd, (void*)" + subProcName + "); } } }");
            } else {
                c_.emitLine("vb6_InstallControlSubclass((void*)vb6_hwnd_" + cIdent(ctrl.controlName) + ", (void*)" + subProcName + ");");
            }
        }
        // P0-5修复: 容器(Frame/PictureBox)内的子控件 (含多层嵌套)
        {
            auto subclassContainerChildren = [&](auto&& self, const FrmControl& container) -> void {
                for (const auto& child : container.children) {
                    std::string childNameLower = child.controlName;
                    std::transform(childNameLower.begin(), childNameLower.end(), childNameLower.begin(), ::tolower);
                    if (!subEmitted.count(childNameLower)) {
                        subEmitted.insert(childNameLower);
                        if (needsSubclass(child)) {
                            std::string subProcName = "vb6_ctrl_subproc_" + cIdent(child.controlName);
                            if (knownControlArrays_.count(childNameLower)) {
                                // 富贵竹 FIX-009 R2a: 容器子控件的数组以前按名字去重后只装
                                // 一个元素 (childHwndRead -> GetAt(..., index)), 其余元素收不到
                                // WM_MOUSEMOVE/WM_LBUTTONUP ⇒ MouseMove/Click 全族失灵。
                                // 与顶层安装同一口径: 逐元素打索引属性 + 安装子类化。
                                c_.emitLine("{ int vb6_si; for (vb6_si = 0; vb6_si < VB6_CTRLARR_MAX; vb6_si++) {");
                                c_.emitLine("  void* vb6_sub_hwnd = vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(child.controlName) + ", vb6_si);");
                                c_.emitLine("  if (vb6_sub_hwnd) { SetPropW((HWND)vb6_sub_hwnd, L\"VB6_CtrlArrIndex\", (HANDLE)(INT_PTR)(vb6_si + 1));");
                                c_.emitLine("    vb6_InstallControlSubclass(vb6_sub_hwnd, (void*)" + subProcName + "); } } }");
                            } else {
                                // Task #41: 数组成员用 GetAt (声明侧无 vb6_hwnd_<名>)
                                c_.emitLine("vb6_InstallControlSubclass((void*)" + childHwndRead(child) + ", (void*)" + subProcName + ");");
                            }
                        }
                    }
                    if (!child.children.empty() && controlIsContainerType(child)) {   // 账 #167
                        self(self, child);
                    }
                }
            };
            for (const auto& ctrl : frmDesc.formControl.children) {
                if (!ctrl.children.empty() && controlIsContainerType(ctrl)) {   // 账 #167
                    subclassContainerChildren(subclassContainerChildren, ctrl);
                }
            }
        }
    }

    // Fix 142: 容器控件转发子控件 WM_COMMAND 到窗体 WndProc.
    // 顶层与嵌套 Frame/PictureBox 均安装 (含仅作为容器的控件).
    {
        auto emitForward142 = [&](auto&& self, const FrmControl& ctrl) -> void {
            if (controlIsContainerType(ctrl) && !ctrl.children.empty()) {   // 账 #167
                std::string nmLower = ctrl.controlName;
                std::transform(nmLower.begin(), nmLower.end(), nmLower.begin(), ::tolower);
                if (knownControlArrays_.count(nmLower)) {
                    // ucTreeView (2026-11-06): 控件数组的容器以前在这里**被整个跳过**
                    // (因为声明侧没有 `vb6_hwnd_<名>`), 于是住在数组容器里的子按钮
                    // (Form1 的 Picture1(0..8) 里放 Command2(0..8) 三点按钮) 的
                    // WM_COMMAND 停在 PictureBox 的 WndProc, 永远到不了窗体 ⇒
                    // Command2_Click 不触发 (用户实测"三点按钮点了不弹色选对话框")。
                    // 逐个元素安装, 与上面子类化那一站同一形态。
                    c_.emitLine("{ int vb6_fw; for (vb6_fw = 0; vb6_fw < VB6_CTRLARR_MAX; vb6_fw++) {");
                    c_.emitLine("  void* vb6_fw_hwnd = vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(ctrl.controlName) + ", vb6_fw);");
                    c_.emitLine("  if (vb6_fw_hwnd) vb6_ForwardChildCommands(vb6_fw_hwnd); } }");
                } else {
                    c_.emitLine("vb6_ForwardChildCommands((void*)vb6_hwnd_" + cIdent(ctrl.controlName) + ");");
                }
            }
            for (const auto& child : ctrl.children) self(self, child);
        };
        for (const auto& ctrl : frmDesc.formControl.children) {
            emitForward142(emitForward142, ctrl);
        }
    }

    // P7.8: 菜单构建 (VB.Menu控件不创建窗口, 用Win32菜单API)
    {
        int menuId = 1000;  // 菜单项ID起始值 (控件ID用100-999)
        bool hasMenu = false;
        for (const auto& ctrl : frmDesc.formControl.children) {
            if (ctrl.controlType == FrmControlType::Menu) {
                hasMenu = true;
                break;
            }
        }
        if (hasMenu) {
            c_.emitBlank();
            c_.emitLine("// P7.8: Menu construction");
            c_.emitLine("HMENU hMenuBar = CreateMenu();");
            int topMenuPos = 0;
            bool anyVisibleMenu = false;

            for (const auto& ctrl : frmDesc.formControl.children) {
                if (ctrl.controlType != FrmControlType::Menu) continue;

                // Top-level menu item -> popup menu
                bool menuVisible = true;
                auto visIt = ctrl.properties.find("Visible");
                if (visIt != ctrl.properties.end()) {
                    const FrmValue& v = visIt->second;
                    if (v.type == FrmValueType::Integer) {
                        menuVisible = (v.intValue != 0);
                    } else {
                        std::string s = v.rawText;
                        if (s.size() >= 2 && s.front() == '"' && s.back() == '"')
                            s = s.substr(1, s.size() - 2);
                        std::string sl = Symbol::toLower(s);
                        menuVisible = !(sl == "0" || sl == "false");
                    }
                }
                std::string caption = ctrl.controlName;
                auto capIt = ctrl.properties.find("Caption");
                if (capIt != ctrl.properties.end() && capIt->second.type == FrmValueType::String) {
                    std::string raw = capIt->second.rawText;
                    if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"') {
                        caption = raw.substr(1, raw.size() - 2);
                    }
                }

                if (ctrl.children.empty()) {
                    if (menuVisible) {
                        c_.emitLine("AppendMenuW(hMenuBar, MF_STRING, " + std::to_string(menuId) + ", L\"" + escapeWideCString(caption) + "\");");
                        anyVisibleMenu = true;
                    }
                    menuId++;
                } else {
                    // Fix 092a (C2374): 同 cgen_form_menu.cpp —— 菜单控件数组要带 Index,
                    // 否则同名的多枚弹出菜单在同一函数里重复定义。
                    std::string popupVar = "hPopup_" + cIdent(ctrl.controlName);
                    if (ctrl.index >= 0) popupVar += "_" + std::to_string(ctrl.index);
                    c_.emitLine("HMENU " + popupVar + " = CreatePopupMenu();");

                    for (const auto& child : ctrl.children) {
                        emitMenuItem(popupVar, child, menuId);
                    }

                    // 顶层弹出菜单按设计器槽位注册; PopupMenu 与跨窗体菜单代理
                    // 都靠它拿 HMENU, 从而不受可见菜单在菜单栏里的实际位置影响。
                    c_.emitLine("vb6_MenuRegisterPopup((void*)hwnd, " + std::to_string(topMenuPos)
                              + ", (void*)" + popupVar + ");");
                    /* 账 #305 第68刀: VB6 顶层菜单自身的 Click (如 menuFile_Click) 在菜单展开前
                       触发，用来动态重建子菜单(打开 -> .node 文件列表)。Windows 对应
                       WM_INITMENUPOPUP；此处按 (hwnd, popup HMENU) 注册回调，WndProc 转发。 */
                    if (ctrl.index < 0) {
                        Symbol* mnuClickSym = symTab_.lookupModule(ctrl.controlName + "_Click");
                        if (mnuClickSym && (mnuClickSym->kind == SymbolKind::Sub
                                || mnuClickSym->kind == SymbolKind::Function)) {
                            std::string mnuClickFn = eventHandlerFn(ctrl.controlName, "_Click");
                            c_.emitLine("{ extern void " + mnuClickFn + "(void); vb6_MenuRegisterInitCallback((void*)hwnd, (void*)"
                                      + popupVar + ", (void*)" + mnuClickFn + "); }");
                        }
                    }
                    if (menuVisible) {
                        c_.emitLine("AppendMenuW(hMenuBar, MF_POPUP, (UINT_PTR)" + popupVar + ", L\"" + escapeWideCString(caption) + "\");");
                        anyVisibleMenu = true;
                    }
                }
                topMenuPos++;
            }

            // VB6 中 Visible=False 的顶层菜单不进菜单栏; 若全部隐藏, 连空菜单栏也不装
            // (否则窗口仍会多出一条菜单栏高度)。
            if (anyVisibleMenu) {
                c_.emitLine("SetMenu((HWND)hwnd, hMenuBar);");
                /* 账 #305 第68刀: 设计期菜单控件数组 (如 itemOpen(0)) 必须把元素登记进
                   vb6_CtrlArr，否则 UBound=-1/0 错乱、Load itemOpen(i) 找不到模板、Unload 无项可删。
                   槽位存菜单 proxy 令牌 (hMenuBar + baseId + index)，由 CtrlArr_Load/Unload
                   在运行期动态追加/删除同父弹出菜单中的项。 */
                {
                    std::unordered_set<std::string> initMenuArrays;
                    std::function<void(const FrmControl&)> initMenuArr =
                        [&](const FrmControl& mc) {
                        std::string mLower = Symbol::toLower(mc.controlName);
                        std::string mCap = mc.controlName;
                        auto mcCapIt = mc.properties.find("Caption");
                        if (mcCapIt != mc.properties.end() && mcCapIt->second.type == FrmValueType::String) {
                            std::string raw = mcCapIt->second.rawText;
                            if (raw.size() >= 2 && raw.front() == '"' && raw.back() == '"')
                                mCap = raw.substr(1, raw.size() - 2);
                        }
                        if (mc.index >= 0 && mCap != "-" && knownControlArrays_.count(mLower)) {
                            bool haveBase = false;
                            int baseId = 0;
                            auto itBase = knownMenuArrayBaseIds_.find(mLower);
                            if (itBase != knownMenuArrayBaseIds_.end()) {
                                baseId = itBase->second;
                                haveBase = true;
                            } else {
                                auto itId = knownMenuIds_.find(mLower);
                                if (itId != knownMenuIds_.end()) {
                                    baseId = itId->second;
                                    haveBase = true;
                                }
                            }
                            if (haveBase) {
                                int logicalBaseId = baseId;
                                auto itLogB = knownMenuArrayLogicalBaseIds_.find(mLower);
                                if (itLogB != knownMenuArrayLogicalBaseIds_.end())
                                    logicalBaseId = itLogB->second;
                                if (initMenuArrays.insert(mLower).second) {
                                    c_.emitLine("vb6_CtrlArr_Init(&vb6_arr_" + cIdent(mc.controlName) + ");");
                                }
                                /* 逻辑命名空间 -> 设计期真实静态 ID 的别名；令牌按逻辑 ID 存，
                                   之后读/写 Caption 与动态 Load 都在同一逻辑命名空间扩展。 */
                                c_.emitLine("vb6_MenuRegisterAlias((void*)hMenuBar, "
                                          + std::to_string(logicalBaseId + mc.index) + ", "
                                          + std::to_string(baseId + mc.index) + ");");
                                c_.emitLine("vb6_CtrlArr_SetAt(&vb6_arr_" + cIdent(mc.controlName) + ", "
                                          + std::to_string(mc.index) + ", vb6_MenuProxyMake((void*)hMenuBar, "
                                          + std::to_string(logicalBaseId + mc.index) + "));");
                            }
                        }
                        for (const auto& ch : mc.children) initMenuArr(ch);
                    };
                    for (const auto& ctrl : frmDesc.formControl.children) {
                        if (ctrl.controlType == FrmControlType::Menu) initMenuArr(ctrl);
                    }
                }
            } else {
                c_.emitLine("DestroyMenu(hMenuBar);");
            }
            c_.emitBlank();
        }
    }

    // 设计期 ImageList 关联：TreeView.ImageList / Toolbar.ImageList / ListView.SmallIcons/Icons。
    // 必须放在**所有控件创建完之后**：容器子控件（如 frmJCDA 的 TreeView1）由本文件
    // 下面的容器创建循环才 emit 出来，放在 cgen_form_ctrl_style_apply.inc 末尾会提前
    // 发到尚未创建的窗口（HANDLE 为 NULL，静默失败），TreeView 节点因此无图标。
    {
        std::map<std::string, std::string> ilSlotByName;
        std::function<void(const FrmControl&)> collectIl = [&](const FrmControl& c) {
            if (c.controlType == FrmControlType::ImageList)
                ilSlotByName[Symbol::toLower(c.controlName)] = cIdent(c.controlName);
            for (const auto& ch : c.children) collectIl(ch);
        };
        collectIl(frmDesc.formControl);
        auto strPropRaw = [&](const FrmControl& c, const char* key) -> std::string {
            auto it = c3FindProp(c.properties, key);
            if (it == c.properties.end()) return std::string();
            std::string s = it->second.rawText;
            if (s.size() >= 2 && s.front() == '"' && s.back() == '"')
                s = s.substr(1, s.size() - 2);
            return s;
        };
        auto ctrlHwndVar = [&](const FrmControl& c) -> std::string {
            std::string lo = c.controlName;
            std::transform(lo.begin(), lo.end(), lo.begin(), ::tolower);
            if (knownControlArrays_.count(lo)) {
                return "vb6_CtrlArr_GetAt(&vb6_arr_" + cIdent(c.controlName) + ", "
                     + std::to_string(c.index >= 0 ? c.index : 0) + ")";
            }
            return "vb6_hwnd_" + cIdent(c.controlName);
        };
        std::function<void(const FrmControl&)> emitIlBind = [&](const FrmControl& c) {
            if (c.controlType == FrmControlType::ImageCombo) {
                // ImageCombo.ImageList 存的是槽指针 (画图标/按 key 解析都要用 vtbl+key 表),
                // 不是裸 HIMAGELIST —— 传 vb6_com_<名> 实例指针。
                std::string il = strPropRaw(c, "ImageList");
                if (!il.empty()) {
                    auto it = ilSlotByName.find(Symbol::toLower(il));
                    if (it != ilSlotByName.end()) {
                        c_.emitLine("vb6_ImageCombo_SetImageList((void*)" + ctrlHwndVar(c)
                                  + ", (void*)vb6_com_" + it->second + ");");
                    }
                }
            }
            if (c.controlType == FrmControlType::TreeView ||
                c.controlType == FrmControlType::Toolbar ||
                c.controlType == FrmControlType::ListView) {
                auto bindOne = [&](const char* propKey, const char* callPrefix, const char* tail) {
                    std::string il = strPropRaw(c, propKey);
                    if (il.empty()) return;
                    auto it = ilSlotByName.find(Symbol::toLower(il));
                    if (it == ilSlotByName.end()) return;
                    c_.emitLine(std::string(callPrefix) + "((void*)" + ctrlHwndVar(c)
                              + ", vb6_GetImageListHandle((void*)vb6_com_" + it->second + ")"
                              + tail + ");");
                };
                if (c.controlType == FrmControlType::TreeView) {
                    bindOne("ImageList", "vb6_TreeView_SetImageList", "");
                } else if (c.controlType == FrmControlType::Toolbar) {
                    bindOne("ImageList", "vb6_Toolbar_SetImageList", "");
                } else {
                    bindOne("SmallIcons", "vb6_ListView_SetImageList", ", 1");
                    bindOne("Icons", "vb6_ListView_SetImageList", ", 0");
                    bindOne("ColumnHeaderIcons", "vb6_ListView_SetImageList", ", 2");
                }
            }
            for (const auto& ch : c.children) emitIlBind(ch);
        };
        for (const auto& c : frmDesc.formControl.children) emitIlBind(c);
    }

    c_.emitLine("vb6_DeclZOrderEnd();");
    c_.emitLine("vb6_formLoading_" + cIdent(formName) + " = 0;  /* allow events after form init */");
    if (formTreeHasEventLoadingUsers(frmDesc.formControl)) {
        c_.emitLine("vb6_Form_SetLoading((void*)hwnd, 0);  /* 建控件结束：运行期赋值才派发事件 */");
    }
    c_.dedent();
    c_.emitLine("}");  // CreateControls
    c_.emitBlank();
