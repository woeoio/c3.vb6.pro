// cgen_expr_call_builtin_fixup.inc - visit(IndexOrCallExpr&) 函数体片段：内置函数调用点修正（UBound/LBound、字符串/日期/财务函数、实参个数）
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 2861~3250 行，逐行未改。

    // Fix <vbeclipse> (2026-10-06): LoadRes* 实参统一按 VB6 Variant 形包装。
    // RTL 签名是 (vb6_VARIANT, ...) (VB6 里三函数的实参本就是 Variant: 数字 id 与
    // 字符串资源名都合法 —— 实测语料两边都有, cAesCBC 的 LoadResData("AES.CBC",
    // "JSCRIPT") 与 modResources 的 LoadResPicture(102, 0))。不包装的话字符串形
    // 会把 BSTR 截断进 int32 形参 (Fix 090bz 时代起就是坏的)。包一层
    // vb6_VariantFromValue: 整数字面量 → VT_I4, BSTR 表达式 → VT_BSTR, Long 变量
    // → VT_I4, RTL 按 vt 分派按名/按 id 查资源。
    if (callee == "vb6_LoadResString" || callee == "vb6_LoadResData"
        || callee == "vb6_LoadResPicture") {
        std::string joinedRes;
        for (size_t iRes = 0; iRes < args.size(); iRes++) {
            if (iRes) joinedRes += ", ";
            joinedRes += "vb6_VariantFromValue(" + args[iRes] + ")";
        }
        argList = joinedRes;
        args.clear();
    }

    // 账 #305 第四百四刀: 补齐 ScaleX/ScaleY 的 VB6 可选 from/to 实参。
    // VB6 `object.ScaleX(length, [scaleFrom], [scaleTo])` —— scaleFrom/scaleTo 省略时有默认;
    // 第四百二十刀修正: 省略 scaleFrom 时 VB6 的默认是 **HIMETRIC(8)**，不是 twips(1)。
    // 权威据: MS "Converting Scales" —— "If fromScale is omitted, the scale mode for value
    // is HIMETRIC"，且原文示例正是 `Form1.ScaleX(MyPic.Picture.Width)`（Picture.Width 是
    // HIMETRIC）。McListBox.ctl:2198 的 `ScaleX(mPicture.Width)` 因此必须按 HIMETRIC 换算，
    // 旧档 from=1 把 423(HIMETRIC,=16px) 当 423 缇(=35px) → 图标尺寸算大 → 居中公式把 X 推到
    // 负值 → DrawIconEx 画到可视区外 → 盘符图标不可见。to 仍按控件常见档 pixels(3)。
    // RTL 侧 vb6_UserControl_ScaleX/Y 是**三参** _Generic 宏; McListBox.ctl 的
    // `picWidth = ScaleX(mPicture.Width)`(:2198/2199) 裸写只给 1 参, 落通用调用点发成
    // `vb6_UserControl_ScaleX(<x>)` → C4003(宏参数太少)+C2059。只在缺省时补, 已显式给的
    // from/to 原样保留。命中判定: callee 以 ScaleX/ScaleY 结尾 (覆盖 vb6_UserControl_ScaleX/Y
    // 与窗体 vb6_Form_ScaleX 等)。刻意**不写** vb6_ScaleUnitX/Y 的字面名 —— 那是
    // check_rtl_proto_arity 认定的单一名 (NAME-COPIED 禁在 cgen 里再抄), 且其调用点已自备三参。
    if (callee.size() >= 6
        && (callee.compare(callee.size() - 6, 6, "ScaleX") == 0
            || callee.compare(callee.size() - 6, 6, "ScaleY") == 0)
        && args.size() < 3) {
        std::string s0 = args.size() > 0 ? args[0] : std::string("0");
        std::string s1 = args.size() > 1 ? args[1] : std::string("8");
        // b995: Printer.ScaleX/ScaleY omitted toScale = Printer.ScaleMode (1 twips)
        // (VB6: if toscale is omitted, the ScaleMode of the object is assumed).
        const bool prnScale = callee.compare(0, 17, "vb6_Printer_Scale") == 0;
        std::string s2 = args.size() > 2 ? args[2] : (prnScale ? std::string("1") : std::string("3"));
        argList = s0 + ", " + s1 + ", " + s2;
        args.clear();
    }


    // Fix <vbeclipse>: `Load <控件数组>(i)` / `Unload <控件数组>(i)` 发码接入。
    // 控件数组元素的表达式路发的是 `vb6_CtrlArr_GetAt(&vb6_arr_<名>, <idx>)`
    // (cgen_util_ctrl.cpp / cgen_expr_member_precheck.inc 的同一出口)，于是
    // `Load cmdBtn(3)` 落到 {"load","vb6_LoadForm"} 那一行后发成
    // `vb6_LoadForm(默认属性读数)` —— 对 NULL 句柄读 Caption 再拿去 Load 窗体,
    // 控件根本没被创建 (vb6_CtrlArr_Load 全仓零调用者, 2026-10-05 实测发码)。
    // 这里按 args[0] 里的 GetAt 形状拦下, 改发 vb6_CtrlArr_Load/Unload。
    // 仅认 `vb6_CtrlArr_GetAt(&vb6_arr_<名>, <idx>)` 这一个形状 (菜单数组没有
    // 这个出口, Load/Unload 对菜单数组本来也不适用); 普通窗体 `Load FrmX`
    // 不含该形状, 原样落回 vb6_LoadForm。父窗口: 窗体模块用本窗体句柄;
    // UserControl 模块用容器句柄; 都不是才给 NULL。
    // CS Internet Tools PRO.bas: `Load f` with `f As Variant` (Form object held in a
    // Variant, EnsureLoad(ByRef f As Variant)): (*f) is a vb6_VARIANT struct, not HWND.
    if (callee == "vb6_LoadForm" && args.size() == 1 && args[0].compare(0, 2, "(*") == 0) {
        args[0] = "NULL";
        argList = "NULL";
    }
    if ((callee == "vb6_LoadForm" || callee == "vb6_UnloadForm") && args.size() == 1) {
        static const std::string kGetAtArr224 = "vb6_CtrlArr_GetAt(&vb6_arr_";
        size_t getAtPos224 = args[0].find(kGetAtArr224);
        if (getAtPos224 != std::string::npos) {
            size_t nameB224 = getAtPos224 + kGetAtArr224.size();
            size_t comma224 = args[0].find(',', nameB224);
            size_t open224 = args[0].find("GetAt(", getAtPos224);
            if (comma224 != std::string::npos && open224 != std::string::npos) {
                std::string arrName224 = args[0].substr(nameB224, comma224 - nameB224);
                // 从 GetAt 的 '(' 起配对括号, 取出完整第二实参 (下标可能本身是表达式)
                int depth224 = 0;
                size_t close224 = std::string::npos;
                for (size_t i224 = open224 + 5; i224 < args[0].size(); ++i224) {
                    char ch224 = args[0][i224];
                    if (ch224 == '(') depth224++;
                    else if (ch224 == ')' && --depth224 == 0) { close224 = i224; break; }
                }
                if (close224 != std::string::npos) {
                    std::string getAtArgs224 = args[0].substr(open224 + 6, close224 - (open224 + 6));
                    size_t idxComma224 = getAtArgs224.find(',');
                    std::string idxArg224 = (idxComma224 != std::string::npos)
                        ? getAtArgs224.substr(idxComma224 + 1) : "0";
                    while (!idxArg224.empty() && (idxArg224.front() == ' ' || idxArg224.front() == '\t')) idxArg224.erase(idxArg224.begin());
                    while (!idxArg224.empty() && (idxArg224.back() == ' ' || idxArg224.back() == '\t')) idxArg224.pop_back();
                    if (callee == "vb6_LoadForm") {
                        std::string parent224 = "NULL";
                        std::string formOrig224 = knownFormName_;
                        if (isFormModule_ && !knownFormName_.empty()) {
                            auto itF224 = knownFormControlOriginalNames_.find(knownFormName_);
                            if (itF224 != knownFormControlOriginalNames_.end())
                                formOrig224 = itF224->second;
                            parent224 = "(void*)vb6_hwnd_" + cIdent(formOrig224);
                        } else if (isDesignerModule_) {
                            // .ctl/.pag 设计面没有 emitFormFramework 的窗体框架：本模块标识符
                            // 取 moduleName_（UC 的 VB_Name），才能对上 emitDesignerControlDecls
                            // 补发的 vb6_form_uc_ctrl_load_<UC>_<控件> 加载器；此前留空 ⇒ 发成
                            // vb6_form_uc_ctrl_load__<控件> ⇒ LNK2019 (PhotoDemon pdCanvas.cmdRecent)。
                            formOrig224 = moduleName_;
                            parent224 = "(void*)vb6_UserControl_ContainerHwnd";
                        }
                        // 工程内 UserControl 的控件数组: 走每个数组专属的加载器
                        // (HostCreate + 设计属性包 ReadProps + 事件子类)，普通控件的
                        // 数组仍走通用 vb6_CtrlArr_Load 复制同 class 子窗。
                        auto itUcArr224 = knownUserControlCtrlVars_.find(Symbol::toLower(arrName224));
                        if (itUcArr224 != knownUserControlCtrlVars_.end()) {
                            std::string ctrlOrig224 = arrName224;
                            auto itCn224 = knownFormControlOriginalNames_.find(Symbol::toLower(arrName224));
                            if (itCn224 != knownFormControlOriginalNames_.end())
                                ctrlOrig224 = itCn224->second;
                            callee = "vb6_form_uc_ctrl_load_" + cIdent(formOrig224)
                                   + "_" + cIdent(ctrlOrig224);
                            // b911: .ctl 设计面的加载器是逐实例表，需要 me 选表。
                            argList = (isDesignerModule_ ? std::string("(void*)me, ") : std::string())
                                    + idxArg224 + ", " + parent224
                                    + ", (void*)GetModuleHandleW(NULL)";
                        } else {
                            callee = "vb6_CtrlArr_Load";
                            argList = "&vb6_arr_" + arrName224 + ", " + idxArg224
                                    + ", " + parent224 + ", (void*)GetModuleHandleW(NULL)";
                        }
                    } else {
                        callee = "vb6_CtrlArr_Unload";
                        argList = "&vb6_arr_" + arrName224 + ", " + idxArg224;
                    }
                    args.clear();
                }
            }
        }
    }

    // b852: UDT 内联定长数组成员（C 字段是裸数组，不是 SafeArray1D*）的
    // UBound/LBound —— 维号是编译期常量且落在声明秩内时直接折成声明上下界。
    // 以前把裸数组地址交给 vb6_UBound，函数按 SafeArray1D 读首字段 ⇒
    // vb6_SaIsUninit 当场抛错误 9（KafraDesk cSubclass.Class_Initialize 的
    // `For i = ARRAY_LB To UBound(.Buf)` 启动即死）。
    // 只认常量维号（缺省 = 1）；动态/变量维号与越界维号保持原路，不猜。
    if ((callee == "vb6_UBound" || callee == "vb6_LBound")
        && node.positional.size() >= 1 && node.positional.size() <= 2
        && node.positional[0]) {
        const ASTNode* argAst852 = node.positional[0].get();
        // 兼容 `UBound(m.Buf())` 这种空括号整体引用：剥出成员访问本身。
        if (argAst852->kind == ASTNodeKind::IndexOrCallExpr) {
            auto& call852 = static_cast<const IndexOrCallExpr&>(*argAst852);
            if (call852.positional.empty() && call852.callee
                && (call852.callee->kind == ASTNodeKind::MemberAccessExpr
                    || call852.callee->kind == ASTNodeKind::WithMemberExpr)) {
                argAst852 = call852.callee.get();
            }
        }
        std::string ownerUdt852, memName852;
        if (argAst852->kind == ASTNodeKind::WithMemberExpr) {
            if (!withObjectInfoStack_.empty() && !withObjectVars_.empty()
                && withObjectInfoStack_.back().kind == WithObjKind::Unknown) {
                auto itW = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
                if (itW != knownUdtVars_.end()) ownerUdt852 = itW->second;
            }
            memName852 = static_cast<const WithMemberExpr&>(*argAst852).memberName;
        } else if (argAst852->kind == ASTNodeKind::MemberAccessExpr) {
            auto& ma852 = static_cast<const MemberAccessExpr&>(*argAst852);
            if (ma852.object) ownerUdt852 = inferUdtTypeOfExpr(*ma852.object);
            memName852 = ma852.memberName;
        }
        const std::string kUdtPrefix852 = "vb6_type_";
        if (ownerUdt852.size() > kUdtPrefix852.size()
            && ownerUdt852.compare(0, kUdtPrefix852.size(), kUdtPrefix852) == 0
            && !memName852.empty()) {
            Symbol* udtSym852 = lookupTypeSymbol(ownerUdt852.substr(kUdtPrefix852.size()));
            if (udtSym852 && udtSym852->kind == SymbolKind::UserDefinedType) {
                const std::string memLower852 = Symbol::toLower(memName852);
                for (const auto& mi852 : udtSym852->udtMembers) {
                    if (Symbol::toLower(mi852.name) != memLower852) continue;
                    if (mi852.arraySize <= 0 || mi852.fixedLBounds.empty()
                        || mi852.fixedLBounds.size() != mi852.fixedUBounds.size()) break;
                    int64_t dim852 = 1;
                    if (node.positional.size() == 2) {
                        if (!tryEvalConstInt(node.positional[1].get(), dim852)) break;
                    }
                    if (dim852 < 1 || dim852 > (int64_t)mi852.fixedUBounds.size()) break;
                    const int64_t bound852 = (callee == "vb6_UBound")
                        ? mi852.fixedUBounds[(size_t)dim852 - 1]
                        : mi852.fixedLBounds[(size_t)dim852 - 1];
                    lastExpr_ = std::to_string(bound852)
                        + (callee == "vb6_UBound"
                           ? "  /* udt fixed array UBound */"
                           : "  /* udt fixed array LBound */");
                    return;
                }
            }
        }
    }

    if (callee == "vb6_UBound" || callee == "vb6_LBound") {

        // P14.1.5: Check if first arg is a ParamArray parameter

        bool firstArgIsPA = false;

        if (node.positional.size() >= 1 && currentProc_) {

            auto& firstArg = node.positional[0];

            if (firstArg->kind == ASTNodeKind::IdentifierExpr) {

                std::string argLower = static_cast<IdentifierExpr&>(*firstArg).name;

                std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);

                for (auto& p : currentProc_->P().params) {

                    if (p.isParamArray) {

                        std::string pLower = p.name;

                        std::transform(pLower.begin(), pLower.end(), pLower.begin(), ::tolower);

                        if (pLower == argLower) {

                            firstArgIsPA = true;

                            break;

                        }

                    }

                }

            }

        }



        if (firstArgIsPA) {

            // ParamArray: UBound(args) -> vb6_PA_UBound(args), LBound(args) -> vb6_PA_LBound(args)

            if (callee == "vb6_UBound") {

                callee = "vb6_PA_UBound";

            } else {

                callee = "vb6_PA_LBound";

            }

            // argList should be just the PA variable name (no dimension param)

            if (args.size() == 1) {

                argList = args[0];

            }

        } else {

            // Fix 090n: UBound/LBound 首参若是 Variant 数组表达式 (Variant 变量 /
            // UDT 的 As Variant 字段如 vb6_ret_X.BufferArray), 需提取 SafeArray1D*:
            // RTL 签名 vb6_UBound(vb6_SafeArray1D*, ...), 直接传 VARIANT → C2440
            // (cZipArchive pvVfsCreate: UBound(pvVfsCreate.BufferArray, 1)).
            // <vbeclipse>: 同一条边界 —— 首参若是"已经返回载体"的内置调用
            // (`UBound(Split(s, ","))`) 再包一层就是 C2440, 用 carrier 判定跳过。
            if (!args.empty() && node.positional.size() >= 1
                && !isSafeArrayCarrier(args[0])) {
                // P2 (A5): 问句是「首参的 C 值是不是整只槽」—— 提取函数
                // vb6_VariantToSafeArray1D 只收 vb6_VARIANT; 数组本体 (Variant() 返回 /
                // Array/Split/Filter 的载体) 不是槽, 由 isVariantSlot 的 !isArr 那一半排除。
                if (isVariantSlot(args[0], node.positional[0].get())) {
                    args[0] = "vb6_VariantToSafeArray1D(&" + args[0] + ")";
                }
            }

            if (args.size() == 1) {

                // 缺省维度参数, 补1

                argList += ", 1";

            }

            // 检查是否为ND数组, 需要用ND版本

            // Bug #1 fix: 两种检测方式:
            // 1) arrayDimCounts_中有记录且维度>1 (适用于Dim声明的ND数组)
            // 2) dimension参数值>1 (适用于ByRef参数, 声明时维度未知但调用时指定)

            bool useND = false;

            if (node.positional.size() >= 1) {

                auto& firstArg = node.positional[0];

                std::string arrLower;

                if (firstArg->kind == ASTNodeKind::IdentifierExpr) {

                    arrLower = static_cast<IdentifierExpr&>(*firstArg).name;

                    std::transform(arrLower.begin(), arrLower.end(), arrLower.begin(), ::tolower);

                }

                auto itDc = arrayDimCounts_.find(arrLower);

                if (itDc != arrayDimCounts_.end() && itDc->second > 1) {

                    useND = true;

                }

                // Bug #1 fix: 如果dimension参数值>1, 也使用ND版本

                // dimension参数是第二个参数 (index 1 in args, after the array arg)

                if (!useND && args.size() >= 2) {

                    // args[1] 是 dimension 参数的C表达式, 检查是否是常量>1

                    const std::string& dimExpr = args[1];

                    // 尝试解析为整数常量

                    try {

                        int dimVal = std::stoi(dimExpr);

                        if (dimVal > 1) {

                            useND = true;

                        }

                    } catch (...) {

                        // 非常量表达式, 无法确定; 不启用ND

                    }

                }

                // Bug #1 fix (082h): 第三种检测 - 同一过程中已有UBound(arr,N>1)使用ND版本

                // 例如: UBound(uVectors, 2) 用了ND版本, 则 UBound(uVectors, 1) 也应使用ND版本

                if (!useND && knownNDArraysInProc_.count(arrLower)) {

                    useND = true;

                }

                // 账 #611 第346刀: **Variant 槽**作首参时, 秩是**运行期**属性 ——
                // 同一枚 ByRef Variant 形参这一趟装 1D, 下一趟可能装 2D。上面 #2 (按
                // 调用点上写的维度常量) 与 #3 (按同一过程里别的调用登记的名字) 这两条
                // 都是「按名字猜秩」, 对槽不成立: ND 版会把 1D 描述符当
                // vb6_SafeArrayND 读 —— 1D 的 uBound 正好落在 ND 的
                // bounds[0].cElements 上, 于是 UBound 交回 lBound+uBound-1
                // (实测 Array("admin","auditor"): 1D uBound=1 ⇒ ND 算 0+1-1=0 ⇒
                //  循环只走一枚; JSonFast #7 的 roles 只输出 "admin")。
                // vb6_UBound/vb6_LBound 本身自带秩判别 (vb6_SaIs1D → 1D 字段, 否则
                // 按 ND 的 dimCount 2..16 走 UBoundND/LBoundND), 所以槽这一档一律走
                // 派发型。静态 Dim 声明 (#1) 仍然可信, 不在本条覆盖范围内。
                if (useND && node.positional.size() >= 1 && node.positional[0]
                    && isVariantSlot(args.empty() ? std::string() : args[0],
                                     node.positional[0].get())) {

                    useND = false;

                }

                if (useND) {

                    // 注册到过程内ND数组集合, 后续 UBound(arr,1) 也会用ND版本

                    if (!arrLower.empty()) {

                        knownNDArraysInProc_.insert(arrLower);

                    }

                    // ND数组 -> 使用vb6_UBoundND/vb6_LBoundND

                    if (callee == "vb6_UBound") {

                        callee = "vb6_UBoundND";

                    } else {

                        callee = "vb6_LBoundND";

                    }

                    // ND版本需要(vb6_SafeArrayND*)转换第一个参数

                    // argList格式是 "arrExpr, dimExpr", 需要改为 "(vb6_SafeArrayND*)(arrExpr), dimExpr"

                    if (args.size() >= 2) {

                        argList = "(vb6_SafeArrayND*)(" + args[0] + "), " + args[1];

                    } else if (args.size() == 1) {

                        argList = "(vb6_SafeArrayND*)(" + args[0] + "), 1";

                    }

                }

            }

        }

    }    // InStr: VB6允许2参数形式 InStr(string1, string2)
    // RTL: vb6_InStr(start, haystack, needle) → 2参数时补start=1
    if (callee == "vb6_InStr" || callee == "vb6_InStrB") {
        if (args.size() == 2) {
            argList = "1, " + argList;
        }
    }

    // <vbeclipse>: VB6 里 InStr/InStrRev/StrComp/Replace/Split/Filter 的 compare 形
    // **缺省值不是常量 0, 而是本模块的 Option Compare**。下面那张表里写 "%cmp%" 的档
    // 统一由这个串填 (旧写法一律硬编码 0 ⇒ Option Compare Text 模块里省略 compare 的
    // 内置函数仍按二进制比, 与同模块的 `=` 判定互相矛盾)。
    const std::string cmpDefault = optionCompareText_ ? "1" : "0";


    // ==== 账 #305 §B153 = 第四十一刀: 「内置出口省略实参时补哪一档」收成这一张表 ====
    // 旧世界里这件事有 28 位主人 (一枚内置函数一段 `if (callee == "vb6_X") { ... argList += ", 1"; }`),
    // 而它的**答案住在 VB6 的形参表 + RTL 的 C 声明里** —— 两份从不汇合。一行 = 一枚 RTL 出口:
    //   slots[i]  = 第 i 档的 VB6 缺省实参, **按 RTL 声明的绝对槽位编号** (0 起)
    //   nullptr   = 这一档 VB6 里必填, 没有缺省答案 —— 缺省链在此**停住**:
    //               少写的实参原样交给 cl, 由 C2198 响亮报错。旧写法里有两枚 nullptr 是
    //               要拼进 std::string 的 (kInputBoxDefaults[0] + `for (i = args.size(); ...)`),
    //               0 参 InputBox 那形当场是 UB —— 停住比补一个假答案诚实。
    //   "%cmp%"   = 唯一的非字面档: VB6 里 InStr/InStrRev/StrComp/Replace/Split/Filter 的 compare
    //               缺省不是常量 0, 而是**本模块的 Option Compare** (旧写法硬编码 0 ⇒ Text 模块里
    //               省略 compare 的内置函数与同模块的 `=` 判定互相矛盾, 这条口径原样搬过来)。
    //   intoArgs  = 缺档同时写进 args —— 这六枚下游有「按 args 重建 argList」的消费点
    //               (conv_numeric / conv_output; Format 那一格的注释就是同一课, 见下), 只补
    //               argList 会被抹掉。
    //   Mid/MidB 的省略 length 补 **-1 哨兵** (RTL 按"取到结尾"处理) 而不是 0 —— 0 是字面
    //               长度 0, 曾让 czUI 的 HexToColor("#243447") 解析成纯黑、整个 demo 颜色全错。
    // 语义侧 calleeParams 对 builtin 标的 isOptional 今天仍被通用 padding 的 !calleeIsBuiltin
    // 挡在外面 (RTL 的 C 过程不收 _has_ 尾巴), 所以补档只发生在这一个地方; 那张表与本表的
    // 逐名对账 (槽数 = RTL 声明的形参数、可选尾巴 = 本表非 nullptr 的档) 由第 55 道哨兵
    // scripts/check_builtin_opt_defaults.ps1 钉住, 新增一形硬编码补档会红。
    struct BuiltinOptDefault {
        const char* callee;
        const char* const* slots;
        size_t nslots;
        bool intoArgs;
        const char* const* names;   // 每档的 VB 名 (只给登记了的那一族吃 named 实参; nullptr = 不吃)
    };
    static const char* const kOD_Split[]       = { nullptr, "NULL", "-1", "%cmp%" };
    // §11.246: Join 的 delimiter 是 Variant —— 省略时交 vb6_VariantMissing()（VarType 为 vbError
    // / DISP_E_PARAMNOTFOUND），RTL 据此按“一个空格”处理；给 NULL 会被当成 Null 实参 ⇒ 94。
    static const char* const kOD_Join[]        = { nullptr, "vb6_VariantMissing()" };
    static const char* const kOD_Filter[]      = { nullptr, nullptr, "-1", "%cmp%" };
    static const char* const kOD_Replace[]     = { nullptr, nullptr, nullptr, "1", "-1", "%cmp%" };
    static const char* const kNames_Replace[]  = { "expression", "find", "replacewith", "start", "count", "compare" };
    static const char* const kOD_InStrRev[]    = { nullptr, nullptr, "-1", "%cmp%" };
    static const char* const kOD_StrComp[]     = { nullptr, nullptr, "%cmp%" };
    static const char* const kOD_DateDiff[]    = { nullptr, nullptr, nullptr, "1", "1" };
    static const char* const kOD_DatePart[]    = { nullptr, nullptr, "1", "1" };
    static const char* const kOD_Weekday[]     = { nullptr, "1" };
    static const char* const kOD_FormatDT[]    = { nullptr, "0" };
    static const char* const kOD_Round[]       = { nullptr, "0" };
    static const char* const kOD_Shell[]       = { nullptr, "2" };
    static const char* const kOD_AppActivate[] = { nullptr, "0" };
    // C30-9: VB6 `SendKeys keys$[, wait]` —— wait 是 Optional，缺省 False。
    // 真实例程实测（ADO+DataGrid 数据库全操作，5 窗体）：`SendKeys "{Home}+{End}"`
    // 单参调用被直发进 2 参的 RTL 出口 ⇒ **cl C2198 参数太少**，整份工程编不过
    // （同一工程共 20 处，占全部错误的 20/25）。
    static const char* const kOD_SendKeys[]    = { nullptr, "0" };
    static const char* const kOD_GetSetting[]  = { nullptr, nullptr, nullptr, "vb6_BSTR_Empty()" };
    static const char* const kOD_InputBox[]    = { nullptr, "vb6_BSTR_Empty()", "vb6_BSTR_Empty()",
                                                   "0", "0", "vb6_BSTR_Empty()", "0" };
    static const char* const kOD_NPer[]        = { nullptr, nullptr, nullptr, "0", "0" };
    static const char* const kOD_IRR[]         = { nullptr, "0.1" };
    static const char* const kOD_Dir[]         = { "NULL", "0" };
    static const char* const kOD_CurDir[]      = { "NULL" };
    // VB6 `FileAttr(filenumber[, returntype])` —— returntype 缺省 = 1 (vbFileSystem，
    // 返回打开模式)。RTL 出口是 2 参固定签名 vb6_FileAttr(int32_t,int32_t)，
    // 单参调用直发则 cl C2198「参数太少」(vbman-demo 的 ZipArchive\vbzip 就死在这)。
    static const char* const kOD_FileAttr[]    = { nullptr, "1" };
    static const char* const kOD_LoadPicEx[]   = { "NULL" };
static const char* const kOD_Rnd[]         = { "0" };        // VB6 无参 Rnd = 取下一个数
static const char* const kOD_Randomize[]   = { "0.0" };
    // C3-SENTINEL(m3-builtin-opt-defaults): 日期名家族的第二/第三档是 Optional ——
    // VB6 签名 `MonthName(month[, abbreviate])` / `WeekdayName(weekday[, abbreviate[, firstdayofweek]])`。
    // RTL 出口是 2/3 参的固定 C 签名 (vb6rtl_builtin.h:528-529), 省略档不补 ⇒
    // `vb6_MonthName(Month(Now))` 1 实参进 2 形参 = cl C2198 整份 TU 编不过
    // (PhotoDemon 7 处: ScreenCapture.bas / Plugin_EZTwain.bas / pdClipboardMain.cls)。
    // 省略档取值 = VB6 缺省: abbreviate=False(0); firstDayOfWeek=vbSunday(1)。
    // 第一档 (month/weekday) 是必填档 (nullptr) —— 缺了就停住, 让 cl 的 C2198 说话。
    static const char* const kOD_MonthName[]   = { nullptr, "0" };
    static const char* const kOD_WeekdayName[] = { nullptr, "0", "1" };
// 账 #439 (§B212): 位 3 = **UseParentheses**，默认是 **False(0)**，**不是 -1**。
//   ⚠ 这一格原先和另外两位一样填 "-1"，于是「**省略**」与「**显式写 True**」在 C 侧**同码**
//   （VB6 的 True 恒为 -1）⇒ RTL 收到 -1 分不清是「省略、走默认」还是「要括号」。
//     按 -1 走默认 ⇒ 显式 True 被吃掉（实测 FormatNumber(-1234.5678,2,True,True) 交 -1,234.57，
//     运行期交 (1,234.57)）；按 -1 当真 ⇒ **省略档**全部变括号 = 把绝大多数正常调用一起改坏。
//   位 1/2/4 的默认（NumDigits=-1、IncludeLeadingDigits=True、GroupDigits=True）都还是 -1。
    static const char* const kOD_Mid[]         = { nullptr, nullptr, "VB6_MID_LEN_OMITTED" };
    static const char* const kOD_MidB[]        = { nullptr, nullptr, "VB6_MID_LEN_OMITTED" };
    static const char* const kOD_StrConv[]     = { nullptr, nullptr, "0" };
    static const char* const kOD_FormatNum[]   = { nullptr, "-1", "-1", "0", "-1" };
    static const char* const kOD_ClipSet[]     = { nullptr, "0" };
    static const char* const kOD_ClipSetText[] = { nullptr, "1" };
    static const char* const kOD_ClipGetText[] = { "1" };
    static const char* const kOD_ClipGetData[] = { "2" };
    static const char* const kOD_ErrRaise[]    = { nullptr, "(BSTR)0", "(BSTR)0", "(BSTR)0", "0" };
    // 账 #305 第二百四十一刀 (甲): 这一族每档的 VB 形参名，口径取自仓里的 VB6 手册
    // docs/vb6-manual/07-方法/Raise 方法.md —— `Raise number, source, description, helpfile, helpcontext`，
    // 与 RTL 声明 vb6_ErrRaiseEx(int32_t, BSTR, BSTR, BSTR, int32_t) 逐档同序。
    // §11.219 (第二百三十六刀): 后两档不再截掉（真机 .temp/k227p/P331 的 B4 = [hf]/7）。
    static const char* const kNames_ErrRaise[] = { "number", "source", "description", "helpfile", "helpcontext" };
    // §B149 格③: VB6 的 DeleteSetting 有 1/2/3 参三形, RTL 出口是 3 枚必填 BSTR。
    // 两参 = 删整节 (RTL 在 key 为空时走 RegDeleteKeyW, vb6rtl_registry.c:107), 三参 = 删一个键。
    // 一参那档 (删整个应用) 刻意**不补**: RTL 在 section 为空时直接 return, 补一个空串等于
    // 把「删应用」静默变成「什么都不做」; 语料里那一形 0 处 (见 §B153) —— 让它响亮编不过。
    // b984: VB6 `GetObject([pathName][, class])` —— 语义表两档均标可选 (opt={0,1})，
    // 缺省档都传 NULL；单参调用补第二档 progId=NULL，避免 cl C2198 参数太少。
    static const char* const kOD_GetObject[]   = { "NULL", "NULL" };
    static const char* const kOD_DelSetting[]  = { nullptr, nullptr, "vb6_BSTR_Empty()" };
    static const BuiltinOptDefault kBuiltinOptDefaults[] = {
        { "vb6_Split",           kOD_Split,       sizeof(kOD_Split) / sizeof(kOD_Split[0]),       false },
        { "vb6_Join",            kOD_Join,        sizeof(kOD_Join) / sizeof(kOD_Join[0]),         false },
        { "vb6_Filter",          kOD_Filter,      sizeof(kOD_Filter) / sizeof(kOD_Filter[0]),     false },
        { "vb6_Replace",         kOD_Replace,     sizeof(kOD_Replace) / sizeof(kOD_Replace[0]),   false, kNames_Replace },
        { "vb6_InStrRev",        kOD_InStrRev,    sizeof(kOD_InStrRev) / sizeof(kOD_InStrRev[0]), false },
        { "vb6_StrComp",         kOD_StrComp,     sizeof(kOD_StrComp) / sizeof(kOD_StrComp[0]),   false },
        { "vb6_StrCompV",        kOD_StrComp,     sizeof(kOD_StrComp) / sizeof(kOD_StrComp[0]),   false },
        { "vb6_DateDiff",        kOD_DateDiff,    sizeof(kOD_DateDiff) / sizeof(kOD_DateDiff[0]), false },
        { "vb6_DatePart",        kOD_DatePart,    sizeof(kOD_DatePart) / sizeof(kOD_DatePart[0]), false },
        { "vb6_Weekday",         kOD_Weekday,     sizeof(kOD_Weekday) / sizeof(kOD_Weekday[0]),   false },
        { "vb6_FormatDateTime",  kOD_FormatDT,    sizeof(kOD_FormatDT) / sizeof(kOD_FormatDT[0]), false },
        { "vb6_Round",           kOD_Round,       sizeof(kOD_Round) / sizeof(kOD_Round[0]),       false },
        { "vb6_Shell",           kOD_Shell,       sizeof(kOD_Shell) / sizeof(kOD_Shell[0]),       false },
        { "vb6_AppActivate",     kOD_AppActivate, sizeof(kOD_AppActivate) / sizeof(kOD_AppActivate[0]), false },
        { "vb6_SendKeys",        kOD_SendKeys,    sizeof(kOD_SendKeys) / sizeof(kOD_SendKeys[0]),       false },
        { "vb6_GetSetting",      kOD_GetSetting,  sizeof(kOD_GetSetting) / sizeof(kOD_GetSetting[0]),   false },
        { "vb6_InputBox",        kOD_InputBox,    sizeof(kOD_InputBox) / sizeof(kOD_InputBox[0]),       false },
        { "vb6_NPer",            kOD_NPer,        sizeof(kOD_NPer) / sizeof(kOD_NPer[0]),               false },
        { "vb6_IRR",             kOD_IRR,         sizeof(kOD_IRR) / sizeof(kOD_IRR[0]),                 false },
        { "vb6_Dir",             kOD_Dir,         sizeof(kOD_Dir) / sizeof(kOD_Dir[0]),                 false },
        { "vb6_CurDir",          kOD_CurDir,      sizeof(kOD_CurDir) / sizeof(kOD_CurDir[0]),           false },
        { "vb6_FileAttr",        kOD_FileAttr,    sizeof(kOD_FileAttr) / sizeof(kOD_FileAttr[0]),     false },
        { "vb6_LoadPictureEx",   kOD_LoadPicEx,   sizeof(kOD_LoadPicEx) / sizeof(kOD_LoadPicEx[0]),     false },
        { "vb6_Rnd",             kOD_Rnd,         sizeof(kOD_Rnd) / sizeof(kOD_Rnd[0]),                 false },
        { "vb6_Randomize",       kOD_Randomize,   sizeof(kOD_Randomize) / sizeof(kOD_Randomize[0]),     false },
        { "vb6_MonthName",       kOD_MonthName,   sizeof(kOD_MonthName) / sizeof(kOD_MonthName[0]),     false },
        { "vb6_WeekdayName",     kOD_WeekdayName, sizeof(kOD_WeekdayName) / sizeof(kOD_WeekdayName[0]), false },
        { "vb6_Mid",             kOD_Mid,         sizeof(kOD_Mid) / sizeof(kOD_Mid[0]),                 true  },
        // §11.259 (第二百七十七刀): 变体位 `vb6_MidV` 与上面同一条「省略 length」口径 ——
        // 不改名的话同一个省略档会发成 `vb6_MidV(槽, 2)`（2 实参进 3 形参 = C2198），
        // 而它取的是 VB6_MID_LEN_OMITTED 那一条「取到结尾」的语义。
        { "vb6_MidV",            kOD_Mid,         sizeof(kOD_Mid) / sizeof(kOD_Mid[0]),                 true  },
        { "vb6_MidB",            kOD_MidB,        sizeof(kOD_MidB) / sizeof(kOD_MidB[0]),               true  },
        { "vb6_StrConv",         kOD_StrConv,     sizeof(kOD_StrConv) / sizeof(kOD_StrConv[0]),         true  },
        { "vb6_FormatNumber",    kOD_FormatNum,   sizeof(kOD_FormatNum) / sizeof(kOD_FormatNum[0]),     true  },
    // 账 #439 (§B212): 这两家与 FormatNumber **同形**（同一条 5 位 C 签名、同样的可选实参），
    //   改前**只有 FormatNumber 登记了**默认档 ⇒ `FormatCurrency(1234.5678)` / `FormatPercent(...)`
    //   发成 1 个实参进 5 参的 RTL 出口 = **cl C2198 实参太少**，整份文件编不过。
    //   三家共用 kOD_FormatNum（位置 0 是 value，其余 1..4 省略档 = "-1" = 各用自己的默认）。
    { "vb6_FormatCurrency", kOD_FormatNum,   sizeof(kOD_FormatNum) / sizeof(kOD_FormatNum[0]),     true  },
    { "vb6_FormatPercent",  kOD_FormatNum,   sizeof(kOD_FormatNum) / sizeof(kOD_FormatNum[0]),     true  },
        { "vb6_Clipboard_SetText", kOD_ClipSetText, sizeof(kOD_ClipSetText) / sizeof(kOD_ClipSetText[0]), true, nullptr },
        { "vb6_Clipboard_GetText", kOD_ClipGetText, sizeof(kOD_ClipGetText) / sizeof(kOD_ClipGetText[0]), true, nullptr },
        { "vb6_Clipboard_GetData", kOD_ClipGetData, sizeof(kOD_ClipGetData) / sizeof(kOD_ClipGetData[0]), true, nullptr },
        { "vb6_Clipboard_SetData", kOD_ClipSet,   sizeof(kOD_ClipSet) / sizeof(kOD_ClipSet[0]),         true, nullptr },
        { "vb6_ErrRaiseEx",     kOD_ErrRaise,    sizeof(kOD_ErrRaise) / sizeof(kOD_ErrRaise[0]),       true,  kNames_ErrRaise },
        { "vb6_DeleteSetting",   kOD_DelSetting,  sizeof(kOD_DelSetting) / sizeof(kOD_DelSetting[0]),   false },
        { "vb6_GetObject",       kOD_GetObject,   sizeof(kOD_GetObject) / sizeof(kOD_GetObject[0]),      false },
    };
    for (const BuiltinOptDefault& bod : kBuiltinOptDefaults) {
        if (callee != bod.callee) continue;
        // Fix RND-SEQ: 裸 `Randomize` **不是** `Randomize 0` —— 真 VB6 走缺参分支
        // (rtcRandomize: Timer → Single 位型 → 折半 XOR 播种), RTL 有专名。
        if (callee == "vb6_Randomize" && args.empty()) {
            callee = "vb6_RandomizeTimer";
            argList.clear();
            break;
        }
        // 账 #305 第二百四十一刀 (甲): **命名实参按名字落位** —— 只吃表里登记了形参名的那一族折叠内置。
        // VB6 的 `Foo Name:=v` 绑的是形参名；语义层没有形参信息、或已 deferred 到这张表的内置，
        // 在 cgen_expr_call_named_args.inc 里先按书写序 append，再由这里按名字落位。
        // 名字、档数、省略档三问同住这一行 ⇒ 第二问不在别处再抄一份；认不出名字/撞档/要跳过必填档
        // 这三种情况一律**退回老路**，不猜。
        if (bod.names && !node.named.empty() && args.size() >= node.named.size()) {
            const size_t nn = node.named.size();
            const size_t np = node.positional.size();
            bool okPlaced = (np <= bod.nslots);
            std::vector<std::string> placed(bod.nslots);
            std::vector<bool> used(bod.nslots, false);
            for (size_t i = 0; okPlaced && i < np; i++) {
                placed[i] = std::move(args[i]);
                used[i] = true;
            }
            for (size_t j = 0; okPlaced && j < nn; j++) {
                std::string nm = node.named[j].name;
                std::transform(nm.begin(), nm.end(), nm.begin(), ::tolower);
                size_t slot = bod.nslots;
                for (size_t k = 0; k < bod.nslots; k++) {
                    if (nm == bod.names[k]) { slot = k; break; }
                }
                if (slot >= bod.nslots || used[slot]) { okPlaced = false; break; }
                placed[slot] = args[np + j];
                used[slot] = true;
            }
            for (size_t k = 0; okPlaced && k < bod.nslots; k++) {
                if (used[k]) continue;
                if (!bod.slots[k]) { okPlaced = false; break; }   // 被跳过的档是必填档: 交回老路
                const std::string dv = std::string(bod.slots[k]) == "%cmp%" ? cmpDefault : bod.slots[k];
                placed[k] = dv;
            }
            if (okPlaced) {
                args.assign(placed.begin(), placed.end());
                argList.clear();
                for (size_t k = 0; k < placed.size(); k++) {
                    if (k) argList += ", ";
                    argList += placed[k];
                }
            }
        }
        if (callee == "vb6_Replace") {
            bool filledOmitted = false;
            for (size_t oi : node.omittedArgs) {
                if (oi >= args.size() || oi >= bod.nslots || !bod.slots[oi]) continue;
                const char* lit = bod.slots[oi];
                args[oi] = std::string(lit) == "%cmp%" ? cmpDefault : lit;
                filledOmitted = true;
            }
            if (filledOmitted) {
                argList.clear();
                for (size_t k = 0; k < args.size(); k++) {
                    if (k) argList.append(", ");
                    argList.append(args[k]);
                }
            }
        }
        // §11.271 (第二百八十九刀): 两件事都**按表**做，不另写一份答案（R4）：
        //   ① 中间省略档（`Err.Raise 5, , d`）从 bod.slots 取 —— 与末尾补档同一张表；
        //      R3 已保证非空档是后缀，所以取得到的档就是有意补的那几档。
        //   ② 显式 `vbNullString` 在那些登记为 `(BSTR)0` 的档里交 `vb6_BSTR_Empty()`：
        //      真机 P313 E12 `Err.Raise 5, vbNullString, "D2"` 的 Source 是 **[]**（给了空串），
        //      而省略那档（E11）才是工程名 —— 两者在 ABI 上都是 NULL，不换一下就分不开。
        if (!node.omittedArgs.empty() || args.size() > 1) {
            bool touchedGeneric = false;
            for (size_t oi : node.omittedArgs) {
                if (oi >= args.size() || oi >= bod.nslots || !bod.slots[oi]) continue;
                // 只补「BSTR 省略档」（(BSTR)0）。其他行（如 InputBox 的中间档）表中登记的是
                // 普通缺省值，它们一直由 arg-emit 的交占位自己管，改这里会把既有发码形状改掉。
                if (std::string(bod.slots[oi]) != "(BSTR)0") continue;
                const std::string v = std::string(bod.slots[oi]) == "%cmp%" ? cmpDefault : bod.slots[oi];
                if (args[oi] == v) continue;
                args[oi] = v;
                touchedGeneric = true;
            }
            // 账 #305 §B161 (PD 冒烟刀): **中间省略档的缺省值**对全部登记行生效 ——
            // 以前只有 Replace 与 (BSTR)0 那两族吃这张表，其余行的中间省略直接留着 arg-emit 的
            // 占位 (0 / 0L)。实测 PhotoDemon pdXML.WriteBlankLine 的
            //   `InStrRev(m_xmlContents, ROOT_TAG_CLOSE, , vbBinaryCompare)`
            // 于是发成 `vb6_InStrRev(s, tag, 0, 0)`；而 VB6 省略 Start 是 **-1** ⇒ RTL 按 start<1
            // 抛 5 ⇒ Main 的启动错误处理器报 #5 Invalid procedure call or argument 并退出。
            // 只改「仍停在占位字面量」的那几档 (0 / 0L / NULL)：arg-emit 已经发出别的文本的不碰。
            for (size_t oi : node.omittedArgs) {
                if (oi >= args.size() || oi >= bod.nslots || !bod.slots[oi]) continue;
                if (std::string(bod.slots[oi]) == "(BSTR)0") continue;   // 上面那条已管
                // 只补**数值字面量**那一族（"-1" / "1" / "0"）：文本/Variant 哨兵档不碰 ——
                // InputBox 的中间省略 Title 保持 `0L`（NULL = 用 App 标题），而不是空 BSTR；
                // 形状证人 b175_notab_str_arg_shape 钉的就是这一格。
                const std::string dv = std::string(bod.slots[oi]) == "%cmp%" ? cmpDefault
                                                                           : std::string(bod.slots[oi]);
                if (dv.empty() || dv.find_first_not_of("0123456789+-") != std::string::npos) continue;
                const std::string cur = args[oi];
                if (cur != "0" && cur != "0L" && cur != "NULL") continue;
                if (cur == dv) continue;
                args[oi] = dv;
                touchedGeneric = true;
            }
            for (size_t k = 0; k < args.size() && k < bod.nslots; k++) {
                if (node.omittedArgs.count(k)) continue;
                if (args[k] == "NULL" && bod.slots[k] && std::string(bod.slots[k]) == "(BSTR)0") {
                    args[k] = "vb6_BSTR_Empty()";
                    touchedGeneric = true;
                }
            }
            if (touchedGeneric) {
                argList.clear();
                for (size_t k = 0; k < args.size(); k++) {
                    if (k) argList += ", ";
                    argList += args[k];
                }
            }
        }
        for (size_t i = args.size(); i < bod.nslots; i++) {
            const char* lit = bod.slots[i];
            if (!lit) break;                      // 必填档: 缺省链停住, 让 cl 的 C2198 说话
            const std::string v = std::string(lit) == "%cmp%" ? cmpDefault : lit;
            if (!argList.empty()) argList += ", ";
            argList += v;
            if (bod.intoArgs) args.push_back(v);
        }
    }
    // <vbeclipse>: Format(expression[, format]) 的缺省 format 补在 conv_output 段
    // (那里 args[0] 装箱后会重建 argList, 在这补会被抹掉), 见 cgen_expr_call_conv_output.inc。

    // Fix 092w: StrConv(Byte数组, vbUnicode) → vb6_StrConvFromByteArray
    // 反向转换: Byte() -> String. 第一实参为已知 Byte 数组变量 (vb6_SafeArray1D*)
    // 时, RTL vb6_StrConv 期望 BSTR 会类型不匹配; 改用返回 BSTR 的 helper.
    if (callee == "vb6_StrConv" && !args.empty()) {
        std::string arg0name = args[0];
        if (arg0name.compare(0, 4, "me->") == 0) arg0name = arg0name.substr(4);
        // 账 #305 §B181 (第七十一刀): 长度闸原来是 `> 4`，于是枚长正好 4 的 `(*b)`
        // (单字母名) 剥不出 `b` ⇒ 这一族的规则在 backend 里有 24 位主人、各家闸不同
        // (`> 2` / `> 3` / `> 4`)，同一个问题在不同站点答案不一样。这里收成「至少 `(*x)`」。
        if (arg0name.size() >= 4 && arg0name[0] == '(' && arg0name[1] == '*'
            && arg0name.back() == ')') {
            arg0name = arg0name.substr(2, arg0name.size() - 3);
        }
        std::string lower = arg0name;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownByteArrayVars_.count(lower) || classByteArrayMembers_.count(lower)) {
            callee = "vb6_StrConvFromByteArray";
        }
        // b981: UDT 内联定长 Byte 数组字段 (C 里是裸 uint8_t[N], 不是 SafeArray1D*)。
        // 例如 CSInternetTools CIpHelper 的 `StrConv(.bDescr, vbUnicode)` / `.wszName`:
        // 旧路把它当标量包成 vb6_CStrByte(ptr) 或裸传 BSTR 形参, 运行期按 BSTR
        // 读数组前 4 字节当长度 -> MultiByteToWideChar 读野指针 0xC0000005.
        // 改走收首址 + sizeof 宽度的固定字节缓冲 helper (与动态 Byte() 同语义).
        if (callee == "vb6_StrConv" && node.positional.size() >= 1 && node.positional[0]) {
            const ASTNode* a0 = node.positional[0].get();
            std::string ownerUdt, memName;
            if (a0->kind == ASTNodeKind::WithMemberExpr) {
                if (!withObjectInfoStack_.empty() && !withObjectVars_.empty()
                    && withObjectInfoStack_.back().kind == WithObjKind::Unknown) {
                    auto itW = knownUdtVars_.find(Symbol::toLower(withObjectVars_.back()));
                    if (itW != knownUdtVars_.end()) ownerUdt = itW->second;
                }
                memName = static_cast<const WithMemberExpr*>(a0)->memberName;
            } else if (a0->kind == ASTNodeKind::MemberAccessExpr) {
                auto* ma = static_cast<const MemberAccessExpr*>(a0);
                if (ma->object) ownerUdt = inferUdtTypeOfExpr(*ma->object);
                memName = ma->memberName;
            }
            const std::string kUdtPrefix = "vb6_type_";
            bool fixedByte = false;
            if (ownerUdt.size() > kUdtPrefix.size()
                && ownerUdt.compare(0, kUdtPrefix.size(), kUdtPrefix) == 0
                && !memName.empty()) {
                Symbol* udtSym = lookupTypeSymbol(ownerUdt.substr(kUdtPrefix.size()));
                if (udtSym && udtSym->kind == SymbolKind::UserDefinedType) {
                    const std::string memLower = Symbol::toLower(memName);
                    for (const auto& mi : udtSym->udtMembers) {
                        if (Symbol::toLower(mi.name) == memLower) {
                            fixedByte = (mi.type == Vb6Type::Byte
                                         && !mi.isArrayDynamic && mi.arraySize > 0);
                            break;
                        }
                    }
                }
            }
            if (fixedByte) {
                // sizeof 直接问 C 数组字段本身, 只在实参文本是纯成员链时使用
                bool simpleChain = true, hasIdent = false;
                for (char ch : args[0]) {
                    const unsigned char uch = (unsigned char)ch;
                    if (std::isalnum(uch) || ch == '_') { hasIdent = true; continue; }
                    if (ch == ' ' || ch == '.' || ch == '-' || ch == '>') continue;
                    simpleChain = false;
                    break;
                }
                if (simpleChain && hasIdent) {
                    const std::string conv = args.size() > 1 ? args[1] : "0";
                    const std::string loc = args.size() > 2 ? args[2] : "0";
                    lastExpr_ = "vb6_StrConvFromFixedBytes((const uint8_t*)(" + args[0]
                              + "), (int32_t)sizeof(" + args[0] + "), " + conv + ", " + loc + ")";
                    return;
                }
            }
        }
    }
    // C30-10 第五十刀: `Abs(Single)` 走实参那一档的出口。真 VB6 SG11 `Abs(1.5!)`
    // = VarType 4 / Single；旧站只有 `vb6_Abs(double)` ⇒ `vb6_VariantFromValue(vb6_Abs(1.5f))`
    // 按 double 装 VT_R8（实测 5）。只在静态类型确实是 Single 时改道。
    if (callee == "vb6_Abs" && !node.positional.empty()
        && inferExprType(*node.positional[0]) == Vb6Type::Single) {
        callee = "vb6_AbsSng";
    }
    // C30-10 第四十九刀: `Str$(Single)` 改道到浮点出口。
    // vb6_Str 的形参是 int32_t —— 浮点实参在 C 侧就被截断（探针 H01/H10/H14 打
    // "1"/"0"/"-2147483648"，真 VB6 是 " 1.5"/" .00001"/" 3.4E+38"）。
    //
    // C30-10 第五十六刀: 分流表按**静态档**铺开（真 VB6 第二轮读数）:
    //   Single             → vb6_StrSng  (7 位)
    //   Double              → vb6_StrDbl  (CStr 口径 + 前导空格)
    //   Currency            → vb6_StrCur  (账 #305 §11.296: 定点 4 位、不受 15 位约束; 之前与
    //                         Double 共用 vb6_StrDbl, 大值打 " 1E+14"、丢第 16 位有效数字)
    //   Boolean             → vb6_StrBool (" True"/" False")，否则被当成 int16 打 " -1"
    //   LongLong/ULongLong  → vb6_StrLongLong / vb6_StrULongLong (账 #305 §11.297: 之前落
    //                         vb6_Str(int32_t) 被截成 32 位, Str(999999999999999) 打 "-1530494977")
    //   其余整数档 (Integer/Long/Byte/SByte/UInteger/ULong) 一律留 vb6_Str(int32_t)。
    // 只动静态档确实判得出的那几形；判不准的 (Variant 槽/UDT 字段失配) 保持 int32 旧路。
    // §11.223 (第二百四十一刀): `Error(n)` 实参就是 VB6 的 CLng 语义（银行家舍入 / 13 / 94），
    // 所以出口直接收 **vb6_VARIANT**（与 vb6_CStr / vb6_CCur 同形），装箱交给既有那只主人；
    // 不再在发码侧写一把棱转换 —— 先前用 `vb6_CLng(x)` 宏时，BSTR 在 C 里是 `wchar_t*`，
    // _Generic 落到 default 把地址当号 ⇒ `Error("abc")` 报 6 而不是 13（实测过）。
    if (callee == "vb6_Str" && !node.positional.empty()) {
        switch (inferExprType(*node.positional[0])) {            case Vb6Type::Single:   callee = "vb6_StrSng";  break;
            case Vb6Type::Double:   callee = "vb6_StrDbl";  break;
            case Vb6Type::Currency: callee = "vb6_StrCur";  break;
            case Vb6Type::Boolean:  callee = "vb6_StrBool"; break;
            case Vb6Type::LongLong:  callee = "vb6_StrLongLong";  break;
            case Vb6Type::ULongLong: callee = "vb6_StrULongLong"; break;
            // §11.264 (第二百八十二刀): 串槽。旧写法直接落 vb6_Str(int32_t) —— BSTR 是
            // `wchar_t*`，与 int32_t 同宽，C 侧静默把**指针**当号（真机 P300 S01 读回
            // " 5"，改前 C3 打的是 2117656520 这种地址值）。真机口径 = 严格数值解析
            // （vb6_NumVal：非数值串 13、&H/1e3/前后空格照收）+ Double 格式化。
            case Vb6Type::String:   callee = "vb6_StrStr";  break;
            default: break;
        }
    }
    // Fix 140: StrPtr(Byte数组) → 数组数据指针 (而非 SafeArray1D* 结构体指针).
    // 场景: LabelPlus.ctl GdipMeasureString/GdipAddPathString(StrPtr(m_Caption), -1, ...)
    // — m_Caption 是 Byte() 数组, 但 GDI+ 需要 UTF-16 字符指针, 必须取 arr->data.
    if (callee == "vb6_StrPtr" && !args.empty()) {
        std::string a140 = args[0];
        if (a140.compare(0, 4, "me->") == 0) a140 = a140.substr(4);
        // 账 #305 §B181 (第七十一刀): 原来写 `> 4` ⇒ 枚长正好 4 的 `(*b)` (单字母名) 剥不出
        // `b`，而这一站剥不出来就等于认不出是字节数组 ⇒ 静默把描述符指针交给要 BSTR 的形参。
        // 闸改成「至少 `(*x)`」。同一条剥壳规则在 backend 里有 24 位主人、闸各有三种
        // (`> 2` / `> 3` / `> 4`) ⇒ 收成一处是下一格 (§B181 先手)，本刀先把这一格修对。
        if (a140.size() >= 4 && a140[0] == '(' && a140[1] == '*'
            && a140.back() == ')') {
            a140 = a140.substr(2, a140.size() - 3);
        }
        std::string l140 = a140;
        std::transform(l140.begin(), l140.end(), l140.begin(), ::tolower);
        if (a140.find_first_of("( .") == std::string::npos
            && (knownByteArrayVars_.count(l140) || classByteArrayMembers_.count(l140))) {
            callee = "vb6_SafeArrayDataPtr";
        }
    }
    // 账 #305 §B180 (第六十九刀): StrPtr 收**整枚槽**那一形改道到收槽的出口。
    // 上面 Fix 140 已经立了「按实参换 callee 名」这一形状的先例 (Byte() → SafeArrayDataPtr)，
    // 本格只是把同一形状用到 Variant 上 —— 而**问句只有一处主人**
    // (`builtinWantsRawSlotFromVariant`，另一枚读者 = arg_variant 撤回解包；两站判据同源，
    // 免得再长一次 §B176 形② 那种「一位两主、各判各的」)。改道后发码 =
    // `vb6_StrPtrVar(v)`，RTL 那一枚在 `vt` 已是串时**借**槽里的 BSTR (空串仍答 0，
    // 与账 #257 第十三层同一条口径)，不再每调用现造一枚没人回收的临时串。
    if (callee == "vb6_StrPtr" && !node.positional.empty() && node.positional[0]
        && builtinWantsRawSlotFromVariant(callee, node.positional.size(), 0,
                                          *node.positional[0])) {
        callee = "vb6_StrPtrVar";
    }
    // §11.263 (第二百八十一刀): InStr 的 Start 位按 VB6 的 CLng 口径折。
    //   真机 P299 (.temp/k263p/real/p299.txt)：`InStr("2","abab","b")` = 2（数值串收）、
    //   `InStr(w,"b",1)`（w="ab"）= 13（非数值串 Type mismatch）、`InStr(Null,"ab","b")` = 94、
    //   `InStr(Empty,"ab","b")` = 5（Empty ⇒ 0 再撞 InStrC 的 <1 校验）、`InStr(1.9,…)` = 2（CLng 取整）。
    //   所以这一位不能留在通用的 `vb6_VariantToLong` 上 —— 它对非数值串静默答 0（后面那步起点
    //   校验只会报 5，13 永远出不来）；要交 `vb6_CLng` 那一族（BSTR 档 = vb6_NumVal 严格解析，
    //   Variant 档 = vb6_VariantConvNum，Null ⇒ 94、数值串 ⇒ 值）。
    //   裸的 `vb6_VariantToLong(<槽>)` 包装要先剥掉（括号配平），否则 vb6_CLng 只看得见那个 0。
    // Start 位只在**真的需要折**时才碰（串 / 变体 / 浮点 / 日期 / Decimal）。
    // 整型与布尔的 start 走 C 的隐式转换就是 CLng 的答案 —— 不动它，
    // 这样 §B164 的提名（gate ④“别的实参不许有调用”）就照旧开，
    // b177 的 `vb6_InStr(2, hay, _own_3)` 那些形状一字不变。
    const Vb6Type startT = node.positional.empty()
        ? Vb6Type::Empty
        : (node.positional[0] ? inferExprType(*node.positional[0]) : Vb6Type::Empty);
    const bool startNeedsClng = (startT == Vb6Type::String || startT == Vb6Type::Variant
                                 || startT == Vb6Type::Double || startT == Vb6Type::Single
                                 || startT == Vb6Type::Currency || startT == Vb6Type::Date
                                 || startT == Vb6Type::Decimal);
    auto instrStartWrap = [&](std::string list) -> std::string {
        if (!startNeedsClng) return list;
        // 只改 argList 的**第一个顶层实参**。不用 args[] 重建整段：argList 上已经落过
        // §B164 的 `_own_N` 提名（现造 BSTR 的命名 + free），整段重建会把提名抹掉。
        int depth = 0;
        size_t cut = std::string::npos;
        for (size_t i = 0; i < list.size(); ++i) {
            const char ch = list[i];
            if (ch == '(' || ch == '[' || ch == '{') { ++depth; }
            else if (ch == ')' || ch == ']' || ch == '}') { --depth; }
            else if (ch == ',' && depth == 0) { cut = i; break; }
        }
        std::string first = (cut == std::string::npos) ? list : list.substr(0, cut);
        const std::string rest = (cut == std::string::npos) ? std::string() : list.substr(cut);
        static const std::string lax = "vb6_VariantToLong(";
        if (first.size() > lax.size() + 1 && first.compare(0, lax.size(), lax) == 0
            && first.back() == ')') {
            int d = 0;
            bool spans = true;
            for (size_t k = lax.size() - 1; k < first.size(); ++k) {
                if (first[k] == '(') { ++d; }
                else if (first[k] == ')') {
                    --d;
                    if (d == 0 && k != first.size() - 1) { spans = false; break; }
                }
            }
            if (spans) first = first.substr(lax.size(), first.size() - lax.size() - 1);
        }
        // 把折算提成一条**独立语句**：start 本来就在最左边求值（VB6 也先折它），
        // 次序不变；而实参表里不再有“调用”⇒ gate ④ 还能提名别的实参的现造串
        // （否则 `InStr(wNum, wHay, 7)` 那形的 needle 临时串就成了每次调用漏一枚）。
        if (blockCondDepth_ == 0 && c_.indentLevel() == stmtLevel_) {
            const std::string tmp = "_own_clng_" + std::to_string(++ownedTempCounter_);
            c_.addPending("const int32_t " + tmp + " = vb6_CLng(" + first + ");");
            return tmp + rest;
        }
        return "vb6_CLng(" + first + ")" + rest;
    };
    if (callee == "vb6_InStrV") {
        if (args.size() == 2) {
            argList = "1, " + argList + ", " + cmpDefault;
        } else if (args.size() == 3) {
            // §11.263 (第二百八十一刀): 三参形永远是 (Start, String1, String2)，不再按
            // 「首参是不是 String」重排。理由与真机读数见下面 vb6_InStr 那一段。
            argList = instrStartWrap(argList + ", " + cmpDefault);
        } else if (args.size() == 4) {
            argList = instrStartWrap(argList);
        }
    }
    // InStr 的位置权威 (<vbeclipse> 的「字符串优先三参形」在 §11.263 撤销):
    //   InStr(s1, s2)                        两参形，Start = 1
    //   InStr(start, s1, s2[, compare])      三/四参形，**位置固定**，没有按类型重排
    // 真机 P299 (.temp/k263p/real/p299.txt) 把四格错位钉死: `InStr("ab","b",1)` /
    // `InStr("abc","c",1)` / `InStr("ab",Null,1)` / `InStr("ab","b",Null)` 全是 **13**
    // （首参 "ab" 先按 Start 位折 CLng ⇒ Type mismatch），而旧启发式分别答 2 / 3 / Null / 94。
    // VB6 的 InStr 四个形参全可选、位置固定，没有这一条；按值重排会让一串本该 13 的语料静默跑通。
    if (callee == "vb6_InStr") {
        if (args.size() == 4) {
            callee = "vb6_InStrC";
            argList = instrStartWrap(argList);
        } else if (args.size() == 3) {
            if (optionCompareText_) {
                // 省略 compare ⇒ 缺省取本模块的 Option Compare。
                callee = "vb6_InStrC";
                argList = instrStartWrap(argList + ", " + cmpDefault);
            } else {
                argList = instrStartWrap(argList);
            }
        } else if (optionCompareText_ && args.size() == 2) {
            // argList 此时已带前面补的 "1, "（那段只动 argList 不动 args）。
            callee = "vb6_InStrC";
            argList = argList + ", " + cmpDefault;
        }
    }
    // P14.1.4: General Optional parameter padding for user-defined functions
    // calleeParams is empty for builtin RTL functions (registered without params), so they're auto-skipped
    // Fix 030b: builtin 即使现在有 calleeParams (用于触发包装), 也不走 padding/IsMissing 路径
    // (RTL C 签名不接受尾叜 _has_ flag, 默认值由 builtin 的特殊 codegen 处理如 UBound 补 dimension=