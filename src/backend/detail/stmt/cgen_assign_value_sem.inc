// cgen_assign_value_sem.inc - visit(AssignmentStmt&) 函数体片段：值语义（返回值变量 / BSTR / Variant 赋值）
// 由 src/backend/stmt/cgen_assign.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1056~1362 行，逐行未改。

    // 如果赋值目标是当前Function/PropertyGet名 (VB6语义: 设置返回值), 替换为返回值变量
    if (currentProc_ && (currentProc_->kind == SymbolKind::Function ||
                         currentProc_->kind == SymbolKind::PropertyGet)) {
        std::string procCName = cProcName(currentProc_->name, currentProc_->access, currentProc_->sourceModule);
        if (target == procCName) {
            target = currentReturnVar_;
        }
    }

    /* Fix 296 / 4a: 目标就是本 Property Get / Function 的返回槽, 而右值是发射出去的
       `vb6_Extender_*` 全局 ⇒ 换实例感知读入口 (写侧 3a 的镜像)。**只改右边**:
       vb6_ret_<Prop> 这个名字来自 currentReturnVar_ (decl/cgen_decl_func.cpp:325), 不动;
       外层的 vb6_ChkInt / vb6_BSTR_Assign 也照旧套在上面 —— 数值与字符串两种右值都成立。
       ComCtlsDemo 实测 333 处走的是这枚 push/pop 副本, 而权威值在 vb6_UCRec.ext*。
       4a 时这一问还带着 `target == currentReturnVar_` 的**窄**条件 (只接"填返回值槽"),
       4b 放开到**任何目标**: 自由表达式 `Align = Extender.Align` 的目标是个普通局部量,
       窄条件下永远不触发 (ComCtlsDemo ToolBar/CoolBar/StatusBar 共 4 处)。放开是安全的 ——
       闸门只在整条右值**就是**一枚 vb6_Extender_<已知成员> 时才动手, 而表里 type=Unknown 的
       Container/DragIcon 原样返回, 所以对象成员不会被塞进 int32 入口。 */
    value = extenderMemberReadExpr(value);

    // BSTR赋值检测: 如果目标是BSTR变量, 使用vb6_BSTR_Assign防止悬垂指针和双重释放
    bool targetIsBstr = false;
    // 账 #118: "这个目标是不是定长串, 定长多少" —— 在下面 targetIsBstr 块内算一次,
    // 发码处(本文件 240 行那一支)还要用它把值收口到 N, 故提到块外。
    std::string fixedLenTarget;
    {
        // 检查目标是否是已知BSTR变量 (me->field 或 模块级变量)
        std::string checkName = target;
        if (checkName.substr(0, 4) == "me->") checkName = checkName.substr(4);  // 去掉me->前缀
        // Fix 025: (*name) 解引用形式 — ByRef BSTR/Variant 参数写穿透, 剥掉 (* ... ) 取内部名
        if (checkName.size() > 4 && checkName[0] == '(' && checkName[1] == '*'
            && checkName.back() == ')') {
            checkName = checkName.substr(2, checkName.size() - 3);
        }
        std::string lower = checkName;
        std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
        if (knownBstrVars_.count(lower)) targetIsBstr = true;
        // 也检查不含前缀的原始名 (Property Let参数等)
        if (node.target->kind == ASTNodeKind::IdentifierExpr) {
            auto& id = static_cast<IdentifierExpr&>(*node.target);
            std::string idLower = id.name;
            std::transform(idLower.begin(), idLower.end(), idLower.begin(), ::tolower);
            if (knownBstrVars_.count(idLower)) targetIsBstr = true;
        }
        // Fix 177: UDT 动态数组元素上的 String 字段 (`...Cols(j).Text = TextIn`)。
        // 裸名集合捡不到这种目标, 原先落到最底下的 `target = value;` 裸赋值 →
        // 存进单元格的是**调用方临时 BSTR 的地址**, 过程返回即悬垂: VBFlexGridDemo
        // 里 148/148 行读到同一个 "149"/列头, 写 "ZZZ" 后读回是指针数值。
        // 交给下方 targetIsBstr 分支 → vb6_BSTR_Assign (释放旧值 + 深拷贝)。
        if (!targetIsBstr && udtFieldIsBstrInCTarget(target)) targetIsBstr = true;
        // Fix <vbeclipse> 2026-10-06: **裸 UDT 变量**的 String 字段 (`r.name = ...` /
        // With 块 `.name = ...`, 含嵌套链 `a.b.name`)。账 #118 当时只修了定长串字段
        // (fixedStrLenOfExpr), 动态 String 字段刻意留下 (注释"那是另一笔账") ——
        // udtFieldIsBstrInCTarget 只认 SA_AT 宏形状, 裸 UDT 变量捡不到 ⇒ 落最底下
        // 裸赋值 `r.name = r.num;`: 整型 RHS 静默把数字当 BSTR 指针存进字段
        // (第一次读/释放就崩), 浮点 RHS 才是 C2440。udtFieldCTypeOfTarget 对
        // MemberAccessExpr/WithMemberExpr 返回成员 C 类型, == "BSTR" 即 String
        // 字段 (数组成员被 == 判等天然排除), 交上方 targetIsBstr 分支走
        // vb6_BSTR_Assign + 账 #122 的隐式 CStr。
        if (!targetIsBstr) {
            std::string fieldCType206 = udtFieldCTypeOfTarget(node.target.get());
            if (fieldCType206 == "BSTR") targetIsBstr = true;
        }
        // Fix <vbeclipse> rev11: **String 数组元素赋值** (`m_Keys(Position) = Key`,
        // `arr(i) = s`) 的目标 C 串是 `VB6_SA_AT(BSTR, me->m_Keys, Position)` ——
        // 一个**表达式**, 上面四道按名字/符号表的判据全都捡不到它, 于是落到最底下的
        // 裸赋值 `VB6_SA_AT(BSTR, ...) = Key;`。
        // 裸赋值对 BSTR 就是**指针别名**, 而 VB6 语义是**字符串值拷贝**。实测真工程
        // (VbEclipse 的 List.cls, `Dim m_Keys() As String` + `m_Keys(Position) = Key`):
        //   Add "Editor"(6 字符) 存进去, 紧接着同一 List 的 Contains 读 m_Keys(0)
        //   读出 **长度 1**; 后面几个 key 读出 5/12/12/23 —— 全是别人用过的堆块。
        // 机制: `Key` 来自 `Public Const PERSPECTIVE_EDITOR As String = "Editor"`
        // 生成的 `#define PERSPECTIVE_EDITOR (vb6_BSTR_FromStr(L"Editor"))`, 是**每次
        // 求值新分配、从不释放**的临时块; `List_Add` 里的 ReDim Preserve 又只 memcpy
        // 指针。真正致命的一环是 List.cls 自己在 Add 结尾 `Set m_Items(Position) = Item`
        // 走 Variant 容器 → vb6_VariantClear 会 free 掉与 BSTR 元素共享的堆块。
        // 判据落在**宏的第一个实参(元素 C 类型) == BSTR**, 与 Fix 177 同源同口径:
        // 元素是 BSTR ⇒ 该槽必须走 vb6_BSTR_Assign (释放旧值 + 深拷贝)。
        // 排除 UDT/数值族 —— 它们的元素类型不是 BSTR, 本就不该深拷贝。
        // 用 sizeof()-1 而不是手数字面量长度 (这串前面就栽过: "VB6_SA_AT(" 写成 11)。
        static const std::string kSaBstrAt   = "VB6_SA_AT(BSTR,";
        static const std::string kSaNdBstrAt = "VB6_SA_ND_AT2(BSTR,";
        if (!targetIsBstr
            && (target.compare(0, kSaBstrAt.size(), kSaBstrAt) == 0
                || target.compare(0, kSaNdBstrAt.size(), kSaNdBstrAt) == 0)) {
            targetIsBstr = true;
        }
        // 账 #113: 模块级 String 变量不进 knownBstrVars_ —— 那张表在每过程入口 clear
        // (cgen_decl_func.cpp:43 / cgen_decl_proc.cpp:51), 只有局部声明与形参进表。
        // 于是 `gS = s`(String 形参) 一路落到最底下的裸赋值 `gS = s;` —— 存下来的是
        // **调用方那只临时串的地址**, 过程一返回 RTL 就释放 ⇒ 再读是别人用过的堆块
        // (WS-c 实测读出过 "WS38=" / "Y")。用符号表那把尺对**裸标识符目标**补问一次
        // (inferExprType 的 IdentifierExpr 分支认得模块级变量)。
        // 只认 IdentifierExpr: 成员/控件属性目标另有各条专门通道 (cgen_assign_stmt_special.inc
        // 里那些), 放进来会把它们的发码面抢掉。
        if (!targetIsBstr && node.target->kind == ASTNodeKind::IdentifierExpr
            && inferExprType(*node.target) == Vb6Type::String) {
            targetIsBstr = true;
        }
        // 账 #118 ①: 定长串 UDT 字段 (`Type Rec: f As String * 8` 的 `r.f = ...`)。
        // 上面 udtFieldIsBstrInCTarget 那条只认 **SA_AT 宏**形状 (它要求对象部分以 ')' 收尾),
        // 对象是裸 UDT 变量时捡不到 ⇒ 此前连 BSTR 分支都进不来, 落最底下的裸赋值
        // (`r.f = vb6_BSTR_FromStr(L"ef")`), 既不收口到 8, 重赋也不释放旧值。
        // 判据刻意**只认定长**字段 (宽度可静态得知): 动态 String 字段维持既有口径,
        // 免得顺手改了 UDT 字段赋值的深拷贝/借用语义 (那是另一笔账)。
        // 账 #305 §B169 (第六十刀): `<对象>.<类的公共 String 字段>` 与类内的 `Me.<同一字段>`
        // —— 上面五道判据问的全是「**本模块**认不认识这个名字」(裸名 knownBstrVars_ /
        // UDT 字段类型 / SA_AT 宏文本 / inferExprType 对裸标识符的答案), 而这条字段的 C 类型
        // 由**那个类自己的声明**决定, 于是这一形整个漏掉, 发的是一句**裸指针赋值** (实测
        // MSNMacro CDLG.cls `Me.SelectedPrinterName = ...`):
        //   h.PS = s          → `h->PS = s;`  ⇒ 存进去的是**别人那只 BSTR 的地址**(别名),
        //                        源头一重赋值/一释放, 这枚字段就悬空;
        //   h.PS = "x" 再 h.PS = "y" → 每赋一次漏一块 (旧值没人 free, 而类析构会 free 字段);
        //   h.PS = <COM 属性读> → `h->PS = vb6_ComGetStringProp(o, L"DeviceName");` 交的是
        //                        **借来**的那只块, 析构 `vb6_BSTR_Free(me->PS)` 于是 free 第二遍。
        // 这一问收成一处: 档问工程级那张表 (classFieldKind, §B168 那一趟预扫描扩的档),
        // 命中即交 emitBstrSlotStore (释放旧值 + 深拷贝/接管) —— 与 §B168 的 Variant 那一支
        // 同一个走法, 也**不碰槽位语义** (自有还是借来由那一份权威答, 站点不抄)。
        // 否决与 §B168 同一条: member 若是该类的**方法/属性** (resolveClassMemberCall 非空),
        // 这一句归属性写那一路。
        if (!targetIsBstr && node.target
            && node.target->kind == ASTNodeKind::MemberAccessExpr) {
            auto& maB = static_cast<const MemberAccessExpr&>(*node.target);
            const std::string clsB
                = maB.object ? inferClassTypeOfExpr(*maB.object) : std::string();
            if (!clsB.empty()
                && resolveClassMemberCall(clsB, maB.memberName).empty()
                && classFieldIsBstrSlot(clsB, maB.memberName)) {
                targetIsBstr = true;
            }
        }
        fixedLenTarget = fixedStrLenOfExpr(*node.target);
        if (!targetIsBstr && !fixedLenTarget.empty()) targetIsBstr = true;
    }
    // P8.4: 目标是不是一枚 Variant 槽 —— 这一问收成一位主人 (第一百八十四刀):
    // AssignmentStmt 与 LetStmt 两站共用 variantSlotTargetOf, 判据只许住那一处。
    bool targetIsUdtVariantField232 = false;
    const bool targetIsVariant =
        variantSlotTargetOf(node.target.get(), target, targetIsUdtVariantField232);
    if (targetIsBstr) {
        // 账 #305 §B169: 这一问只住 emitBstrSlotStore 一处 (With 块那一站共用同一枚)。
        // 账 #118 续: 定长串目标是 UDT 字段 (char[N]) 还是裸变量 (BSTR 模型) 要分开。
        const bool fixedTgtIsUdtField = !fixedLenTarget.empty() && node.target
            && (node.target->kind == ASTNodeKind::MemberAccessExpr
                || node.target->kind == ASTNodeKind::WithMemberExpr);
        // 第九十九刀 (§11.77): 晚绑定成员读交回的 BSTR —— 真机 F6 `s2 = o.NoSuchStringProperty`
        // ⇒ s2 仍是 keep、err=438。以前报 438 之后照样把 s2 清成 ""（号对了、值被清）。
        // 只接**动态 String**（定长串的收口是 FixedStrAssign，另一形）；串的所有权由 RTL 出口
        // 一并处理（序号变了就放掉交回的串）。
        if (lateBstrCom99_ && fixedLenTarget.empty() && !fixedTgtIsUdtField) {
            lateBstrCom99_ = false;
            const std::string sv99 = "_e" + std::to_string(stmtAbortSeq_++);
            // 第395格: 链式晚绑定的方法实际答 BSTR（实测 ToolsBase64.Encode 答 "YWJj"）——
            // 对象出口只交 IDispatch*，直接进 BSTR 落点就是空串。字符串目标改走字符串总口，
            // 与 wrapToBSTR 里链式那一支同一读法。
            std::string v395 = value;
            if (const std::string obj395 = comCallObjectToVariant(v395); !obj395.empty()) {
                v395 = "vb6_CStrStrict(vb6_VariantFromComResult(" + obj395 + "))";
            }
            c_.emitLine("const int32_t " + sv99 + " = vb6_ErrSerial();");
            c_.emitLine("vb6_BSTR_AssignMoveIfOk(&" + target + ", " + v395 + ", " + sv99 + ");");
        } else {
            lateBstrCom99_ = false;
            emitBstrSlotStore(target, node.value.get(), value, fixedLenTarget, fixedTgtIsUdtField);
        }
    } else if (targetIsVariant) {
        // 第一百零六刀 (§11.84): 晚绑定成员读**直接**赋给 Variant 槽 —— 真机 K4
        //   `v = 111 : Err.Clear : v = o.NoSuchProperty` ⇒ `v = 111` / `err = 438`
        //   （目标一个字都不写）。这一支以前落在守机外面：守机只认 Int/Double/String 目标
        //   (上面 mayRaise79 那几处)，Variant 目标直接发 `v = vb6_VariantFromComResult(...)`。
        // 形：先求值进临时量（错就在这一步报 438），再用**同一枚序号**决定写不写 ——
        //   序号是在求值**之前**抓的，求值里报错 ⇒ 第二句的闸为假 ⇒ 目标不动。
        // 临时量不 Clear：`target = tmp` 是浅搬，所有权随拷贝交给目标（与
        // emitVariantSlotStore 的“清旧+接管”同口径）；错误那一支临时量是 Empty，无物可放。
        // 第一百零六刀只接“顶层就是那次成员读”这一形；表达式内部的
        //（`v = 1 + o.NoSuchProperty`）与数组元素/UDT 字段槽当时**未量**、只登记不猜
        // ——**第一百零七刀已由真机 L6–L9 补齐**（见下一段）。
        // 第一百零七刀 (§11.85): 真机 L6/L7/L8/L9 —— 表达式**内部**的晚绑定读、Variant
        // **数组元素**目标、UDT 的 **Variant 字段**目标, 也是“目标一个字都不写”(111/438)。
        // 所以守机不再只认“顶层就是那次成员读”, 判据换成 exprHasLateBoundComRead
        // (§B 族早就在用的那一枚: 裸读是它的特例, 不会漏掉第一百零六刀那一形)。
        // 槽形 (数组元素 / UDT 字段 / 解引用) 不能浅搬 —— 那是**借来**的存储:
        // 一律 vb6_VariantAssign (Clear + 深拷贝), 再把临时量自己放掉 (它自有才放)。
        // §11.284 (第三百零二刀): Variant 目标 + 右值是**非标识符**的对象值槽
        // （类 Property Get / 零参过程 / 数组元素 / UDT 字段）—— 真机 P340 G09–G16：
        //   一律 **91**（Nothing）/ **450**（活对象），而且目标被**清成 Empty**
        //   （G13 预置 v=7 也变空，vt=0）；`Set v = …` 那一档才是 vt=9 + err=0。
        // 裸对象变量那一形（`v = lObj`）本轮没量，不接（仍落下面既有的那几支）。
        // 目标那一格也量了（G13/G14）：v 预置 7，报 91/450 之后是 **vt=0 (Empty)** ——
        // 即这一站是「先清目标、再取值」；而 `v = Boom()` / `v = Abs(lObj)`（G17–G19）
        // 是 **vt=2[7] 保持**。所以只有本支先清一次；裸标识符目标才接（槽形未量）。
        const bool plainTgt284 = !target.empty()
            && target.find_first_not_of("abcdefghijklmnopqrstuvwxyz"
                                        "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_") == std::string::npos;
        // §11.285（续）: 槽形目标与裸变量**同站**（真机 P345 十格）：
        //   a(1)=nObj ⇒ 91 / a(1)=lObj ⇒ 450 / a(1)=Nothing ⇒ 先清成 vt=0 再 91，
        //   u.v（UDT 的 Variant 字段）/ b.P（类字段）/ With 成员全部同一读数。
        // §11.285 (第三百零三刀): Variant 目标 + 右值是**裸对象变量**（`v = lObj`）。
        // 真机 P341/P343/P344/P345（VB6Mini）二十四格：
        //   v=7 + nObj(Nothing) ⇒ **91、目标保持 7**（G01/K07）
        //   v=7 + lObj(活对象)  ⇒ **450、目标保持 7**（G02/K04）
        //   工程类实例无默认成员（宿主伪对象）⇒ **438、目标保持**（P344 Q01）
        //   有默认成员的活对象 ⇒ 目标换成默认值、err=0（K01 的 42）
        //   `v = Nothing` 字面量 ⇒ 目标**先清**成 Empty 再报 91（G09）
        // 这与 §11.284 的 Property Get 槽相反（那一站 Raise 前先清目标），
        // 发码唯一出口是 emitObjectBareVariant285（With 块也走它）。
        if (emitObjectBareVariant285(target, node.value.get(), value)) {
            /* 已发码 */
        } else if (plainTgt284 && node.value && node.value->kind != ASTNodeKind::IdentifierExpr
            && isObjectValueSlot(node.value.get(), value)) {
            c_.emitLine("vb6_VariantClear(&" + target + "); " + target
                        + " = vb6_ObjectScalarVariant((void*)(" + value + "));");
        } else if (node.value && (exprHasLateBoundComRead(node.value.get())
                           // §11.214 (第二百三十一刀): 不止晚绑定读 —— 真机 .temp/k225p/P325
                           // W1..W8/W10 量的是一句更宽的话：右值**任何**一次 raise
                           // （94 转换 / 13 类型不符 / 11 除零）都把语句整条中止，
                           // Variant 目标一个字都不写（十格全是 [keep]）。改前这一支只认
                           // 晚绑定读，其余落到 emitVariantSlotAssign 直接盖写（实测 `[]`）。
                           // 判据用既有的宽谓词 exprCanRaiseStmt（§11.174 第一百九十一刀）:
                           // 树里只要有一枚调用或可能除零的算符就当可能 raise —— 宽一点只多
                           // 一枚临时量，窄一点就是错的读数。
                           || exprCanRaiseVariantStore(node.value.get()))) {
            const std::string gv107 = "_e" + std::to_string(stmtAbortSeq_++);
            const std::string tv107 = "_vs" + std::to_string(tempCounter_++);  // _av is taken by scalar temps (cgen_assign.cpp:32), so use a fresh prefix
            const bool owns107 = variantRhsOwnsValue(node.value.get(), value);
            const bool slot107 = targetIsUdtVariantField232
                || target.compare(0, 7, "VB6_SA_") == 0
                || (!target.empty() && target[0] == '(');
            if (std::getenv("C3_DBG_VSLOT107"))
                std::cerr << "[VSLOT107] " << (slot107 ? "slot" : "plain") << " "
                          << (lateBoundComReadExpr(node.value.get()) ? "bare" : "nested")
                          << (owns107 ? " own" : " borrow") << " tgt=" << target
                          << std::endl;
            c_.emitLine("const int32_t " + gv107 + " = vb6_ErrSerial();");
            c_.emitLine("vb6_VARIANT " + tv107 + " = vb6_VariantEmpty();");
            // §11.246 (第二百六十四刀): 闸口从「序号动过没有」改成「这枚序号有没有人接过」
            // （vb6_ErrSame）。右值里被调方自己 On Error 接住的 raise 也把序号推走，
            // 旧问法会把「真机要赋值」的这一句跳掉（与 §11.245 三处同一条账）。
            c_.emitLine("if (vb6_ErrSame(" + gv107 + ")) { " + tv107 + " = "
                        + wrapVariantValue(node.value.get(), value) + "; }");
            if (slot107) {
                c_.emitLine("if (vb6_ErrSame(" + gv107 + ")) { vb6_VariantAssign(&"
                            + target + ", " + tv107 + "); }");
                if (owns107) c_.emitLine("vb6_VariantClear(&" + tv107 + ");");
            } else if (owns107) {
                c_.emitLine("if (vb6_ErrSame(" + gv107 + ")) { vb6_VariantClear(&" + target
                            + "); " + target + " = " + tv107 + "; }");
            } else {
                c_.emitLine("if (vb6_ErrSame(" + gv107 + ")) { vb6_VariantAssign(&" + target
                            + ", " + tv107 + "); }");
            }
        } else {
            // 账 #305 §B169: 装箱 + 所有权 + 槽位语义只住 emitVariantSlotAssign 一处。
            emitVariantSlotAssign(target, node.value.get(), value, targetIsUdtVariantField232);
        }
    } else if (target.compare(0, 10, "vb6_PA_Get") == 0) {
        // Fix 091c: ParamArray 元素赋值 OutVars(i) = value — vb6_PA_GetXxx 是取值
        // 函数 (右值), 直接赋值 → C2106 "左操作数必须为左值" (cToolsArray.c 130);
        // 且 Variant RHS 传给具体类型 Set 形参需提取 → C2440 (cToolsArray.c 158/167).
        // 改写为 vb6_PA_SetXxx(args, <按类型提取后的 value>).
        size_t lp091c = target.find('(');
        size_t rp091c = target.rfind(')');
        if (lp091c != std::string::npos && rp091c != std::string::npos && rp091c > lp091c) {
            std::string args091c = target.substr(lp091c + 1, rp091c - lp091c - 1);
            std::string kind091c = target.substr(10, lp091c - 10);  // "Long"/"Double"/"BSTR"/...
            bool valIsVar091c = isVariantSlot(value, nullptr);  // P1.3: ast 不可得 (value 为形参)
            if (!valIsVar091c && node.value && node.value->kind == ASTNodeKind::IdentifierExpr) {
                auto& id091c = static_cast<IdentifierExpr&>(*node.value);
                std::string idLower091c = id091c.name;
                std::transform(idLower091c.begin(), idLower091c.end(), idLower091c.begin(), ::tolower);
                if (knownVariantVars_.count(idLower091c)) valIsVar091c = true;
            }
            std::string conv091c = value;
            // Fix <vbeclipse> rev37: rev37 起 ParamArray 的 Variant 元素按
            //   `vb6_PA_GetVariant(...)` 取 (按声明类型分派), 它在 LHS 上对应
            //   `vb6_PA_SetVariant(args, VARIANT*)` —— **要指针**, 不能把值直接塞进去。
            //   走一个临时 VARIANT 承接 (发射后不释放: SafeArrayPutElement 已深拷贝,
            //   而栈上 VARIANT 若含堆成员由 VariantClear 负责, 这里跟既有的
            //   ComPackMissing 同款用法 —— 临时块交给 vb6_PA_SetVariant 消费)。
            if (kind091c == "Variant") {
                // 栈上 VARIANT 承接 —— vb6_PA_SetVariant 的第二参要 VARIANT*,
                // 而 boxToVariant 给的是**值**。SafeArrayPutElement 会深拷贝
                // (另配一只 BSTR/对象), 所以这里借用栈地址、发射后不额外释放,
                // 也不调 VariantClear (那会把刚交给 SAFEARRAY 的副本再清一次)。
                // C2440 §56.28: 临时必须是 vb6_VARIANT —— boxToVariant 的发码是
                // `vb6_VariantFromValue(...)` / `vb6_VariantBool(...)`, 返回值都是
                // vb6_VARIANT; 声明成 Win32 `VARIANT` 就 `initializing` C2440
                // (PhotoDemon PDMath.c 825/831/837/843: ConvertArbitraryListTo* 的
                // `listOfValues(i) = ...` 五处)。两者布局逐平台一致 (见
                // vb6rtl_variant.h:35-75), 下面那枚 `(VARIANT*)&` 显式转换照旧。
                std::string tmp091c = "_pav_" + std::to_string(tempCounter_++);
                c_.emitLine("{ vb6_VARIANT " + tmp091c + " = " + boxToVariant(node.value.get(), value) + ";");
                c_.emitLine("  vb6_PA_SetVariant(" + args091c + ", (VARIANT*)&" + tmp091c + "); }");
                return;
            }
            if (valIsVar091c) {
                if (kind091c == "Long" || kind091c == "LongPtr") {
                    conv091c = "vb6_VariantToLong(" + value + ")";
                } else if (kind091c == "Double") {
                    conv091c = "vb6_VariantToDouble(" + value + ")";
                } else if (kind091c == "BSTR") {
                    conv091c = "vb6_CStrStrict(" + value + ")";
                }
            }
            c_.emitLine("vb6_PA_Set" + kind091c + "(" + args091c + ", " + conv091c + ");");
        } else {
            emitGuardedStore(target + " = " + value + ";");
        }
    } else if (isVariantSlotElemRead(target)) {
        // Fix 038 Group 2 + 账 #305 §B150: 槽元素读改写成那一**对**写出口 —— 一维 Get->Set,
        //   多维 GetND->SetND, 装箱后的值追加在参数表末尾。参数拼法只在 variantSlotAssignLine 一处。
        std::string slotLine;
        if (variantSlotAssignLine(target, boxToVariant(node.value.get(), value), slotLine)) {
            c_.emitLine(slotLine + ";");
        } else {
            c_.emitLine(target + " = " + value + ";");
        }
    } else if (target.find("VB6_SA_AT(vb6_VARIANT,") != std::string::npos) {
        // Fix 038 Group 1: VB6_SA_AT(vb6_VARIANT, arr, idx) = value
        //   Variant 数组元素赋值: value 不是 VARIANT 时需要用 VariantFromValue 包装.
        //   vb6_VariantFromValue 对已存在的 VARIANT 是 identity (no-op), 安全.
        c_.emitLine(target + " = " + boxToVariant(node.value.get(), value) + ";");
    } else {
        // Fix 178: 两端是同一「含所有权成员 UDT」(如 `Rows(i) = VBFlexGridDefaultCols`)
        // → C 结构体赋值/memcpy 都是浅拷贝, 成员会被两侧共享; 换生成的深拷贝函数。
        {
            std::string deep = udtDeepCopyAssign(*node.target, target, node.value.get(), value);
            if (!deep.empty()) { c_.emitLine(deep); return; }
        }
        // Fix 038b-6/045: 具体类型目标 + Variant 值 → 自动提取
        // 覆盖: TimeOut = obj.Method() (Method 返回 Variant, TimeOut 是 Long)
        //       VB6_SA_AT(BSTR, arr, i) = func() (func 返回 Variant)
        //       int32_t_var = vb6_VariantArrayGet(...)
        // 使用 cExprIsVariant (C 字符串级) + knownVariantVars_ 检测.
        // 账 §56.40: 这一问原本只问**文本那一半** (ast 传 nullptr) —— 于是
        // 「RHS 是不是整只 Variant 槽」只在**文本上认得出**的那些形状 (RTL/项目
        // 函数前缀 / VB6_SA_AT(vb6_VARIANT…) / 类字段尾注) 有拆箱, 而「UDT 字段
        // 声明为 Variant」这一族 (C 文本是 VB6_SA_AT(vb6_type_X, arr, i).member,
        // 不命中任何前缀表) 一律不拆 ⇒ C2440 (PhotoDemon pdDictionary.c 239/248:
        // `dItem As Variant` 读进 String 变量 ⇒ 整只 vb6_VARIANT 交给 BSTR 形参)。
        // AST 那一半 (isDefinitelyVariantExpr) 本来就答得对, 只是没被问到 ——
        // node.value 就在手边, 不是「拿不到」 (旧注解那句 P1.3 判词不成立于本站)。
        // 第394格: 晚绑定**对象**出口用在**标量/字符串目标**上 —— 它只交 IDispatch*，
        // 方法实际答标量时恒 NULL。实测宿主 `b = vm.ToolsStr.IsEmptyEx("")`（VB6 声明
        // As Boolean）落成 `int16_t b = <void*>` —— 指针截断成 0（答 False）。
        // 目标不是对象档时先换主 VARIANT 出口，拆箱照下面的路走。
        if (node.target && inferExprType(*node.target) != Vb6Type::Object) {
            std::string v394 = comCallObjectToVariant(value);
            if (!v394.empty()) value = v394;
        }
        bool valueIsVariant = isVariantSlot(value, node.value.get());
        if (!valueIsVariant && node.value && node.value->kind == ASTNodeKind::IdentifierExpr) {
            auto& id = static_cast<IdentifierExpr&>(*node.value);
            std::string idLower = id.name;
            std::transform(idLower.begin(), idLower.end(), idLower.begin(), ::tolower);
            if (knownVariantVars_.count(idLower)) valueIsVariant = true;
        }
        // Fix 089j: RHS 为类 Variant 字段 (me->mParentsColKey 等) 也视为
        // Variant 表达式 — cExprIsVariant 只查函数前缀, me-> 成员不命中,
        // 导致 PropertyGet 里 `ret = me->VarField` 不转 → C2440.
        if (!valueIsVariant && value.compare(0, 4, "me->") == 0) {
            std::string rhsMember = value.substr(4);
            std::transform(rhsMember.begin(), rhsMember.end(), rhsMember.begin(), ::tolower);
            if (classVariantMembers_.count(rhsMember)) valueIsVariant = true;
        }
        // Fix 092c: RHS 是当前过程的返回变量 (vb6_ret_<Proc>) 且过程返回类型为
        // Variant (未声明返回类型 / As Variant) — cExprIsVariant 只认函数前缀,
        // 裸返回变量名不命中 → 目标为具体类型时不做提取 → C2440:
        //   cDialog 393: Function ShowOpen(...) As Variant 内
        //     If VarType(ShowOpen) = vbString Then mData.mstrFileName = ShowOpen
        //     → me->mData.mstrFileName = vb6_ret_ShowOpen (vb6_VARIANT→BSTR).
        if (!valueIsVariant && !currentReturnVar_.empty()
            && value == currentReturnVar_
            && currentReturnCType_ == "vb6_VARIANT") {
            valueIsVariant = true;
        }
        // Fix 124: RHS 是裸 COM 调用结果 (vb6_ComCall* / ComGet*Prop 返回 void*,
        // 承载 VARIANT*) 且目标是具体类型标量 — 直接赋值 → void*→double/int32_t
        // C2440 (cZipArchive: pvVfsSeek = uFile.Stream.VfsSetFilePointer(...) →
        // vb6_ret_pvVfsSeek = vb6_ComCall(...) 2630). 按目标 C 类型解封:
        // VariantFromComResult 把 void* 包回 vb6_VARIANT, 再 VariantToXxx 提取.
        // 账 (Outlook2013 frmProperties DateFromString:289-299): **BSTR 右值 →
        // Date 目标** (`dtDatePart = DatePart`, DatePart 是 ByRef String 形参) —
        // VB6 语义 String→Date 隐式折算 (CDate 档, vb6_DateVal)。C 侧 BSTR 裸赋
        // double = C2440 "无法从 BSTR 转换为 double" ×3。仅认 knownDateVars_ 目标
        // (普通 double 目标的串右值是 vb6_Val 数值折算, 语义不同)。
        {
            std::string tgtDt = target;
            if (tgtDt.compare(0, 4, "me->") == 0) tgtDt = tgtDt.substr(4);
            if (tgtDt.size() > 4 && tgtDt[0] == '(' && tgtDt[1] == '*'
                && tgtDt.back() == ')') {
                tgtDt = tgtDt.substr(2, tgtDt.size() - 3);
            }
            std::transform(tgtDt.begin(), tgtDt.end(), tgtDt.begin(), ::tolower);
            bool dateTarget183 = knownDateVars_.count(tgtDt) != 0;
            // §11.183 (第二百刀): 数组元素形 —— `q(0) = "2021-03-04"` 的左值是
            // `VB6_SA_AT(double, q, 0)`, 而名字表 knownDateVars_ 里只有裸名/字段,
            // 于是整条 Date 腿不 firing ⇒ 裸 BSTR 赋给 double ⇒ cl C2440 (无 exe)。
            // 按声明那张表 arrayElemTypes_ (与 §11.180/§11.181 同一份) 认出「Date
            // 数组的一枚元素」。
            //
            // §11.184 (第二百零一刀): 上一刀只认一维单下标, 多维那形留着当欠账 ——
            // `VB6_SA_ND_AT2/AT3/ATN(double, …)` 的左值同样是 double 槽, 秩不是这一问
            // 的判据。真机 `.temp/k201p/p242.txt` (VB6Mini /make) 六条读数逐字: 静态
            // 2D/3D 元素与 ReDim 出来的 2D 元素都答 44259/44687/45115 err=0, 非法文本
            // 抛 13 且保住旧值。故这里按「秩 ≥ 1 且声明是 Date 数组」认, 不再按秩分叉
            // (秩只影响 emitExpr 发哪个宏, 与本腿无关)。仍然只认裸标识符 callee ——
            // 数组 UDT 成员那一形 (me->m.arr(i)) 没有现成的元素声明查询, 留债不着色。
            if (!dateTarget183 && node.target
                && node.target->kind == ASTNodeKind::IndexOrCallExpr) {
                const auto& ic183 = static_cast<const IndexOrCallExpr&>(*node.target);
                if (ic183.callee && !ic183.positional.empty()) {
                    if (ic183.callee->kind == ASTNodeKind::IdentifierExpr) {
                        auto it183 = arrayElemTypes_.find(Symbol::toLower(
                            static_cast<const IdentifierExpr&>(*ic183.callee).name));
                        if (it183 != arrayElemTypes_.end() && it183->second == Vb6Type::Date)
                            dateTarget183 = true;
                    } else if (ic183.callee->kind == ASTNodeKind::MemberAccessExpr
                               || ic183.callee->kind == ASTNodeKind::WithMemberExpr) {
                        // §11.187 (第二百零四刀): UDT 成员数组那一形 —— `u.dt(0) = "2021-03-04"`
                        // 的左值是 VB6_SA_AT(double, u.dt, 0), 但 callee 是成员访问而非裸名,
                        // 上一刀只认 IdentifierExpr ⇒ 仍然裸 BSTR 进 double ⇒ C2440 (真机
                        // `.temp/k204p/p244.txt` 八条里 U1..U6 六处)。元素档不新开表: 问
                        // inferUdtFieldVb6Type (与数组元素 Boolean=Boolean / Currency=Currency
                        // 那两问同一份), 它同时告诉这格是不是数组本体。秩不参与判据 (同 §11.184)。
                        bool isArr187 = false;
                        if (inferUdtFieldVb6Type(ic183.callee.get(), &isArr187) == Vb6Type::Date
                            && isArr187)
                            dateTarget183 = true;
                    }
                }
            }
            if (dateTarget183 && inferExprType(*node.value) == Vb6Type::String) {
                c_.emitLine(target + " = vb6_DateVal(" + value + ");");
                return;
            }
            // §11.188 (第二百零五刀): 同一条 Date 腿、右值是 **Variant** 那一档。
            // 真机 `.temp/k205p/p245.txt` 六条读数: 装文本日期答 44259 (err=0)、装数字答 45000、
            // 装 "abc" 抛 13 并保住旧值、装 Date 答 44259、装 Empty 答 0、装 Null 抛 94 并保住旧值。
            // 改前一律 `vb6_VariantToDouble(v)`（它只认数值档）: 文本 "2021-03-04" 被当数字
            // 剥前缀答 **2021**、"abc" 与 Null 静默答 0 且 Err=0 —— 三条都是**错读数而不报错**。
            // `vb6_CDate(vb6_VARIANT)` 正是这一档的既有唯一出口 (BSTR→vb6_DateVal、Null→94、
            // Empty→0、Date/数值→数值), 不新写转换、也不动 RTL。
            // 只认能**确知是 vb6_VARIANT 载体**的三种形: 裸标识符、裸名被调/下标
            // (Variant 返回值函数在 C 侧就是 `vb6_FText()`，Variant 数组元素是
            // `VB6_SA_AT(vb6_VARIANT, v, 0)`)，以及已经是 vb6_VARIANT 的表达式。
            // 语义上还必须是 Variant —— 两条都满足才接 CDate，任一条不够都不猜。
            // §11.189 (第二百零六刀): 第二形是这次补的 —— 真机 `.temp/k206p/p246.txt` 九条读数与
            // 局部变量那一组**逐档相同** (44259 / 45000 / 13 保旧值 / 94 保旧值 / Empty→0)。
            bool valueIsVariant188 = false;
            if (dateTarget183 && node.value && inferExprType(*node.value) == Vb6Type::Variant) {
                bool shapeOk188 = cExprIsVariantCarrier(value);
                if (!shapeOk188 && node.value->kind == ASTNodeKind::IdentifierExpr) {
                    std::string vid188 = static_cast<const IdentifierExpr&>(*node.value).name;
                    std::transform(vid188.begin(), vid188.end(), vid188.begin(), ::tolower);
                    shapeOk188 = knownVariantVars_.count(vid188) != 0;
                } else if (!shapeOk188 && node.value->kind == ASTNodeKind::IndexOrCallExpr) {
                    const auto& ic188 = static_cast<const IndexOrCallExpr&>(*node.value);
                    if (ic188.callee && ic188.callee->kind == ASTNodeKind::IdentifierExpr) {
                        std::string cn188 = static_cast<const IdentifierExpr&>(*ic188.callee).name;
                        std::transform(cn188.begin(), cn188.end(), cn188.begin(), ::tolower);
                        auto ae188 = arrayElemTypes_.find(cn188);
                        if (knownVariantVars_.count(cn188) != 0) {
                            shapeOk188 = true;                    // Variant 变量 / Variant 数组的元素
                        } else if (ae188 != arrayElemTypes_.end()) {
                            shapeOk188 = false;                   // 已知数组且元素档不是 Variant (如 Date 数组) ⇒ 不是载体
                        } else {
                            // 不是已知数组 ⇒ 这是函数调用。但返回 Variant 的**函数名**并不在
                            // knownVariantVars_ 里 (那张表记的是返回槽), 所以这里只靠语义答的
                            // Variant + 前面那条 inferExprType 门。真机实测: FText() → vb6_FText() 是 vb6_VARIANT。
                            shapeOk188 = true;
                        }
                    }
                }
                valueIsVariant188 = shapeOk188;
            }
            if (dateTarget183 && valueIsVariant188) {
                c_.emitLine(target + " = vb6_CDate(" + value + ");");
                return;
            }
        }
        bool valueIsBareComResult = (value.compare(0, 12, "vb6_ComCall(") == 0
            || value.compare(0, 20, "vb6_ComCallByDispid(") == 0
            || value.compare(0, 17, "vb6_ComCallObject(") == 0
            || value.compare(0, 15, "vb6_ComCallBSTR(") == 0
            || value.compare(0, 14, "vb6_ComCallInt(") == 0
            || value.compare(0, 17, "vb6_ComCallDouble(") == 0
            || value.compare(0, 14, "vb6_ComGetProp(") == 0
            || value.compare(0, 19, "vb6_ComGetObjectProp(") == 0
            || value.compare(0, 18, "vb6_ComGetStringProp(") == 0
            || value.compare(0, 15, "vb6_ComGetIntProp(") == 0
            || value.compare(0, 18, "vb6_ComGetDoubleProp(") == 0);
        if (valueIsBareComResult) {
            std::string unwrapped = "vb6_VariantFromComResult(" + value + ")";
            /* b975 (AnimatedChart): 目标是一个 UDT 变量 (`Dim oItem As ChartItem` +
               `oItem = cItems(ColNumber + 1)`)。VB6 把 UDT 当值装进 Variant (Collection.Add 的
               vb6_ComPackUdt = SAFEARRAY(VT_UI1) 字节快照), 晚绑定 Item 交回的是装着那枚
               字节数组的堆 VARIANT*。此前按「未知目标」直落 `oItem = <void*>` → C2440
               "无法从 void* 转换为 vb6_type_ChartItem" (8 处)。RTL 侧 vb6_ComUnpackUdt 反向
               memcpy 进目标结构体并吃回堆 VARIANT* (按目标 sizeof 截断/补零)。 */
            {
                std::string udtTgt = target;
                if (udtTgt.compare(0, 4, "me->") == 0) udtTgt = udtTgt.substr(4);
                if (udtTgt.size() > 4 && udtTgt[0] == '(' && udtTgt[1] == '*'
                    && udtTgt.back() == ')') {
                    udtTgt = udtTgt.substr(2, udtTgt.size() - 3);
                }
                std::string loUdt = udtTgt;
                std::transform(loUdt.begin(), loUdt.end(), loUdt.begin(), ::tolower);
                if (knownUdtVars_.count(loUdt)) {
                    std::string tgtUdtT = inferUdtTypeOfExpr(*node.target);
                    auto itDup = udtBstrFields_.find(tgtUdtT);
                    if (itDup != udtBstrFields_.end() && !itDup->second.empty()
                        && tgtUdtT.rfind("vb6_type_", 0) == 0) {
                        c_.emitLine("vb6_ComUnpackUdtOwned(&(" + target + "), (int32_t)sizeof(" + target
                                    + "), " + value + ", vb6_udtDup_" + tgtUdtT.substr(9)
                                    + ");  /* UDT <- Variant(SAFEARRAY bytes, 深拷贝 BSTR) */");
                    } else {
                        c_.emitLine("vb6_ComUnpackUdt(&(" + target + "), (int32_t)sizeof(" + target
                                    + "), " + value + ");  /* UDT <- Variant(SAFEARRAY bytes) */");
                    }
                    return;
                }
            }
            std::string tgtCt124;
            if (!currentReturnVar_.empty() && target == currentReturnVar_
                && !currentReturnCType_.empty()) {
                tgtCt124 = currentReturnCType_;      // 函数名赋值: 按返回类型
            } else {
                // 按目标名查已知变量类型 (与 Fix 084n 已知变量集合同口径)
                std::string chk124 = target;
                if (chk124.compare(0, 4, "me->") == 0) chk124 = chk124.substr(4);
                if (chk124.size() > 4 && chk124[0] == '(' && chk124[1] == '*'
                    && chk124.back() == ')') {
                    chk124 = chk124.substr(2, chk124.size() - 3);
                }
                std::string lo124 = chk124;
                std::transform(lo124.begin(), lo124.end(), lo124.begin(), ::tolower);
                if (knownDoubleVars_.count(lo124)) tgtCt124 = "double";
                else if (knownLongVars_.count(lo124)) tgtCt124 = "int32_t";
                else if (knownBstrVars_.count(lo124)) tgtCt124 = "BSTR";
                // Fix 161f: 上述集合在**每个过程入口被 clear** (cgen_decl_func.cpp:48
                // 起), 模块级变量 Ax As Long 进过程后就没了集合条目 → 走不到按 CLong
                // 提取的分支, 直接 `x = vb6_VariantFromComResult(...)` → C2440
                // "无法从 vb6_VARIANT 转换为 int32_t" (extlist MListViewEx
                // `m_lvHWnd = lv.hWnd` 实测)。模块级变量仍在符号表里, 回查一次:
                // 只在目标是裸标识符且命中 Variant/未知时按声明类型补判。
                if (tgtCt124.empty() && node.target
                    && node.target->kind == ASTNodeKind::IdentifierExpr) {
                    switch (inferExprType(*node.target)) {
                    case Vb6Type::Long: case Vb6Type::ULong: case Vb6Type::Integer:
                    case Vb6Type::Byte: case Vb6Type::Boolean:
                        tgtCt124 = "int32_t"; break;
                    case Vb6Type::Double: case Vb6Type::Single:
                    case Vb6Type::Currency: case Vb6Type::Date:
                        tgtCt124 = "double"; break;
                    case Vb6Type::String:
                        tgtCt124 = "BSTR"; break;
                    default: break;
                    }
                }
            }
            // Fix P24-10b(2): 目标是标量**数组元素**时 knownXxxVars_ 与
            // IdentifierExpr 兜底都捡不到 —— 目标串是 `VB6_SA_AT(float, arr, i)`
            // / `VB6_SA_ND_AT2(int32_t, ...)` 下标宏, 裸 COM 结果(RHS 为
            // vb6_ComCallByDispid 等返回值 void* 承载 VARIANT*)原样赋给元素
            // → C2440 "无法从 void* 转换为 float" (Charts2020 ucTreeMaps
            // `Values(i) = cValues(i)` 实测, Values As Single())。
            // 元素 C 类型按宏第一实参解析, 与下方 valueIsVariant 分支
            // (账 038b-6/086 的 VB6_SA_AT(...) 判定) 同口径。
            if (tgtCt124.empty()) {
                static const std::string kSaAt   = "VB6_SA_AT(";
                static const std::string kSaNdAt = "VB6_SA_ND_AT2(";
                size_t elemPos = std::string::npos;
                if (target.compare(0, kSaAt.size(), kSaAt) == 0) {
                    elemPos = kSaAt.size();
                } else if (target.compare(0, kSaNdAt.size(), kSaNdAt) == 0) {
                    elemPos = kSaNdAt.size();
                }
                if (elemPos != std::string::npos) {
                    size_t comma = target.find(',', elemPos);
                    if (comma != std::string::npos) {
                        std::string elemCt = target.substr(elemPos, comma - elemPos);
                        size_t tb = elemCt.find_first_not_of(" \t");
                        size_t te = elemCt.find_last_not_of(" \t");
                        if (tb != std::string::npos)
                            elemCt = elemCt.substr(tb, te - tb + 1);
                        if (elemCt == "float" || elemCt == "double")
                            tgtCt124 = "double";
                        else if (elemCt == "BSTR")
                            tgtCt124 = "BSTR";
                        else if (elemCt == "int32_t" || elemCt == "int16_t"
                                 || elemCt == "uint8_t" || elemCt == "LONG")
                            tgtCt124 = "int32_t";
                    }
                }
            }
            // Fix P24-10b(2b): UDT 成员目标 (`me->mData.fValue = ...` 折算后
            // 目标串带 `->` 点链) 同样不在 known 集合/裸标识符/SA_AT 三类里——
            // 按 Fix 084n 同款 inferUdtFieldVb6Type 补问一次声明类型, 否则
            // 裸 COM 结果原样赋给 float/double 字段 → C2440。
            if (tgtCt124.empty()) {
                Vb6Type udtT124 = inferUdtFieldVb6Type(node.target.get());
                if (udtT124 == Vb6Type::String) tgtCt124 = "BSTR";
                else if (udtT124 == Vb6Type::Long || udtT124 == Vb6Type::Integer
                         || udtT124 == Vb6Type::Byte || udtT124 == Vb6Type::Boolean
                         || udtT124 == Vb6Type::ULong || udtT124 == Vb6Type::LongPtr)
                    tgtCt124 = "int32_t";
                else if (udtT124 == Vb6Type::Double || udtT124 == Vb6Type::Single
                         || udtT124 == Vb6Type::Currency || udtT124 == Vb6Type::Date)
                    tgtCt124 = "double";
            }
            if (tgtCt124 == "double" || tgtCt124 == "float") {
                c_.emitLine(target + " = vb6_VariantToDouble(" + unwrapped + ");");
                return;
            }
            if (tgtCt124 == "int32_t" || tgtCt124 == "int16_t" || tgtCt124 == "uint8_t"
                || tgtCt124 == "int64_t" || tgtCt124 == "LONG") {
                c_.emitLine(target + " = vb6_VariantToLong(" + unwrapped + ");");
                return;
            }
            if (tgtCt124 == "BSTR") {
                c_.emitLine(target + " = vb6_CStrStrict(" + unwrapped + ");");
                return;
            }
            // 目标类型未知 (void*/对象等) → 不动, 维持原赋值路径.
        }
        // §11.255 (第二百七十三刀): 标量目标 + 「右值可能是 Null」的比较/逻辑表达式。
        //   真机 P280/P282 读数: `b = (Trim(Null) = "")` / `b = (x = "")` /
        //   `n = (x = "")` / `s = (Trim(Null) = "")` / `cc = Null` 一律 94 且
        //   **目标一字不动**; 改前右值被折成裸 int 直接落目标 (True / -1 / 0)。
        //   做法: 先把右值装进 Variant (比较站/逻辑站那两枚既有守卫), 再走
        //   「Variant ⇒ 标量」那一族严格出口 —— 94 时语句中断, 目标自然不写。
        //   注: 这一支只接「目标档已知」的七个标量族; 其余(UDT/对象/未知)原样落回。
        if (!valueIsVariant && node.target) {
            std::string box255 = nullGuardBoxV255(node.value.get(), value);
            if (!box255.empty()) {
                const Vb6Type t255 = inferExprType(*node.target);
                const std::string n255 = "_null255_" + std::to_string(tempCounter_++);
                std::string store255;
                if (t255 == Vb6Type::Boolean) {
                    store255 = "vb6_Bool_AssignFromVariant(&" + target + ", " + n255 + ")";
                } else if (t255 == Vb6Type::Double) {
                    store255 = "vb6_Dbl_AssignFromVariant(&" + target + ", " + n255 + ")";
                } else if (t255 == Vb6Type::Currency) {
                    store255 = "vb6_Cur_AssignFromVariant(&" + target + ", " + n255 + ")";
                } else if (t255 == Vb6Type::String) {
                    store255 = "vb6_BSTR_AssignFromVariant(&" + target + ", " + n255 + ")";
                } else if (t255 == Vb6Type::Single) {
                    store255 = target + " = (float)vb6_DblStrict(" + n255 + ")";
                } else if (t255 == Vb6Type::Date) {
                    store255 = target + " = vb6_DblStrict(" + n255 + ")";
                } else if (t255 == Vb6Type::Long || t255 == Vb6Type::Integer
                           || t255 == Vb6Type::Byte || t255 == Vb6Type::LongPtr
                           || t255 == Vb6Type::ULong) {
                    store255 = target + " = vb6_VariantToLong(" + n255 + ")";
                }
                if (!store255.empty()) {
                    c_.emitLine("{ vb6_VARIANT " + n255 + " = " + box255 + ";");
                    c_.emitLine("  " + store255 + "; }");
                    return;
                }
            }
        }
        if (valueIsVariant) {
            // 账 #305 §11.139 (第一百五十七刀): **读口已经交回标量** 时不再拆箱。
            //
            // 撞见的形态 (`.temp/k158/p1`, 工程类 `Property Get V() As Variant`):
            //     n = o.V   →   vb6_ChkLong(vb6_VariantToLong(vb6_ComGetIntProp(o, L"V")))
            //     → **C2440**: int32_t 转不成 vb6_VARIANT (整份工程编不过)。
            // 晚绑定读口是按**目标**档发的 (这里发了 IntProp, RTL 内已做
            // VariantChangeType + VarClear); 而这一支是按**声明**档 (属性声明是 Variant)
            // 又套一层拆箱 —— 那一层的入参要的是 vb6_VARIANT。
            // 判据只看**已经发出来的那一段文本** (与 §11.137 同一条纪律: 信发生过的事,
            // 不信对它的描述), 且只认型别已经够用的三种数值档:
            // 能走到这里的以前一律是 C2440, 故对今天能编译的赋值零影响。
            if (isScalarComReadText(value)) {
                c_.emitLine(target + " = " + value + ";");
                return;
            }
            // C30-11 第七十六刀 (§B224): Null 落到 Boolean / Double 目标时按 VB6 口径
            // 「报 94 且目标不变」(真机 NullExtProbe: A2 `d` 仍 1.5 / err=94, A4 `b` 仍 True /
            // err=94)。以前发 `target = vb6_VariantToLong/VariantToDouble(...)`，raise 之后
            // 照样把 0 / False 写进目标 —— 错误号对了，值被清了。
            if (node.target && inferExprType(*node.target) == Vb6Type::Boolean) {
                c_.emitLine("vb6_Bool_AssignFromVariant(&" + target + ", " + value + ");");
                return;
            }
            if (node.target && inferExprType(*node.target) == Vb6Type::Double) {
                c_.emitLine("vb6_Dbl_AssignFromVariant(&" + target + ", " + value + ");");
                return;
            }
            // 检查目标类型
            std::string convertedValue = value;
            bool udtFieldIsArray114 = false;
            // 第379格 (VBMAN ActiveX DLL): **双重解包**。右侧已经是具体 C 档时，
            // 再套一层 `vb6_VariantToX(...)` 就编不过 —— 实测三形（VBMAN 共 18 条）:
            //   vb6_VariantToByteArray(vb6_ComCallByteArray(...))   SafeArray1D* → VARIANT
            //   vb6_VariantToLong(vb6_ComCallInt(...))              int32_t → VARIANT
            //   vb6_VariantToSafeArray1D(vb6_cByteBuffer_ToArray(...))
            // 载体那一问只问既有主人 isSafeArrayCarrier（不另开清单）。
            auto stripDoubleUnwrap378 = [&](const std::string& cv) -> std::string {
                auto innerOf = [](const char* fn, const std::string& s, std::string& out) -> bool {
                    std::string pre = std::string(fn) + "(";
                    if (s.size() <= pre.size() || s.rfind(pre, 0) != 0) return false;
                    if (s.back() != ')') return false;
                    out = s.substr(pre.size(), s.size() - pre.size() - 1);
                    return true;
                };
                auto hasPrefix = [](const std::string& s, std::initializer_list<const char*> ps) -> bool {
                    for (const char* p : ps) if (s.rfind(p, 0) == 0) return true;
                    return false;
                };
                std::string in;
                if (innerOf("vb6_VariantToByteArray", cv, in)
                    || innerOf("vb6_VariantToSafeArray1D", cv, in)) {
                    // 第384格 (VBMAN ActiveX DLL): 右侧是**工程内方法/属性且声明返回数组**
                    // （`As Byte()`）时，已发出的 C 就是 vb6_SafeArray1D* ——
                    // isSafeArrayCarrier 那张表只认 RTL 出口，认不出工程方法的 C 名，
                    // 于是又被套一层解包 ⇒ C2440（cWebSocketClient.c:726 /
                    // cWebSocketServerClient.c:165 实测）。判据问**声明**：类符号的
                    // memberReturnTypes 尾名带 "()"，或 memberArrayReturnNames 里有这个名字
                    // （ArrayTypeRef 返回单独记名，见 semantic_analyzer）。
                    auto valueDeclaredArray384 = [&](const ASTNode* e384) -> bool {
                        if (!e384 || e384->kind != ASTNodeKind::MemberAccessExpr) return false;
                        auto& ma384 = static_cast<const MemberAccessExpr&>(*e384);
                        const std::string cls384 = inferClassTypeOfExpr(*ma384.object);
                        if (cls384.empty()) return false;
                        const std::string clsLower384 = Symbol::toLower(cls384);
                        const std::string memLower384 = Symbol::toLower(ma384.memberName);
                        const Symbol* cs384 = nullptr;
                        const Symbol* csCom384 = nullptr;
                        for (const auto& [ck384, csym384] : symTab_.moduleScope()->symbols()) {
                            if (!csym384) continue;
                            if (csym384->kind != SymbolKind::Class
                                && csym384->kind != SymbolKind::ComClass) continue;
                            // 第384格: 同一个名字可能同时有**工程类**与**类型库 ComClass** 两份
                            // 符号。成员表在工程类那份上 —— 先记 Class 版，ComClass 只做兜底。
                            const bool match384 = csym384->isExternal
                                ? (Symbol::toLower(csym384->sourceModule) == clsLower384)
                                : (Symbol::toLower(csym384->name) == clsLower384);
                            if (!match384) continue;
                            if (csym384->kind == SymbolKind::Class) { cs384 = csym384.get(); break; }
                            if (!csCom384) csCom384 = csym384.get();
                        }
                        if (!cs384) cs384 = csCom384;
                        if (!cs384) return false;
                        if (cs384->P().memberArrayReturnNames.count(memLower384)) return true;
                        auto it384 = cs384->P().memberReturnTypes.find(memLower384);
                        if (it384 == cs384->P().memberReturnTypes.end()) return false;
                        const std::string& r384 = it384->second;
                        return r384.size() > 2 && r384.compare(r384.size() - 2, 2, "()") == 0;
                    };
                    return (isSafeArrayCarrier(in) || valueDeclaredArray384(node.value.get()))
                               ? in : cv;
                }
                if (innerOf("vb6_VariantToLong", cv, in)) {
                    return hasPrefix(in, {"vb6_ComCallInt(", "vb6_ComGetIntProp(",
                                        "vb6_ChkLong(", "vb6_ComCallBool("}) ? in : cv;
                }
                if (innerOf("vb6_VariantToDouble", cv, in)) {
                    return hasPrefix(in, {"vb6_ComCallDouble("}) ? in : cv;
                }
                return cv;
            };
            if (target.find("VB6_SA_AT(BSTR,") != std::string::npos
                || target.find("VB6_SA_ND_AT2(BSTR,") != std::string::npos) {
                convertedValue = "vb6_CStrStrict(" + value + ")";
            } else if (target.find("VB6_SA_AT(int32_t,") != std::string::npos
                       || target.find("VB6_SA_AT(int16_t,") != std::string::npos
                       || target.find("VB6_SA_AT(uint8_t,") != std::string::npos
                       || target.find("VB6_SA_AT(LONG,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(int32_t,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(int16_t,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(uint8_t,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(LONG,") != std::string::npos) {
                convertedValue = "vb6_VariantToLong(" + value + ")";
            } else if (target.find("VB6_SA_AT(double,") != std::string::npos
                       || target.find("VB6_SA_AT(float,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(double,") != std::string::npos
                       || target.find("VB6_SA_ND_AT2(float,") != std::string::npos) {
                convertedValue = "vb6_VariantToDouble(" + value + ")";
            } else if (!currentReturnVar_.empty() && target == currentReturnVar_
                       && !currentReturnCType_.empty()) {
                // Fix 092f: 赋值目标是当前过程的返回变量 → 按返回 C 类型提取 Variant
                // 值. 返回变量不在 UDT 字段/数组元素判定内 (inferUdtFieldVb6Type
                // 对 vb6_ret_X 返回 Unknown) → 之前直接赋值触发 C2440:
                //   cHttpClient 399: Function ReturnBody() As Byte() 内
                //     ReturnBody = Inst.ResponseBody
                //     → vb6_ret_ReturnBody = vb6_VariantFromComResult(...)
                //       (vb6_VARIANT → vb6_SafeArray1D*).
                std::string retCt092f = currentReturnCType_;
                retCt092f.erase(std::remove(retCt092f.begin(), retCt092f.end(), ' '),
                                retCt092f.end());
                if (retCt092f == "vb6_SafeArray1D*") {
                    convertedValue = "vb6_VariantToSafeArray1D(" + value + ")";
                } else if (retCt092f == "BSTR") {
                    convertedValue = "vb6_CStrStrict(" + value + ")";
                } else if (retCt092f == "void*") {
                    // 账 #305 第49刀: RHS 已是**裸对象指针读** (vb6_ComGetObjectProp / vb6_ComCallObject
                    // 返回 IDispatch* 本体, 见 vb6com_wrap.c / §1896) 时直递 —— 它本就是 void*。
                    // 旧形一律套 `vb6_VariantToObjectVal(vb6_VARIANT)` 假定右值是整只 VARIANT 槽,
                    // 对裸对象读出就成 C2440 "void*→vb6_VARIANT"。真语料 VBWebView2:
                    //   Property Get DefaultDownloadDialogMargin() As APIPOINT  (UDT → void* 返回槽)
                    //     DefaultDownloadDialogMargin = m_oWebView11.DefaultDownloadDialogMargin
                    // 仅接管这一格此前必 C2440 的组合; 右值真是 VARIANT 槽时 (其它函数读) 仍套解包器。
                    if (value.rfind("vb6_ComGetObjectProp(", 0) == 0
                        || value.rfind("vb6_ComCallObject(", 0) == 0) {
                        convertedValue = value;
                    } else {
                        convertedValue = "vb6_VariantToObjectVal(" + value + ")";
                    }
                } else if (retCt092f == "double" || retCt092f == "float") {
                    convertedValue = "vb6_VariantToDouble(" + value + ")";
                } else if (retCt092f == "intptr_t") {
                    convertedValue = "vb6_VariantToLongPtr(" + value + ")";
                } else if (retCt092f == "int32_t" || retCt092f == "int16_t"
                           || retCt092f == "uint8_t" || retCt092f == "LONG"
                           || retCt092f == "int64_t") {
                    convertedValue = "vb6_VariantToLong(" + value + ")";
                }
            } else {
                // Fix 084n: UDT 字段目标 — 按字段 Vb6Type 转换 Variant RHS
                // (如 cZipArchive 的 .FileName As String ← vb6_VariantArrayGet(...)
                //  → vb6_VariantToString; uBuf.MaxMatch As Long ← At() → vb6_VariantToLong)
                Vb6Type udtFieldT = inferUdtFieldVb6Type(node.target.get(), &udtFieldIsArray114);
                if (udtFieldIsArray114) {
                    // UDT 动态数组成员 (= 元素类型) ← Variant: 必须取回载体, 不能按
                    // 元素档压成 Long。`m_Items(Index).ImgArr = SrcImg` 实测。
                    convertedValue = "vb6_VariantToSafeArray1D(" + value + ")";
                } else if (udtFieldT == Vb6Type::String) {
                    convertedValue = "vb6_CStrStrict(" + value + ")";
                } else if (udtFieldT == Vb6Type::LongPtr) {
                    convertedValue = "vb6_VariantToLongPtr(" + value + ")";
                } else if (udtFieldT == Vb6Type::Long || udtFieldT == Vb6Type::Integer
                           || udtFieldT == Vb6Type::Byte || udtFieldT == Vb6Type::Boolean
                           || udtFieldT == Vb6Type::ULong) {
                    convertedValue = "vb6_VariantToLong(" + value + ")";
                } else if (udtFieldT == Vb6Type::Double || udtFieldT == Vb6Type::Single
                           || udtFieldT == Vb6Type::Currency || udtFieldT == Vb6Type::Date) {
                    convertedValue = "vb6_VariantToDouble(" + value + ")";
                } else if (udtFieldT == Vb6Type::Object) {
                    convertedValue = "vb6_VariantToObjectVal(" + value + ")";
                } else if ((static_cast<uint16_t>(udtFieldT) & static_cast<uint16_t>(Vb6Type::Array))
                           == static_cast<uint16_t>(Vb6Type::Array)) {
                    convertedValue = "vb6_VariantToSafeArray1D(" + value + ")";
                }
                // 若已按 UDT 字段类型转换, 跳过已知变量集合检测
                if (convertedValue != value) {
                    // UDT 字段转换已完成
                } else {
                // 检查已知 Long/Double/ByteArray 变量
                std::string checkName = target;
                if (checkName.substr(0, 4) == "me->") checkName = checkName.substr(4);
                if (checkName.size() > 4 && checkName[0] == '(' && checkName[1] == '*'
                    && checkName.back() == ')') {
                    checkName = checkName.substr(2, checkName.size() - 3);
                }
                std::string lower = checkName;
                std::transform(lower.begin(), lower.end(), lower.begin(), ::tolower);
                if (knownLongPtrVars_.count(lower)) {
                    convertedValue = "vb6_VariantToLongPtr(" + value + ")";
                } else if (knownLongVars_.count(lower)) {
                    convertedValue = "vb6_VariantToLong(" + value + ")";
                } else if (knownDoubleVars_.count(lower)) {
                    convertedValue = "vb6_VariantToDouble(" + value + ")";
                } else if (knownObjectVars_.count(lower)) {
                    // Fix 045: Object (void*) target + Variant value → extract object
                    convertedValue = "vb6_VariantToObjectVal(" + value + ")";
                } else if (knownByteArrayVars_.count(lower)
                           || classByteArrayMembers_.count(lower)) {
                    // Fix 062: Byte array target + Variant value → extract SafeArray1D*
                    // Fix 140: 改用 vb6_VariantToByteArray — Variant 持字符串时按
                    // VB6 语义转字节数组 (旧 SafeArray1D 版本对字符串返回 NULL,
                    // 会清空 m_Caption → 右侧卡片空白).
                    convertedValue = "vb6_VariantToByteArray(" + value + ")";
                } else if (knownClassVars_.count(lower)) {
                    // Fix 086 + Fix <vbeclipse> rev5: 类类型目标 (vb6_cls_X*) + Variant值
                    // → 提取对象指针。
                    // ⚠ rev5: 原式是 `(*)vb6_VariantToObjectVal(v)`, **漏了剥壳**。
                    // 工程类的 Variant 里装的是 `vb6_ComObject` 包装器 (AddPerspective
                    // 里 `vb6_ComObject_FromInstance(...)` 造的), `pdispVal` 指向包装器
                    // 而**不是** vb6_cls_Perspective 本体。直接当类指针用 = 把包装器
                    // 的第一个字段 (vtable 槽) 当成 m_Fields 之类去解引用。
                    // 实测 play78.exe: `Set l_Perspective = m_Perspectives.Item(id)`
                    // 之后 `l_Perspective.Folders.Contains(...)` 崩在
                    // vb6_List_Contains+0xB6, 而 vb6_UBound 打印出
                    // `sig=0x640045 et=7602281` —— 那是 BSTR "Ed..." 的字节,
                    // 因为 m_Folders 槽被前一个成员 (m_PerspectiveId 的 BSTR) 盖住。
                    // 正确口径与 cgen_base_type.cpp 的 deliverToClassSlot 同一口径:
                    // 先取 pdispVal, 再 vb6_ComObject_GetInstance 剥出裸实例。
                    // (GetInstance 对外部 COM 对象返回 NULL = 等效 Nothing, 与 VB6 一致。)
                    convertedValue = "(vb6_cls_" + cIdent(knownClassVars_[lower])
                                   + "*)vb6_ComObject_GetInstance("
                                     "vb6_VariantToObjectVal(" + value + "))";
                } else if (knownArrays_.count(lower)) {
                    // Fix 086: 数组目标 (vb6_SafeArray1D*) + Variant值 → 提取数组
                    convertedValue = "vb6_VariantToSafeArray1D(" + value + ")";
                } else if (node.target && node.target->kind == ASTNodeKind::IdentifierExpr) {
                    auto& id = static_cast<IdentifierExpr&>(*node.target);
                    std::string idLower = id.name;
                    std::transform(idLower.begin(), idLower.end(), idLower.begin(), ::tolower);
                    if (knownLongPtrVars_.count(idLower)) {
                        convertedValue = "vb6_VariantToLongPtr(" + value + ")";
                    } else if (knownLongVars_.count(idLower)) {
                        convertedValue = "vb6_VariantToLong(" + value + ")";
                    } else if (knownDoubleVars_.count(idLower)) {
                        convertedValue = "vb6_VariantToDouble(" + value + ")";
                    } else if (knownObjectVars_.count(idLower)) {
                        convertedValue = "vb6_VariantToObjectVal(" + value + ")";
                    } else if (knownByteArrayVars_.count(idLower)
                               || classByteArrayMembers_.count(idLower)) {
                        // Fix 140: 同前 — 字符串 Variant 需转字节数组.
                        convertedValue = "vb6_VariantToByteArray(" + value + ")";
                    } else if (knownClassVars_.count(idLower)) {
                        // Fix 086 + Fix <vbeclipse> rev5: 同上方 knownClassVars_ 分支
                        // —— 类槽必须经 vb6_ComObject_GetInstance 剥出裸实例, 不能把
                        // ComObject 包装器当类指针 (实测 play78.exe 的 l_Perspective)。
                        convertedValue = "(vb6_cls_" + cIdent(knownClassVars_[idLower])
                                       + "*)vb6_ComObject_GetInstance("
                                         "vb6_VariantToObjectVal(" + value + "))";
                    } else if (knownArrays_.count(idLower)) {
                        // Fix 086: 数组目标 (vb6_SafeArray1D*) + Variant值
                        convertedValue = "vb6_VariantToSafeArray1D(" + value + ")";
                    }
                }
                // Fix 161f: 上述集合在**每个过程入口被 clear** (见 cgen_decl_func.cpp:48
                // 起), 模块级标量 (如 `Private m_lvHWnd As Long`) 进过程后就没有了集合
                // 条目, 上述判定全落空 → 生成 `m_lvHWnd = vb6_VariantFromComResult(...)`
                // → C2440 "无法从 vb6_VARIANT 转换为 int32_t"
                // (extlist MListViewEx LVSortK `m_lvHWnd = lv.hWnd` 实测)。
                // 模块级变量仍在符号表里, 回查声明类型补一次提取。
                if (convertedValue == value && node.target
                    && node.target->kind == ASTNodeKind::IdentifierExpr) {
                    switch (inferExprType(*node.target)) {
                    case Vb6Type::Long: case Vb6Type::ULong: case Vb6Type::Integer:
                    case Vb6Type::Byte: case Vb6Type::Boolean:
                        convertedValue = "vb6_VariantToLong(" + value + ")"; break;
                    case Vb6Type::Double: case Vb6Type::Single:
                    case Vb6Type::Currency: case Vb6Type::Date:
                        convertedValue = "vb6_VariantToDouble(" + value + ")"; break;
                    case Vb6Type::String:
                        convertedValue = "vb6_CStrStrict(" + value + ")"; break;
                    default: break;
                    }
                }
                }
            }
            // 第379格: 整体数组深拷贝之前先剥掉「右侧已是具体档」的多余解包。
            convertedValue = stripDoubleUnwrap378(convertedValue);
            // Fix 170: 整体数组目标 (`A() = expr`) 右侧若非新建载体则深拷贝, 不制造别名
            if (tgtIsWholeArray170)
                convertedValue = wrapWholeArrayAssign(target, convertedValue, node.target.get());
            // ai/009 5.10: 窄整型目标 (`Byte`/`Integer`/`Long`) 收窄赋值前查溢出。
            // 整体数组目标不是整型, narrowCheckAssign 内部按目标类型判掉, 不会套上。
            emitGuardedStore(target + " = " + narrowCheckAssign(node.target.get(), node.value.get(),
                                                             convertedValue) + ";");
        } else {
            // Fix 091l: Variant 目标 ← 具体类型值 (SafeArray1D*/数组载体/标量/COM 结果).
            // C 侧目标是 vb6_VARIANT 结构体, 直接赋 SafeArray1D* 等 → C2440
            // (ToolsLogs: Dim EnumLevelNames As Variant ← Array(...) 物化 _arr_0).
            // vb6_VariantFromValue 是 _Generic 宏: 标量→Variant{Long,Int,Double,Bool,
            // Byte}, BSTR→VariantString, SafeArray1D*→VariantArray, 指针→VariantObject.
            std::string tgtKey091l = target;
            if (tgtKey091l.compare(0, 4, "me->") == 0) {
                tgtKey091l = tgtKey091l.substr(4);
            } else if (tgtKey091l.size() > 4 && tgtKey091l[0] == '(' && tgtKey091l[1] == '*'
                       && tgtKey091l.back() == ')') {
                tgtKey091l = tgtKey091l.substr(2, tgtKey091l.size() - 3);
            }
            std::string tgtLower091l = tgtKey091l;
            std::transform(tgtLower091l.begin(), tgtLower091l.end(),
                           tgtLower091l.begin(), ::tolower);
            bool tgtIsVariant091l = knownVariantVars_.count(tgtLower091l)
                                    || classVariantMembers_.count(tgtLower091l);
            if (!tgtIsVariant091l && !valueIsVariant) {
                tgtIsVariant091l = isVariantSlot(target, nullptr);  // P1.3: ast 不可得 (target 为局部文本)
            }
            if (tgtIsVariant091l && !valueIsVariant && !value.empty()) {
                // Fix 198: 布尔值装箱走 VT_BOOL 而不是 _Generic 的 short 分支.
                value = boxToVariant(node.value.get(), value);
            }
            // Fix 092w: Byte 数组目标 + 具体值 (StrConv/字符串) → 字节数组语义
            if (tgtIsByteArray092w && !tgtIsVariant091l && !value.empty()) {
                // VBMAN cTlsReMaster.pvState / Class_Initialize 用 `m_baRecvBuffer = vbNullString`
                // 清空字节数组，随后 `UBound(m_baRecvBuffer)` 判空。VB6 里这得到一枚**已分配、
                // 零元素**的 Byte()（UBound = -1）；此前 vbNullString 发成 NULL，被
                // vb6_ArrayAssign1D(NULL, NULL) 留成未分配描述符，UBound 按真机语义抛错误 9，
                // 导致 OnReceive/OnSend 每次都落 EH（HTTP 环回无响应）。
                bool rhsEmptyStr = false;
                if (node.value && node.value->kind == ASTNodeKind::IdentifierExpr
                    && Symbol::toLower(static_cast<const IdentifierExpr&>(*node.value).name)
                           == "vbnullstring") {
                    rhsEmptyStr = true;
                } else if (node.value && node.value->kind == ASTNodeKind::LiteralExpr
                           && static_cast<const LiteralExpr&>(*node.value).literalKind
                                  == LiteralKind::String
                           && static_cast<const LiteralExpr&>(*node.value).rawText == "\"\"") {
                    rhsEmptyStr = true;
                }
                value = rhsEmptyStr ? "vb6_SafeArrayCreate1D(vb6_sa_byte, 0, -1)"
                                    : rewriteByteArrayValue(value);
            }
            // Fix 170: 整体数组目标 (`A() = expr`) 右侧若非新建载体则深拷贝, 不制造别名
            if (tgtIsWholeArray170 && !value.empty())
                value = wrapWholeArrayAssign(target, value, node.target.get());
            // C30-11 第七十五刀 (§B223): Double 目标 ← String 右值。真 VB6 走隐式
            // String→Double: 数字串折成数, 其余（含空串）报 **13** 且目标不变。
            // 这一形以前把 BSTR 裸交给 double ⇒ 编译期 C2440（探针 F2 `d = Null & ""` /
            // F3 `d = CStr(Null)`，真引擎两格都是 13）—— 没有存量「编译通过」的依赖可破坏。
            // 只认 Double 目标: Single/Currency 的 C 类型不同, Date 另有 knownDateVars_ 那一道
            // (vb6_DateVal, CDate 口径), 都不在这一刀。
            if (node.value && node.target
                && inferExprType(*node.value) == Vb6Type::String) {
                // 目标是不是 Double：先问语义档，再回查按名表 (局部变量在语义层可能只答
                // Unknown —— F1 那一格就是靠 knownDoubleVars_ 才折成 VariantToDouble)。
                // CS Internet Tools FrmBandwidth: TransferRate (Single) = Format(...) BSTR
                if (inferExprType(*node.target) == Vb6Type::Single) {
                    c_.emitLine(target + " = (float)vb6_NumVal((BSTR)(const void*)(" + value + "));");
                    return;
                }
                bool tgtDbl75 = (inferExprType(*node.target) == Vb6Type::Double);
                if (!tgtDbl75) {
                    std::string t75 = target;
                    if (t75.compare(0, 4, "me->") == 0) t75 = t75.substr(4);
                    if (t75.size() > 4 && t75[0] == '(' && t75[1] == '*'
                        && t75.back() == ')') {
                        t75 = t75.substr(2, t75.size() - 3);
                    }
                    std::transform(t75.begin(), t75.end(), t75.begin(), ::tolower);
                    tgtDbl75 = (knownDoubleVars_.count(t75) != 0);
                }
                if (tgtDbl75) {
                    // 账 #305 §11.140 (第一百五十八刀): 右值已经是**裸 double** 时不再走 BSTR 那一支。
                    //
                    // 撞见的形态 (`.temp/k159/p1`, `Property Get S() As String` = "101"):
                    //     d = o.S  →  vb6_Dbl_AssignFromBSTR(&d, vb6_ComGetDoubleProp(o, L"S"))
                    //     → **C2440**: double 转不成 BSTR。
                    // 两支各说一套: 读口按**目标**档 (Double) 发 DoubleProp，而这一支按**声明**档
                    // (String) 把值当 BSTR 准备去折。与 §11.139 同一条纪律: 判据只认已经发出来的
                    // 那一段文本（真实类型），不信"它应该是什么"。
                    if (isScalarComReadText(value)) {
                        c_.emitLine(target + " = " + value + ";");
                        return;
                    }
                    c_.emitLine("vb6_Dbl_AssignFromBSTR(&" + target + ", " + value + ");");
                    return;
                }
            }
            // ai/009 5.10: 同上, Variant 目标分支同样收窄检查
            emitGuardedStore(target + " = " + narrowCheckAssign(node.target.get(), node.value.get(),
                                                             value) + ";");
        }
    }