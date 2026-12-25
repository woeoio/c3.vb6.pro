// cgen_setlet_set_rhs.inc - visit(SetStmt&) 函数体片段：值侧语义（Variant 容器与包装 / WithEvents 事件连接）
// 由 src/backend/stmt/cgen_setlet.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 322~565 行，逐行未改。

    // Fix 038b-6 + 051 共用: 判定 LHS 是否是 Variant 容器
    // (Variant 变量 / Variant 数组元素 / UDT Variant 字段). Set 到 Variant 容器
    // 语义 = 把对象引用存进 Variant (拷贝/FromValue), 而非提取对象到 typed 指针.
    std::string checkName = target;
    if (checkName.substr(0, 4) == "me->") checkName = checkName.substr(4);
    // Fix 025: 单字母形参的 `(*x)` 不在这里剥 (下面是 4 字符的严格长) —— 剥壳必须看**声明档**:
    // 工程类出参槽 `(*p)` 也是这个形状, 剥了就会被当成 Variant 容器、把 §B218 腿②' 那位主人抢走
    // (第一百一十一刀 A/B 实测: 只按长度剥 ⇒ B187d/B445 两行发码各短 72/3 字节)。
    // 真要认的那一形 (声明确实为 Variant 的 `(*w)`) 由下面 derefVariant111 单独一问。
    if (checkName.size() > 4 && checkName[0] == '(' && checkName[1] == '*'
        && checkName.back() == ')') {
        checkName = checkName.substr(2, checkName.size() - 3);
    }
    std::string targetLower = checkName;
    std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
    bool targetIsVariant = knownVariantVars_.count(targetLower) > 0;
    // Fix 090af: Variant 数组元素 (VB6_SA_AT(vb6_VARIANT, arr, i)) 也是 Variant 容器
    if (!targetIsVariant && checkName.find("VB6_SA_AT(vb6_VARIANT,") == 0) {
        targetIsVariant = true;
    }
    // Fix 091p: 类字段 (me->field) 的 Variant 判定 — knownVariantVars_ 每过程
    // clear(), 类模块字段不在其中 (091m 回灌只覆盖标准模块级变量) → Set
    // m_vUserData = Value 被误判为 typed 目标 → VariantToObjectVal 提取 →
    // C2440 (cWinsock 172: void* → vb6_VARIANT). 字段访问带 me-> 前缀,
    // 用字段集合单独判定, 不污染裸名集合.
    if (!targetIsVariant && target.rfind("me->", 0) == 0
        && classVariantFields_.count(targetLower) > 0) {
        targetIsVariant = true;
    }
    // 第一百一十刀 (§11.91): 类字段的 Variant 槽 —— 从**类外面**写 (`Set c.f = …`) 时,
    // 字段读那一站给目标拼了一枚尾注, checkName 于是带注释, 上面三条按名判定全落空 ⇒
    // 目标被当 typed 槽: 既不装箱也不守卫, 直接发 `c->f … = vb6_ComGetObjectProp(o, …)`
    // ⇒ C2440 (void* → vb6_VARIANT)。真机 P 族: P1 (c.f, 类外) / P2 (me->f, 类内)
    // 都 = 111 / 438 —— 字段一个字不动; P3/P4 控制格必须落槽。
    // 判据问工程级那张类字段表 (§B168 同一问句: 字段档 + 方法/属性否决), **不认文本**。
    bool classVarFieldSlot110_ast110 = false;
    if (node.target && node.target->kind == ASTNodeKind::MemberAccessExpr) {
        auto& maT110 = static_cast<MemberAccessExpr&>(*node.target);
        const std::string clsT110 = maT110.object ? inferClassTypeOfExpr(*maT110.object)
                                                 : std::string();
        if (!clsT110.empty()
            && resolveClassMemberCall(clsT110, maT110.memberName).empty()
            && classFieldIsVariantSlot(clsT110, maT110.memberName)) {
            classVarFieldSlot110_ast110 = true;
        }
    }
    if (classVarFieldSlot110_ast110) targetIsVariant = true;
    // 类内那一形 (`Set f = …` 在类模块里) 的 AST 是裸 IdentifierExpr, 发码是 `me->f` ——
    // 上面那条只认 MemberAccessExpr, 所以这里补上「`me->` + 类字段表」那一条腿
    // (与 Fix 091p 同一张表, 不认文本)。
    const bool classVarFieldSlot110 =
        classVarFieldSlot110_ast110
        || (target.rfind("me->", 0) == 0 && classVariantFields_.count(targetLower) > 0);
    if (classVarFieldSlot110) targetIsVariant = true;
    // 第一百一十一刀 (§11.93): 真机 Q1 `Set w = o.NoSuchProperty`（w = ByRef Variant 形参）
    // 的目标文本是 `(*w)`，恰好 4 个字符 —— 上面那句 `size() > 4` 的剥壳恰好不成立，
    // 目标名带着星号去查表 ⇒ 当 typed 槽发 `(*w) = vb6_ComGetObjectProp(...)`（C2440）。
    // 这里单开一问，剥壳只在**声明确实为 Variant**时生效：
    //   ① 名字在 Variant 表里，不在对象 / 带类型 COM 表里；
    //   ② AST 答得出类名就否决 —— 工程类出参槽 `(*p)`（`p As B187Good`）就是这一形，
    //      与 `class_refcount_authority` 点名那个「出参槽类名问句只许 4 处」的口径也一致
    //      （那一问不在这一站重问一次）。
    bool derefVariant111 = false;
    if (target.compare(0, 2, "(*") == 0 && target.back() == ')') {
        const std::string inner111 = target.substr(2, target.size() - 3);
        if (!inner111.empty() && inner111.find_first_of(" ()->.") == std::string::npos) {
            std::string low111 = inner111;
            std::transform(low111.begin(), low111.end(), low111.begin(), ::tolower);
            derefVariant111 = knownVariantVars_.count(low111) > 0
                && !knownObjectVars_.count(low111)
                && !knownTypedComVars_.count(low111)
                && (!node.target || inferClassTypeOfExpr(*node.target).empty());
        }
    }
    if (derefVariant111) targetIsVariant = true;
    if (std::getenv("C3_DBG_VSET110") && classVarFieldSlot110)
        std::cerr << "[VSET110-DET] tgt=" << target << std::endl;
    // Fix 084n: UDT 的 Variant 字段 (如 ZipFileInfo.SourceFile As Variant)
    // Set .SourceFile = obj → 也需 vb6_VariantFromValue 包装对象指针 (void*→vb6_VARIANT C2440)
    // ai/022 B08f-1 (D37): 但 `As <项目类>` 的 UDT 字段在语义层**也**记成 Variant，而它在 C 里是
    // `vb6_cls_X* h;` —— 再包一层就是把 vb6_VARIANT 结构体灌进指针字段 (C2440, `Set u.h = obj`)。
    // 所以按字段的真实 C 类型否决：只有不是 `vb6_cls_*` 时才当它是 Variant 容器
    // (`void*` 的 COM/Collection 字段维持 Fix 084n 原样，那条路才是它当初的动机)。
    if (!targetIsVariant) {
        const std::string udtFldC = udtFieldCTypeOfTarget(node.target.get());
        if (udtFldC.rfind("vb6_cls_", 0) != 0) {
            targetIsVariant = (inferUdtFieldVb6Type(node.target.get()) == Vb6Type::Variant);
            // <vbeclipse> <VBFlexGridDemo>: 判据看 mapTypeRef 那份**具体 C 类型**,
            // 与 arg_emit / arg_variant 三条 wrap guard 同一份权威 —— VTableHandle.bas
            // `Set VTableIPAOData.OriginalIOleIPAO = This` 一条, 字段声明
            // `As OLEGuids.IOleInPlaceActiveObject`, TLB 命中让 inferUdtFieldVb6Type
            // 兜底成 Variant → 装箱 → 字段 typed ptr 收 VARIANT → C2440。
            // 但"As Variant"字段本身 resolveTypeName 也给 vb6_VARIANT, 装箱是必须的,
            // 不能一并挡掉。所以判据不能只看 typeRefName 是否非空, 要问那份 C 类型。
            if (targetIsVariant) {
                const std::string fldTRN = udtFieldTypeRefNameOfTarget(node.target.get());
                if (!fldTRN.empty()
                    && cTypeForDeclaredTypeName(fldTRN) != "vb6_VARIANT") {
                    targetIsVariant = false;
                }
            }
        }
    }

    // Fix 038b-6: Set 语句中 Variant 值 → 对象引用提取
    // 当 RHS 是 Variant (如 vb6_VariantFromStackVARIANT, vb6_VariantArrayGet,
    // Variant 变量等) 而 LHS 是 typed 对象指针时, 用 vb6_VariantToObjectVal 提取.
    // 使用 cExprIsVariant (C 字符串级) + knownVariantVars_ 检测.
    // Fix 090af: LHS 是 Variant 容器时跳过本步 — Set d(0) = d(0).Root 的 RHS 是
    // VariantFromComResult(ComGetProp(...)) (Variant 值), 应直接拷贝进容器
    // (051 的 vb6_VariantFromValue _Generic Identity 安全处理), 而非先 ToObjectVal
    // 提取 void* 再重包 (多余且二次语义).
    // Fix <vbeclipse> 2026-10-07 (P24-10b 的漏网): `Set o = <晚绑定默认成员>`
    //   (`Set o = d("x")`, d 是晚绑定 Object) 的 RHS 发出来是 vb6_ComCallByDispid(...)
    //   —— 它返回 **VARIANT*** (void*), 不是 IDispatch*。原样塞进对象槽
    //   (`void* o = ...`) 后, 后续任何 .成员 / CallByName 都会把那只 VARIANT 结构体
    //   当 IDispatch 的 lpVtbl 解引用 → 0xC0000005。
    //   实测: tests_github/t2_cases	est_exe_com_bridge —— 打印到 "EXEB:3 got object"
    //   之后 `CallByName o, "Ping", VbMethod` 段错误 (退出码 139; 夜间 GitHub Tests
    //   T0+T1+T2 run 37543812934 的 t2 shard 2/2 就是这一条)。
    //   与 cgen_expr_member_generic_access.inc 的 ByDispid 成员访问**同口径**:
    //   先 vb6_VariantFromComResult 把 VARIANT* 解成 by-value VARIANT, 再交给下面
    //   既有的 vb6_VariantToObjectVal 取 IDispatch* (工程类槽还会再剥一层)。
    //   只动 ByDispid 这一族 —— 具名晚绑定那条路 (`d.Item("x")`) 早在发码时就按目标
    //   类型挑了 vb6_ComCallObject, 实测已发成 `o = vb6_ComCallObject(d, L"Item", ...)`。
    if (!targetIsVariant && value.compare(0, 20, "vb6_ComCallByDispid(") == 0) {
        value = "vb6_VariantFromComResult(" + value + ")";
    }

    {
        bool valueIsVariant = isVariantSlot(value, nullptr);  // P1.3: ast 不可得 (value 为形参)
        if (!valueIsVariant && node.value && node.value->kind == ASTNodeKind::IdentifierExpr) {
            auto& id = static_cast<IdentifierExpr&>(*node.value);
            std::string idLower = id.name;
            std::transform(idLower.begin(), idLower.end(), idLower.begin(), ::tolower);
            if (knownVariantVars_.count(idLower)) valueIsVariant = true;
        }
        if (valueIsVariant && !targetIsVariant
            && value.find("vb6_VariantToObjectVal") == std::string::npos) {
            // Fix <vbeclipse> rev5: LHS 是**工程类**变量 (vb6_cls_X*) 时, 光取
            // pdispVal 不够 —— Variant 里装的是 vb6_ComObject 包装器, 必须再经
            // vb6_ComObject_GetInstance 剥出裸实例, 否则把包装器当类指针用。
            // 实测 play78.exe: `Set l_Perspective = m_Perspectives.Item(PerspectiveId)`
            // (ucPerspective.ctl ShowPerspective) 生成 `l_Perspective =
            // vb6_VariantToObjectVal(vb6_List_Item(...))`, 随后
            // `l_Perspective.Folders.Contains(...)` 崩在 vb6_List_Contains+0xB6,
            // vb6_UBound 打出 `sig=0x640045 et=7602281` —— 那是 BSTR "Ed..." 的
            // 字节, 因为 m_Folders 槽其实读到的是前一个成员 (m_PerspectiveId) 的 BSTR。
            // 判据 = "LHS 这个槽收不收工程类实例指针", 两个来源:
            //   ① knownClassVars_ —— 局部/模块级/形参的工程类变量 (含 `Dim x As C`)
            //   ② currentReturnCType_ —— `Property Get Foo() As C` 里的 `Set Foo = ...`,
            //      LHS 是 vb6_ret_Foo, **不在**任何变量表里 (实测 ucPerspective.ctl
            //      `Property Get ActivePerspective() As Perspective` 的
            //      `Set ActivePerspective = Perspectives.Item(...)` 就是这一型:
            //      未剥壳 → ActivePerspective 返回包装器 → ShowPerspective 里
            //      `l_Perspective.Folders` 读垃圾 → "No active perspective!" 模态框)
            // 与 cgen_base_type.cpp 的 deliverToClassSlot 同一口径 (那边已经在剥)。
            // void* (Object) 目标维持原样: 那是真 IDispatch 语义, 不该剥。
            std::string setLhs = target;
            if (setLhs.rfind("me->", 0) == 0) setLhs = setLhs.substr(4);
            std::string setLhsLower = setLhs;
            std::transform(setLhsLower.begin(), setLhsLower.end(), setLhsLower.begin(), ::tolower);
            auto itCls = knownClassVars_.find(setLhsLower);
            if (itCls != knownClassVars_.end() && !itCls->second.empty()) {
                value = "(vb6_cls_" + cIdent(itCls->second) + "*)vb6_ComObject_GetInstance("
                        "vb6_VariantToObjectValChecked(" + value + "))";
            } else if (!currentReturnVar_.empty() && target == currentReturnVar_
                       && currentReturnCType_.compare(0, 8, "vb6_cls_") == 0) {
                value = "(" + currentReturnCType_ + ")vb6_ComObject_GetInstance("
                        "vb6_VariantToObjectValChecked(" + value + "))";
            } else {
                value = "vb6_VariantToObjectValChecked(" + value + ")";
            }
        }
    }

    // 账 #305 §B216 格② (#404): `Set <Variant 槽> = <工程内实例>` 这一站以前**连表都不问** ——
    // 裸实例指针直接交给下面的 _Generic, 指针臂把它投成对象档。第一百一十八刀的真跑读数
    // (E03/E11/E15, .build/k820out/): vt=9 看着像 VT_DISPATCH 而 pdispVal 是一枚裸 `vb6_cls_X*`
    // ⇒ TypeName 答 "Object"、晚绑定 stderr `vb6_ComCall: method "Twice" not found` + 空答。
    // 现在与泛对象槽问**同一位主人** (唯一发码处 boxIntoLateSlot): 装箱成功交回的是包装器 (void*),
    // 下面那一站的 _Generic 正好走 vb6_VariantObject = 真 IDispatch; 交回原样的形态 (认不出工程类 /
    // 值自己就是槽 / 宿主句柄 / 已剥壳) 一字不变。
    // 账 #305 第二百四十八刀: 右值**自己就是一枚 Variant 表达式**时不许进装箱那一站。
    //   格② 这一站问的是「目标是不是 Variant 槽」, 没问右值那一侧; 而唯一发码处
    //   boxIntoLateSlot 的负条件只按 C **文本**问「是不是槽」(cExprIsVariant) —— 一枚
    //   `As Variant` 的形参在 C 里的形状就是个裸名, 文本那一问答不出 ⇒ 它把整只
    //   vb6_VARIANT 结构体当成裸实例指针交给 vb6_ComObject_FromBorrowedInstance
    //   (而那一位头一件事是 `*(void**)instance` 回填 __comObj = 往结构体首格写)。
    //   实测 ComCtlsDemo Builds/ListView/LvwListItem.cls:504
    //   `Set PropShadowListSubItems(SubItemIndex).Tag = Value`
    //   (Property Set FListSubItemProp(ByVal … ByVal Value As Variant);
    //    目标字段 Tag As Variant ⇒ 走的就是格② 这一站)
    //   ⇒ LvwListItem.c:778 C2440「无法从 vb6_VARIANT 转换到 void *」+ C2198。
    //   VB6 侧语义也支持这道闸: `Set <Variant 槽> = <Variant 变量>` 是**复制那一枚
    //   Variant** (引用照旧), 不是把右值再包一层包装器。
    //   判据问 AST 那一侧的主人 isDefinitelyVariantExpr (与 With 那一站同一问句),
    //   不在这里另抄一份"名字像不像 Variant"的表。
    if (targetIsVariant && node.value && !isDefinitelyVariantExpr(*node.value)) {
        value = boxIntoLateSlot(value, node.value.get());
    }

    // Fix 051: Set 语句中 void* → vb6_VARIANT 包装
    // 当 LHS 是 Variant 变量 (如 vb6_ret_Xxx, Dim x As Variant) 而 RHS 是
    // void* (对象指针, 如 vb6_ComCallObject, 类字段访问, vb6_VariantToObjectVal 等) 时,
    // 用 vb6_VariantFromValue 包装. vb6_VariantFromValue 是 _Generic 宏:
    //   - void* → vb6_VariantObject (包装对象指针)
    //   - vb6_VARIANT → vb6_VariantIdentity (no-op, 安全)
    // 因此始终包装是安全的, 只需避免对已包装的表达式双重包装.
    // Fix 090af: targetIsVariant 判定上移共用 (含 Variant 数组元素 LHS).
    // P3 缺口①: 目标是 **Variant 槽** 时 VB6 给 13 Type mismatch (READINGS P1 表
    // T1/T3/T10/T15/T17)。与上面那半 (目标 Object ⇒ 424) 是同一个 RHS 的两种落点。
    // 判据取自**改前**的 C 文本 (装箱前问, 免得 vb6_VariantFromValue 把名字改掉);
    // 非阵列档 helper 原样返回那一枚, 既有行为一字不动。
    bool setValIsVariantP3 = isVariantSlot(value, nullptr);  // P1.3: ast 不可得 (value 为形参)
    if (!setValIsVariantP3 && node.value && node.value->kind == ASTNodeKind::IdentifierExpr) {
        std::string idLowerP3 = static_cast<IdentifierExpr&>(*node.value).name;
        std::transform(idLowerP3.begin(), idLowerP3.end(), idLowerP3.begin(), ::tolower);
        if (knownVariantVars_.count(idLowerP3)) setValIsVariantP3 = true;
    }
    if (targetIsVariant
        && value.find("vb6_VariantFromValue(") != 0
        && value.find("vb6_VariantFromComResult(") != 0
        && value.find("vb6_VariantBool(") != 0) {
        // 装箱走 boxToVariant 这一权威 (按 VB 类型选档; 未知才让 _Generic 猜)
        value = boxToVariant(node.value.get(), value);
    }
    // 静态可证的数组本体 (Array/Split/Filter/`Variant()` 符号): Variant 目标走同一个
    // 运行期 helper; Object 目标没有"整只 VARIANT"可传, 直接在赋值表达式里报 424
    // (`0` 是空指针常量, 对任何对象目标类型都合法; `On Error GoTo` 下 longjmp 走不到它).
    bool setValIsArrStaticP3 = false;
    if (node.value) {
        bool isArrP3 = false;
        if (isDefinitelyVariantExpr(*node.value, &isArrP3) && isArrP3) setValIsArrStaticP3 = true;
    }
    if (targetIsVariant && (setValIsVariantP3 || setValIsArrStaticP3)) {
        value = "vb6_VariantSetCopyChecked(" + value + ")";
    } else if (!targetIsVariant && setValIsArrStaticP3) {
        value = "(vb6_RaiseError(424, vb6_BSTR_FromStr(L\"Object required\")), 0)";
    }

    // Fix 098: Set 左值是函数调用表达式 → 非左值 (C2106), 且多半缺参 (C2198).
    // VB6 语义: Set FnName = obj 在 FnName 不是当前函数自身时, 是对**别的函数
    // 返回值变量**的误写, VB6 编译器接受但赋值不改变本函数返回值. 等效生成:
    // 求值 RHS 后丢弃 (语义 = 该 Set 不影响任何可见状态).
    // 来源: ToolsJs.NewObj 内 "Set NewArr = MSSC.Eval(\"{};\")" (vbman 源码
    // 疑似笔误, NewArr 是 ParamArray 函数, 生成为 vb6_ToolsJs_NewArr() = ...)
    // → C2198+C2106 (ToolsJs.c:45).
    // 注: 左值 = 当前函数名时 M22 判定已在 emitExpr(IdentifierExpr) 转为
    // currentReturnVar_ (vb6_ret_NewObj), 不会落入本分支.
    {
        bool targetIsCallExpr = !target.empty() && target.back() == ')'
            && target.find('(') != std::string::npos
            && target.compare(0, 4, "me->") != 0
            && target.find("->") == std::string::npos
            && target.find(".") == std::string::npos
            && target.find("[") == std::string::npos
            && target.find("VB6_SA_AT(") != 0
            && !isVariantSlotElemRead(target)
            && target.find("vb6_PA_Get") != 0
            && target.find("prop_get_") == std::string::npos
            && target.find("prop_let_") == std::string::npos
            && target.find("prop_set_") == std::string::npos;
        if (targetIsCallExpr) {
            // 左括号前必须全是标识符字符 (排除 wb6_ComCall(...) 等包装调用已
            // 由前面的 tryRewriteCOMLvalue/链式写分支处理的情况兜底)
            size_t lp = target.find('(');
            bool isPlainFn = true;
            for (size_t ci = 0; ci < lp; ci++) {
                char ch = target[ci];
                if (!std::isalnum(static_cast<unsigned char>(ch)) && ch != '_') {
                    isPlainFn = false;
                    break;
                }
            }
            if (isPlainFn && lp > 0 && target.compare(0, 4, "vb6_") == 0) {
                c_.emitLine("(void)(" + value + ");  /* Set to non-lvalue function ref (Fix 098, VB6 no-op) */");
                return;
            }
        }
    }

    // Fix 179a: Set <Object(void*)目标> = New <工程类> → 创建点包成 IDispatch.
    // 177b 的非遮蔽扩展 (裸结构体指针进 void* 后 ComCall 把首字段当 vtable → AV,
    // 2026-09-21 CI VBMAN cTlsSocket 实证). void* 目标的表示是 IDispatch*
    // (vb6_ComCall 解 lpVtbl / vb6_ReleaseObject Release), 不是 VARIANT*;
    // 不能用 vb6_ComPack_<X>() (返回 VARIANT*, 仅作 COM 实参).
    // ⚠ 账 #305 §B216 格①: 这一句**发码**已经搬进唯一发码处 boxIntoLateSlot (cgen_base_type.cpp),
    // 那一形认得 New 就交拥有型; typed 目标照旧保持裸指针, Variant 目标走上面格② 那一站。
    bool fix179bUnwrapped = false;
    {
        // 「这枚目标槽是不是后期绑定的泛对象槽 (void* 里该装 IDispatch*)」——
        // 唯一发码处与登记表那一问**同一问**，所以收成一条 lambda 问一次:
        //   me-> 字段 → classVoidFieldMap_ (driver 预扫描, 含 As Object / As New)
        //   其余      → knownObjectVars_   (本过程登记过的晚绑定变量/参数)
        auto lateBoundSlotTarget = [&]() -> bool {
            if (target.rfind("me->", 0) == 0) {
                if (!classVoidFieldMap_) return false;
                auto itV = classVoidFieldMap_->find(moduleName_);
                return itV != classVoidFieldMap_->end()
                    && itV->second.count(targetLower) > 0;
            }
            // 账 #305 §11.104 (第一百二十二刀): 声明档是**工程类**的槽不是泛对象槽。
            // 逼出这一问的是实测 (.temp/k122/shape): knownObjectVars_ 里混着别的类的
            // `As Object` **字段名** (未限定), 局部名一旦撞上就误答 ——
            //   Dim k1 As FC : Set k1 = New FC  ⇒ k1 = Unbox(FC_New())                (对)
            //   Dim b  As FC : Set b  = New FC  ⇒ b = Unbox(FromInstance(desc, FC_New()))
            // 后者把**拥有型包装器**写进 vb6_cls_FC* 槽: 包装器再没有主人 (槽里装的是裸实例),
            // 而 vb6_cls_FC_Release 见 me->__comObj 非空就 "wrapper owns teardown" 直接返回
            // ⇒ 实例永久存活 (.temp/k122/fieldprobe 的 C0 臂: seed=31 全程无 Terminate)。
            // 另两臂读数同形但无害: 包装器带 __comObj 后类 Release 不再拆 (读法同上)。
            // 问 AST 而不是名字表: 拿不到类名时 (As Object / Variant) 照旧落到下面那条。
            if (node.target && !inferClassTypeOfExpr(*node.target).empty()) return false;
            // 账 #305 §11.105 (第一百二十三刀): **非 me 接收者**的成员访问对象槽 —— `q.O`
            // (q 是局部/形参/模块级工程类变量) 与 With 体的 `_vb6_with_N->O`。
            // 实测 (.temp/k122/fieldprobe FProbe6): 不加这一臂时 `Set x.A = y`(y 是声明档
            // FC 局部) 把裸 vb6_cls_FC* 直写进 void* 槽 ⇒ `TypeName(x.A)` 答 "Object"
            // (VB6 答 "FC"), 且槽里拿不到 IDispatch, 晚绑定成员调用必落空。
            // 判据复用发码自带的标记而不另开名单: `field voidptr` 只由成员读的 void* 字段
            // 那一支追加 (cgen_expr_member_class_fallback.inc); 外部 COM 字段进装箱站后会被
            // classHasCoClassDesc / 已有包装器两道闸挡回, 行为不变。
            if (targetLower.find("field voidptr") != std::string::npos) return true;
            return knownObjectVars_.count(targetLower) > 0;
        };

        // 进站时的值 (下面几条臂会改写 value, 登记表那一问要吃**原样**那一枚)
        const std::string rawSrcForReg = value;

        bool wrappedBy179a = false;   // 行内 New 那一形交回**拥有型**包装器
        bool boxedHere = false;       // 装箱腿: 借用型包装器
        // 账 #305 §B216 格①: 两臂归一 —— Fix 179a 原来在这一处手抄的
        // `(vb6_cls_<X>_New())` 文本判据与那句拥有型发码一起搬进了唯一发码处 boxIntoLateSlot
        // (它按同一形认出新实例、交拥有型, 其余交借用型), 站点这一处只剩**一问**:
        // 这枚目标槽是不是后期绑定的泛对象槽。表外那一档 (工程类不占运行期 coclass 表那行)
        // 两臂现在也答同一个: 交**原样** —— 台账 #443 原先写的「归一成交 Nothing」已由本机
        // A/B 推翻, 两处实物与理由记在 cgen_base_type.cpp 那一格 (尺 .build/k842_ab.py)。
        if (!targetIsVariant && node.value && lateBoundSlotTarget()) {
            value = boxIntoLateSlot(value, node.value.get());
            // 下面那张登记表要问「这一站刚交的是不是包装器」: 唯一发码处交出的只有这两枚形状
            // (前缀判据用 rfind(…, 0), 不写长度字面量 —— 那一族的坑是恒假也不报错)。
            boxedHere = value.rfind("(void*)vb6_ComObject_FromBorrowedInstance(", 0) == 0;
            wrappedBy179a = value.rfind("(void*)vb6_ComObject_FromInstance(", 0) == 0;
        }

        // 登记表的口径: wrappedComVars_ 记的是「这个名字**最后一次** Set 进去的是不是
        // 一枚包装器」—— 只有那一次交的是包装器才许登记，交了别的东西 (裸实例 / 外部
        // IDispatch / Nothing) 一律注销。收不拢就会留一枚过期答案给三处读者:
        //   Set o = New Foo          → 登记 (179a 交的是包装器)
        //   Set o = CreateObject(…)  → 这一站既不装箱也不注销 ⇒ 表里还挂着"o 装着包装器"
        //   If o Is Nothing          → 拿着旧答案去 GetInstance 一枚活着的外部 IDispatch
        //                              ⇒ 认不出 vtable ⇒ 交回 NULL ⇒ **真对象被判成 Nothing**
        // 原来只有 `Set x = Nothing` 一条注销, 那本来就是这条规则的一个特例。
        // 复制 (`Set v2 = v1`, v1 装着包装器) 也算"最后一次交的是包装器" —— 槽里换的
        // 就是同一枚指针，不登记会让读者② / ③ 在 v2 上漏一次剥壳。
        if (!targetIsVariant) {
            bool holdsWrapper = wrappedBy179a || boxedHere
                || (lateBoundSlotTarget() && varHoldsComWrapper(rawSrcForReg));
            if (holdsWrapper) wrappedComVars_.insert(targetLower);
            else              wrappedComVars_.erase(targetLower);
        } else {
            // Variant 槽里的值是 vb6_VARIANT 那份存储，不是裸包装器指针 —— 名字不许进
            // 登记表 (否则读者② / ③ 会把它当指针剥壳)。`Set v = Nothing` 那半直译自这里。
            wrappedComVars_.erase(targetLower);
        }

        // 账 #305 §B187 装箱腿的读者①: Set <typed 工程类**局部/形参**目标> = <装箱过的
        // 泛对象变量> → 剥回裸实例。Fix 179b 只接了 me-> 字段那一格 (且限类模块), 局部
        // 那一格漏着: 装箱腿把这枚变量的内容从裸实例换成了包装器, 原样赋给 typed 目标
        // 就是把包装器当实例用 (读字段整排错位)。判据问 varHoldsComWrapper (唯一那张
        // 登记表), 目标类名问 knownClassVars_ (与 Fix 084g / deliverToClassSlot 同一条)。
        {
            std::string srcBoxed = value;
            if (srcBoxed.size() >= 2 && srcBoxed.front() == '(' && srcBoxed.back() == ')') {
                srcBoxed = srcBoxed.substr(1, srcBoxed.size() - 2);
            }
            if (!targetIsVariant && varHoldsComWrapper(srcBoxed)
                && target.rfind("me->", 0) != 0) {
                auto itTgtCls = knownClassVars_.find(targetLower);
                if (itTgtCls != knownClassVars_.end() && !itTgtCls->second.empty()) {
                    value = "(vb6_cls_" + cIdent(itTgtCls->second) + "*)"
                          + unwrapComVarExpr(srcBoxed);
                }
            }
        }
        // Fix 179b: Set <typed工程类目标> = <179a包装的Object变量> → 解包回裸实例
        // (仅 wrappedComVars_ 登记的变量; 限类模块, .bas 不 include vb6comserver.h)
        std::string src179 = value;
        if (src179.size() >= 2 && src179.front() == '(' && src179.back() == ')') {
            src179 = src179.substr(1, src179.size() - 2);
        }
        if (isClassModule_ && target.rfind("me->", 0) == 0
            && !src179.empty()
            && src179.find_first_of(" ()+*/,") == std::string::npos
            && !targetIsVariant) {
            // 账 #305 §B187: 「这枚源变量此刻装着包装器吗」收成一条问句
            // (varHoldsComWrapper) —— 别名复制、类槽实参交付、`Is` 同一性那三站问的
            // 就是同一句话，这里不再手抄「lowercase + 剥 me-> + 查表」那一段。
            if (varHoldsComWrapper(src179)) {
                std::string tgtClass179;
                if (classTypedFieldMap_) {
                    auto itT179 = classTypedFieldMap_->find(moduleName_);
                    if (itT179 != classTypedFieldMap_->end()) {
                        auto itF179 = itT179->second.find(targetLower);
                        if (itF179 != itT179->second.end()
                            && itF179->second.rfind("COM:", 0) != 0) {
                            tgtClass179 = itF179->second;
                        }
                    }
                }
                if (!tgtClass179.empty()) {
                    c_.emitLine(target + " = (vb6_cls_" + cIdent(tgtClass179)
                        + "*)vb6_ComObject_GetInstance((void*)" + src179
                        + ");  /* Set (Fix 179b: wrapped Object -> typed instance) */");
                    fix179bUnwrapped = true;
                }
            }
        }
        // (原来这条 "Set Nothing 清除跟踪" 已并入上面那条"最后一次 Set 交的是不是包装器"
        //  —— Nothing 那一形本来就落在它的 else 分支上，两条并着就是一处问。)
    }

    if (!fix179bUnwrapped) {
        // Fix <vbeclipse> rev16: `Set <Variant 数组元素> = x` 走"接管"语义。
        // 原先只发裸 `slot = value` —— 既不释放槽里旧值 (漏), 又是 identity 浅拷贝
        // (与借用方共用同一只 BSTR / 同一个 Dispatch, 借用方一 Clear 槽即悬垂)。
        // 对照同一函数的非 Set 路径: 它至少发了 vb6_VariantClear + 浅拷贝;
        // 本条把两条路径并到 vb6_VariantAssign (Clear + 深拷贝 / AddRef)。
        // 实测 List.cls: `Set m_Items(i) = m_Items(i - 1)` 之后
        // `Set m_Items(i - 1) = Nothing` 会把两只槽共用的那只 BSTR 放掉。
        /* Fix 296 / 3b 最后一格: Set 语句的**右值**那一问同样要过实例入口。
           `Property Get Container` 的返回槽那句**也是 Set 语句** —— 行尾那个标记就是证据
           (目标侧是 vb6_ret_Container, 所以上面那道目标闸正确地没碰它, 但右值
           `Extender.Container` 还是那枚裸全局)。ComCtlsDemo 实测 66 处。
           换道放在发码**之前**, 下面 targetIsVariantArraySlot 那一支的 VariantAssign
           包装、以及写侧那一支的 (void*)(intptr_t) 都照旧套在外面 —— 与 4a 同款。 */
        value = extenderMemberReadExpr(value);
        bool targetIsVariantArraySlot =
            (target.compare(0, 7, "VB6_SA_") == 0
             && target.find("(vb6_VARIANT,") != std::string::npos);
        if (targetIsVariantArraySlot) {
            // 第一百零九刀 (§11.89): 真机 N1 `Set va(0) = o.NoSuchProperty` ⇒ `va(0)=111` err=438
            // （目标一个字都不写）。这一支以前直接发 `vb6_VariantAssign(&<slot>, <boxed>);  /* Set */`，
            // 缺读报 438 之后照样把槽清成空值（本机旧读数 `va(0)=`）。
            // 与赋值位/Set 裸变量位同一条规则；槽是**借来**的存储 ⇒ 仍走 VariantAssign（深拷贝），
            // 临时量自有时才自己收回（Dispatch 的 AddRef 一进一出，账是平的）。
            if (node.value && exprHasLateBoundComRead(node.value.get())) {
                const std::string gv109 = "_e" + std::to_string(stmtAbortSeq_++);
                const std::string tv109 = "_vs" + std::to_string(tempCounter_++);
                const bool owns109 = variantRhsOwnsValue(node.value.get(), value);
                if (std::getenv("C3_DBG_VSET108"))
                    std::cerr << "[VSET109] slot tgt=" << target << std::endl;
                c_.emitLine("const int32_t " + gv109 + " = vb6_ErrSerial();");
                c_.emitLine("vb6_VARIANT " + tv109 + " = vb6_VariantEmpty();");
                c_.emitLine("if (vb6_ErrSame(" + gv109 + ")) { " + tv109 + " = " + value
                            + "; }");
                c_.emitLine("if (vb6_ErrSame(" + gv109 + ")) { vb6_VariantAssign(&" + target
                            + ", " + tv109 + "); }");
                if (owns109) c_.emitLine("vb6_VariantClear(&" + tv109 + ");");
            } else {
                c_.emitLine("vb6_VariantAssign(&" + target + ", " + value + ");  /* Set */");
            }
        } else if (target.rfind("vb6_Extender_", 0) == 0) {
            /* Fix 296 / 3a 的**镜像**, 但走的是**另一条**发码路径: Property Set 存取器体
               (`Public Property Set Container(ByVal Value As Object)`) 的那句赋值由
               visit(SetStmt&) 发出, 不是 visit(AssignmentStmt&) —— 所以 3a 那道闸
               (cgen_assign_host_pseudo.inc) 压根够不着, 66 处
               `vb6_Extender_Container = Value;` (line-tail Set marker not pasted: it would close this comment early) 一路活到今天。
               成员名直接取发射符号的后缀 = 表里那一行的 rtl 列, ExtenderField 按
               _wcsicmp 匹配, 所以 `vb6_Default` 那行 name/rtl 不同拼法也对得上。 */
            c_.emitLine("vb6_UC_SetExtenderMember(L\""
                        + escapeWideCString(target.substr(std::string("vb6_Extender_").size()))
                        + "\", (void*)(intptr_t)" + value + ");"
                        "  /* Extender.<prop> = v (per-instance, Set stmt) */");
        } else if (targetIsVariant) {
            // 账 #305 第一百九十四刀: 本过程声明这一格是 Variant 槽 ⇒ 上面那条 boxToVariant
            // 已经把它装进去了; 工程类那条腿只认**声明是工程类**的槽。knownClassVars_ 全程
            // 不清空, 别的过程里同名的类局部会漏进来 (VbEclipse ucPerspective.Refresh:
            // `Dim l_ucFolder As Variant` 拿到 ClosePerspective 的同名 `As ucFolder` ⇒
            // `vb6_cls_ucFolder* __clsold = l_ucFolder;` = cl C2440 + AddRef(C2172/C2083))。
            // 第一百零八刀 (§11.87): 真机 M2 `Set v = o.NoSuchProperty` ⇒ `v=111` err=438
            // （目标一个字都不写）。Set 这一站以前直接发 `v = <boxed>;  /* Set */`，
            // 缺读报 438 之后照样把空值塞进 v（本机旧读数 `v=`）。
            // 只接**裸变量**目标（`v`）——数组元素那一支在上面先走了（未量，不猜）；
            // `me->字段` / UDT 字段槽 / 解引用形同样未量，仍走下面的原路。
            // 第一百一十一刀 (§11.93): 真机 Q1/Q3 = 111/438 —— 「解引用槽 `(*w)`」与
            // 「With 块 / UDT 走 `->` 的字段槽」同样是一处**真存储**, 与裸变量同一条规则:
            // 读数失败 ⇒ 槽里一个字不动。旧判据把「含 ( 或 ->」一律排到裸赋那条路 ——
            // 后果就是本刀那两格 (Q3 槽被清空、Q1 连装箱都没有)。
            // 判据改成「目标是不是一次**纯粹的左值求值**」: `(*w)` 与「`->` 前没有括号」
            // 两形都纯; 只把**带函数调用**的目标 (`Add(…)->Image`, 求值两次有副作用)
            // 留在原路。
            const bool pureLvalue111 = [&]() -> bool {
                if (target.compare(0, 2, "(*") == 0 && target.back() == ')')
                    return target.find(')', 2) == target.size() - 1;
                const size_t mem111 = target.rfind("->");
                const size_t lp111 = target.find('(');
                return lp111 == std::string::npos
                    || (mem111 != std::string::npos && lp111 > mem111);
            }();
            const bool plainVar108 = target.compare(0, 7, "VB6_SA_") != 0 && pureLvalue111;
            // 第一百一十刀 (§11.91): 类字段 Variant 槽 —— 真机 P1/P2 与裸变量位同一条规则
            // (读数失败 ⇒ 槽里一个字不动); P3/P4 控制格必须落槽。槽是**真存储**, 覆写前
            // 先退旧值 (以前 me-> 那一形连旧值都不退, 只发一句裸 `me->f = <boxed>`)。
            // 守卫两枚成功时临时量是**移**进槽里的 ⇒ 不自己收回。
            if (classVarFieldSlot110) {
                if (node.value && exprHasLateBoundComRead(node.value.get())) {
                    const std::string gv110 = "_e" + std::to_string(stmtAbortSeq_++);
                    const std::string tv110 = "_vs" + std::to_string(tempCounter_++);
                    if (std::getenv("C3_DBG_VSET110"))
                        std::cerr << "[VSET110] class field tgt=" << target << std::endl;
                    c_.emitLine("const int32_t " + gv110 + " = vb6_ErrSerial();");
                    c_.emitLine("vb6_VARIANT " + tv110 + " = vb6_VariantEmpty();");
                    c_.emitLine("if (vb6_ErrSame(" + gv110 + ")) { " + tv110 + " = "
                                + value + "; }");
                    c_.emitLine("if (vb6_ErrSame(" + gv110 + ")) { vb6_VariantClear(&"
                                + target + "); " + target + " = " + tv110 + "; }");
                } else {
                    emitVariantSlotStore(target, value,
                                         variantRhsOwnsValue(node.value.get(), value), false);
                }
            } else if (plainVar108 && node.value && exprHasLateBoundComRead(node.value.get())) {
                if (std::getenv("C3_DBG_VSET108"))
                    std::cerr << "[VSET108] tgt=" << target << std::endl;
                const std::string gv108 = "_e" + std::to_string(stmtAbortSeq_++);
                const std::string tv108 = "_vs" + std::to_string(tempCounter_++);
                c_.emitLine("const int32_t " + gv108 + " = vb6_ErrSerial();");
                c_.emitLine("vb6_VARIANT " + tv108 + " = vb6_VariantEmpty();");
                c_.emitLine("if (vb6_ErrSame(" + gv108 + ")) { " + tv108 + " = " + value
                            + "; }");
                c_.emitLine("if (vb6_ErrSame(" + gv108 + ")) { vb6_VariantClear(&" + target
                            + "); " + target + " = " + tv108 + "; }");
            } else {
                c_.emitLine(target + " = " + value + ";  /* Set */");
            }
        } else {
            // 账 #305 §B218 (甲) 腿②: 目标是一格 typed 工程类槽 ⇒ 走那位主人。
            // 类名两问按 #408 定的次序排: 先问 AST (作用域感知), 落空才问按名那张表。
            // 拿不到类名时维持今天那条裸拷贝。**下标形态从第一百四十刀起也进主人** (走地址
            // 那一臂, 见下面 elemTy140)，仍留在外面的只有**真调用形态** (`dict(key)`)：那种
            // target 不是左值，取不了址，而「下标算术里的副作用算几次」已由第一百三十九刀
            // 量成一句有答案的口径 (两栏都答一次) ⇒ 地址临时量那一臂就是它的答案。
            std::string clsOfSlot = node.target ? inferClassTypeOfExpr(*node.target)
                                                : std::string();
            if (clsOfSlot.empty()) {
                auto itSlot = knownClassVars_.find(targetLower);
                if (itSlot != knownClassVars_.end()) clsOfSlot = itSlot->second;
            }
            // 账 #305 §B218 第一百六十五刀: 槽装的是 legacy 接口视图 ⇒ 本主人不接手
            // (它只会写 `vb6_cls_<名>* 旧 = 目标`，而那一型从没为接口造过 = cl C2440)。
            // 视图那一档今天落回下面那条裸拷贝 —— 与**局部**声明那一路发的一字相同 (实测)。
            if (!clsOfSlot.empty() && slotIsLegacyIfaceView(targetLower)) clsOfSlot.clear();
            // 账 #305 §B218 (甲) 腿②': 目标是**出参槽** `(*p)` (ByRef 形参那座桥的写回站)。
            // 写进去的那一枚由本过程一位局部持有, 而腿④ 会在过程出口放手它 ⇒ 这一格不自己取走
            // 一枚引用, 调用者还看着它时它就已经拆了 (门 #763 实测 = b187 第五臂
            // probe exit=-1073740940, 两台同形)。类名问**右侧**: 出参槽没有类型档 (void*),
            // 只有 RHS 答得出。旧值仍不退 = 出参写回那一格泄漏, 与下标槽同在册。
            bool outSlotClaim = false;
            std::string clsOfRhs;
            if (target.rfind("(*", 0) == 0 && value.find('(') == std::string::npos) {
                clsOfRhs = node.value ? inferClassTypeOfExpr(*node.value) : std::string();
                outSlotClaim = !clsOfRhs.empty();
            }
            // 账 #305 §B218 (甲) 形A (第一百四十四刀): 出参槽那一格**由调用方持有**那一枚引用
            // (调用侧现在是把持有者自己的地址交出来的)，所以覆写 = 取走新的 + **当场退旧**，
            // 与第一百三十九刀⑤栏那句代理读数「落回调用者并当场退旧」同一条口径。
            // 类名问**形参声明档** (classOfProjectRefOutSlot)，不再问右侧那枚文本的形状 ——
            // 下面那条 outSlotClaim 是按「RHS 发码文本有没有括号」分臂的旧判据，同一条语句
            // 换种写法就换一套答案 (New / Nothing / (*q) 三形落裸写、只有裸标识符落腿②′)，
            // 它现在只剩 §B187 那一档 (出参槽是泛对象 / Variant) 还会走到，一字未动。
            const std::string outCls144 = classOfProjectRefOutSlot(target);
            // 账 #305 §B218 (甲) 刀3: 「不 claim」那一臂有两个成因 —— `New <类>`, 以及
            // 工程内过程交回来的那一枚 (自带对价)。问句只有一处: rhsTransfersProjectRef。
            // 第一百三十四刀给它补了第二档 (forViewSlot): 本站的槽装实例 ⇒ 报 false。
            bool rhsTransferred = node.value && node.value->kind == ASTNodeKind::NewExpr;
            if (!rhsTransferred && node.value) {
                rhsTransferred = rhsTransfersProjectRef(*node.value, false);
            }
            // 账 #305 §B218 第一百四十刀: 「带括号就不进主人」那条老闸对**数组元素**不成立 ——
            // VB6_SA_AT(…) 是产出左值的函数式宏 (Fix 113f)，第一百三十九刀量到它今天裸写
            // ⇒ 覆写不退旧值。改走主人的地址那一臂：元素档非空 = 这一形有可寻址的地址临时量，
            // 下标算术仍只算一次；真调用形态 (`dict(key)`) 元素档为空串 ⇒ 维持裸拷贝。
            const std::string elemTy140 = classArraySlotElemType(target);
            // 账 (Outlook2013 左面板 VisualTheme): VB6 的 `Set <接口类型变量> = <对象>`
            // 先按**声明类型** QI, 不符 = 错误 13 —— 工程里那句几乎都在
            // `On Error Resume Next` 里, 于是赋值根本没发生 (实测 VB6: 该循环对
            // CommandBars / DockingPaneManager 一律无效)。C3 发的是裸指针拷贝, 而
            // `Form.Controls` 交给我们的是一枚裸 IDispatch ⇒ 循环里
            // `CtrlCaption.VisualTheme = v` 会一路打到 CommandBars 自己, 把 ribbon
            // 主题改坏 (实测: 整个 ribbon 变黑, 标签条消失)。
            // 判据只有两问, 多一问都不加: 左槽是早期绑定的 COM 接口变量, 右值是一枚
            // **裸对象变量**。其余形状 (成员/下标槽、属性表达式、NULL、_New) 一字不动。
            const Symbol* comTypeCheckSym = nullptr;
            if (!target.empty() && target.find_first_of("(-") == std::string::npos
                && node.value && node.value->kind == ASTNodeKind::IdentifierExpr
                && value != "NULL" && value.find('(') == std::string::npos) {
                auto itTC = knownTypedComVars_.find(targetLower);
                if (itTC != knownTypedComVars_.end() && itTC->second
                    && (itTC->second->kind == SymbolKind::ComClass
                        || itTC->second->kind == SymbolKind::ComInterface)) {
                    std::string vLowTC = value;
                    std::transform(vLowTC.begin(), vLowTC.end(), vLowTC.begin(), ::tolower);
                    if (knownObjectVars_.count(vLowTC) || knownTypedComVars_.count(vLowTC))
                        comTypeCheckSym = itTC->second;
                }
            }
            // 账 #305 第二百零三刀: 这格槽的**声明档**是新式接口视图 (`vb6_ivref_<I>*`) ⇒ 交给视图那两位
            // 主人，别让工程类主人接手 —— 它只会按声明名拼 `vb6_cls_<接口名>_AddRef/_Release`(接口档不发
            // 定义 ⇒ VbEclipse 链接期最后两声)，而且把 `New <实现者>` 的实例指针直接写进视图槽。
            // 第一百六十五刀那道闸只认 legacy 档; 字段档(普通类字段 `me->x` 与 UC 被 globalize 的裸名)
            // 从没进 knownIvrefVars_，所以按名查表那条路对两档都失灵 —— 这里改问**声明档**那一问。
            const std::string ivC231 = clsOfSlot.empty() ? std::string() : ivrefCType(clsOfSlot);
            if (!ivC231.empty() && !procClassFormals_.count(targetLower)) {
                std::string vLow231 = value;
                std::transform(vLow231.begin(), vLow231.end(), vLow231.begin(), ::tolower);
                const bool nil231 = (value == "NULL");
                const bool new231 = !nil231 && value.find("_New(") != std::string::npos;
                const bool cls231 = !nil231 && !new231 && knownClassVars_.count(vLow231) != 0;
                // 账 §56.58：右值本身就是**同一接口**的视图薄指针（形参 / 函数返回 / 局部视图），
                // 它的 C 类型已经是 vb6_ivref_<I>*。当作类实例再取 `&(x)->__iv_IOpt` 会算到
                // 视图结构体上（cl C2039：vb6_ivref_IOpt 没有 __iv_IOpt 成员）。原样写槽 =
                // 槽持有自己那一份引用（AddRef / 退旧由 emitIvrefRefSet 统一做）。
                const std::string ivRhs231 = node.value ? ifaceViewOfExpr(*node.value) : std::string();
                if (!ivRhs231.empty() && ivRhs231 == clsOfSlot) {
                    emitIvrefRefSet(target, clsOfSlot, value, false);
                } else if (new231 || cls231) {
                    // 账 #305 第二百零四刀: 这一发形状挪给唯一主人 ivrefInstanceViewExpr
                    // (与实参站那一条腿同一个答案) —— 逐字节相同，只是不再在站点里现拼。
                    emitIvrefRefSet(target, clsOfSlot,
                                    ivrefInstanceViewExpr(clsOfSlot, value, cls231), new231);
                } else if (nil231) {
                    // 置空那一格由 腿③ 那一站 (cgen_setlet_set_prop.inc) 主持; 这里只兜「同一条
                    // 语句被别的路走到」的那一档 —— 交给同一位主人, 不许落进下面那条 QI 分支
                    // (`NULL->vt` 是 cl C2039)。
                    emitIvrefRefSet(target, clsOfSlot, "NULL", false);
                } else {
                    emitIvrefQiSet(target, clsOfSlot, value,
                                   node.value ? rhsTransfersProjectRef(*node.value, true) : false);
                }
            } else if (!clsOfSlot.empty() && !procClassFormals_.count(targetLower)
                && (target.find('(') == std::string::npos || !elemTy140.empty())) {
                emitClassSlotRefSet(target, clsOfSlot, value, rhsTransferred, false, elemTy140);
            } else if (!outCls144.empty()) {
                emitClassSlotRefSet(target, outCls144, value, rhsTransferred, false);
            } else if (outSlotClaim) {
                emitClassSlotRefSet(target, clsOfRhs, value, rhsTransferred, true);
            } else if (clsOfSlot.empty() && !currentReturnVar_.empty()
                       && target == currentReturnVar_
                       && ctypeIsObjectSlotPtr(currentReturnCType_)
                       && !rhsTransferred && value.size() > 1 && value != "NULL"
                       && value.find('(') == std::string::npos
                       && !localSlotHandsOverRef(value, node.value.get())) {
                // 账 #305 §B218 (甲) 腿②″ (第三百十四刀): 泛对象档的**返回槽**从没主人 ——
                // 靶工程 ImageList.ctl:562 `Set FListImageExtractIcon = UserControl.Picture` 发成裸拷贝,
                // 紧跟着 563 `Set UserControl.Picture = Nothing` 把唯一那一枚退掉 ⇒ 交出去的是已回收的
                // IPictureDisp ⇒ Command2 一点就 0xC0000005 (写进 oleaut32 的 GetIDsOfNames)。
                // 两道负条件各是一个**在册的口径**, 都不在这一站另答一遍:
                //   不带括号 = 右值是一次调用 (`Set ret = MakeOne()`) 时, 被调方按 腿②″/腿② 已经自带
                //     一枚对价 ⇒ 再 claim = 每调用净 +1 (与 rhsTransfersProjectRef 那段同一契约);
                //   !localSlotHandsOverRef = 右值是**本过程的局部**时, 那一枚引用今天靠裸拷贝移交
                //     (C3 不在过程出口放手局部对象格 = §B164 那族账), claim 就是净 +1
                //     (实测 Common.bas PictureFromHandle: 每发图片漏一只 IPicture)。
                // `New` / 工程类返回 / 视图 / Nothing 四形各归各的主人, 这里都不接手。
                emitLateSlotRefClaim(target, value);
            } else if (comTypeCheckSym) {
                // 声明类型 = 类型库里的 coclass 名 (ShortcutCaption); 生成码的槽类型
                // 是该 coclass 的默认接口 (vb6_ComIface__DShortcutCaption*), 与
                // cgen_base_type 的映射同源。RTL 侧按控件类名 (ProgID 尾段) 比对,
                // 只有"本宿主托管的 OCX 控件"那一路才可能返回 NULL —— 其余对象原样通过。
                std::string ifaceNmTC = comTypeCheckSym->name;
                if (comTypeCheckSym->kind == SymbolKind::ComClass
                    && !comTypeCheckSym->comDefaultIfaceName.empty())
                    ifaceNmTC = comTypeCheckSym->comDefaultIfaceName;
                // 右值也是 TypeLib COM 接口变量时，`Set ifaceA = ifaceB` 必须按目标 IID
                // 做 QueryInterface（VB6 语义）；裸指针拷贝会让 IShellItem 冒充
                // IParentAndItem/IShellFolder 等不兼容接口，调到错误 vtable 槽。
                std::string rhsLowQI = value;
                std::transform(rhsLowQI.begin(), rhsLowQI.end(), rhsLowQI.begin(), ::tolower);
                auto itRhsQI = knownTypedComVars_.find(rhsLowQI);
                const Symbol* rhsQiSym = (itRhsQI != knownTypedComVars_.end()) ? itRhsQI->second : nullptr;
                std::string qiIid = comTypeCheckSym->comIidStr;
                if (comTypeCheckSym->kind == SymbolKind::ComClass
                    && !comTypeCheckSym->comDefaultIfaceIid.empty())
                    qiIid = comTypeCheckSym->comDefaultIfaceIid;
                if (rhsQiSym && rhsQiSym->kind == SymbolKind::ComInterface
                    && !rhsQiSym->comIidStr.empty() && !qiIid.empty()) {
                    c_.emitLine("{ void* _vb6_chk = vb6_ComObjectTypeCast(" + value
                                + ", L\"" + comTypeCheckSym->name + "\"); if (_vb6_chk) _vb6_chk = vb6_ComInterfaceCastIid(_vb6_chk, L\""
                                + qiIid + "\"); if (_vb6_chk) { vb6_ReleaseObject((void**)&" + target + "); "
                                + target + " = (vb6_ComIface_" + cIdent(ifaceNmTC)
                                + "*)_vb6_chk; } else { vb6_RaiseError(13, vb6_BSTR_FromStr(L\"Type mismatch\")); } }  /* Set: COM 接口按 IID QueryInterface */");
                } else {
                    c_.emitLine("{ void* _vb6_chk = vb6_ComObjectTypeCast(" + value
                                + ", L\"" + comTypeCheckSym->name + "\"); if (_vb6_chk) "
                                + target + " = (vb6_ComIface_" + cIdent(ifaceNmTC)
                                + "*)_vb6_chk; }  /* Set: 类型不符 = 错误 13 (被 On Error Resume Next 吞掉) */");
                }
            } else if (target == "vb6_UserControl_Font") {
                /* ucTreeView: `Set UserControl.Font = x` 必须当场落进活动 paint DC。
                   裸写全局时没有任何站点把它选进 hDC ⇒ ucTreeViewPlus.ctl 的
                   子文字（小一号字体）与粗体/下划线全静默失效。 */
                c_.emitLine("vb6_UC_SetFont((void*)" + value
                            + ");  /* Set UserControl.Font (DC 字体) */");
            } else if (slotIsLegacyIfaceView(targetLower)) {
                /* 账 #305 §11.103 (第一百二十一刀): legacy 接口视图槽是**按值结构体**
                 * (`vb6_iface_<I> view = {0};`) —— 不是指针。三步那条写法要取址
                 * (`(void**)&view`) 与 void* 互转 ⇒ cl C2440 (实测夹具 k481_sat / SatWorker.c:
                 * "cannot convert from 'vb6_iface_SatIface' to 'void *'")。
                 * 这一档维持裸拷贝, 与改前一字不差; 视图的引用归属另有主人 (腿②)。 */
                c_.emitLine(target + " = " + value + ";  /* Set (legacy 接口视图 = 按值结构体) */");
            } else {
                /* 账 #305 §11.103 (第一百二十一刀, 乙): 兜底那条裸拷贝 = **只拷指针**。
                 * 实测 (.temp/k121/typeprobe): `Set s1 = New TofC : Set s2 = s1` 发成
                 * `s2 = s1;` 不取引用, 随后 `Set s1 = Nothing` 就 vb6_ReleaseObject 把
                 * 唯一那一枚退掉 ⇒ s2 悬垂 (Label="" seed=0 + C3_LATEBIND_MISS
                 * notdispatchable); 三槽同理, 第一枚清掉即销毁。旧值还另有第二面:
                 * 槽里有值时再 Set 一次 = 裸覆写不退 => 泄漏。
                 * VB6 口径三步, 顺序是硬口径 (先取新的再退旧的 ⇒ `Set a = a` 安全):
                 *   取引用 -> 退旧 (置 NULL) -> 写新的
                 * 两枚闸都在 RTL 里: vb6_ComAddRefDispatch / vb6_ReleaseObject 都先问
                 * vb6_ComIsDispatchable (HWND / 裸工程实例指针 / 伪 vtable 全被跳过),
                 * 于是裸拷贝原有的那几档行为一字不变, 只有真 COM/包装器才计数。 */
                const std::string refTmp = "_vref" + std::to_string(refClaimSeq_++);
                /* 取引用那一半有前提: 右值若**自带一枚对价引用** (New / 调用形态 /
                 * 新建包装器 `vb6_ComObject_From*Instance(...)`), 那枚就是交给槽的,
                 * 再 claim = 每发净 +1 ⇒ 槽清空也退不到 0 (实测第一版全局 AddRef:
                 * 探针 Tof 全场 term=0, 连 `Set q = New TofC : Set q = Nothing` 都不销毁)。
                 * 所以只对**裸槽标识符**(拷的是持有者的那一枚)取引用; 退旧那一半对所有
                 * 形状都做 (槽里的旧值就是槽自己的那一枚)。 */
                const bool rhsOwned =
                    rhsTransferred
                    || (node.value && node.value->kind == ASTNodeKind::IndexOrCallExpr)
                    || value.find("vb6_ComObject_From") != std::string::npos
                    /* 账 #305 §11.127 (第一百四十六刀): `Set x = <晚绑定对象>.<属性>` —— 初始化器
                     * 发 `vb6_ComGetObjectProp(o, L"Prop")`。RTL 契约写死「取走 pv->pdispVal 之后
                     * 只 vb6_ComVarFree(pv), 对象引用已转移给调用方」⇒ 槽拿走的就是交回的那一枚,
                     * 再 AddRef = 每发净 +1 (实测 .temp/k146/probe: `Set c = o.Fresh : Set c = Nothing`
                     * 之后 terms 仍 0 —— 新造的实例永不销毁)。与 §11.126 的 With 四口同一口径、
                     * 同一座桥, 只是主人从 With 临时量换成槽自己。 */
                    || value.rfind("vb6_ComGetObjectProp(", 0) == 0
                    || value == "NULL";
                c_.emitLine("{ void* " + refTmp + " = (void*)(" + value + "); "
                            + (rhsOwned ? std::string() : ("vb6_ComAddRefDispatch(" + refTmp + "); "))
                            + "vb6_ReleaseObject((void**)&" + target + "); "
                            + target + " = " + refTmp
                            + "; }  /* Set: 取引用 + 退旧值 (VB6 引用计数口径) */");
            }
        }
    }

    // P6.5: WithEvents变量事件连接
    // Set obj = newInst -> 如果obj是WithEvents变量, 设置事件接收器
    // 跨对象 WithEvents 字段赋值：Set targetObj.Field = New Source / obj
    // 下面那段只认本模块裸变量或 me->field；当外部类给**别的类的** WithEvents 字段赋值
    // （VBMAN cHttpServer: `Set oCallback.Socket = New cTlsReMaster`），源实例的 events 汇
    // 未被接到接收者类 cClientCallback 的 Socket_DataArrival 家族处理器，事件形同虚设。
    // 用 driver 预扫描表定位接收者类字段，handler 指向 receiver 实例，回调取该模块已生成的包装器。
    bool crossWithEventsWired = false;
    if (node.target && node.target->kind == ASTNodeKind::MemberAccessExpr
        && classWithEventsFieldMap_) {
        auto& maWE = static_cast<MemberAccessExpr&>(*node.target);
        const std::string recvClsWE = maWE.object ? inferClassTypeOfExpr(*maWE.object) : std::string();
        if (!recvClsWE.empty()) {
            auto itClsWE = classWithEventsFieldMap_->find(Symbol::toLower(recvClsWE));
            if (itClsWE != classWithEventsFieldMap_->end()) {
                const std::string fldLowerWE = Symbol::toLower(maWE.memberName);
                auto itFldWE = itClsWE->second.find(fldLowerWE);
                if (itFldWE == itClsWE->second.end())
                    itFldWE = itClsWE->second.find("m_" + fldLowerWE);
                if (itFldWE != itClsWE->second.end()
                    && Symbol::toLower(moduleName_) != Symbol::toLower(recvClsWE)) {
                    const WithEventsFieldInfo& weInfo = itFldWE->second;
                    std::string ownerWE = target;
                    size_t arrowWE = ownerWE.rfind("->");
                    if (arrowWE != std::string::npos) {
                        ownerWE = ownerWE.substr(0, arrowWE);
                    } else {
                        size_t dotWE = ownerWE.rfind('.');
                        if (dotWE != std::string::npos) ownerWE = ownerWE.substr(0, dotWE);
                    }
                    const std::string srcStructWE = "vb6_cls_" + cIdent(weInfo.sourceClass);
                    const std::string sinkNameWE = "vb6_events_" + cIdent(weInfo.sourceClass);
                    const std::string srcVarWE = "__src48_x_" + fldLowerWE;
                    c_.emitLine("if (" + target + ") {");
                    c_.indent();
                    c_.emitLine(srcStructWE + "* " + srcVarWE + " = (" + srcStructWE + "*)" + target + ";");
                    c_.emitLine("if (!" + srcVarWE + "->events) " + srcVarWE + "->events = ("
                                + sinkNameWE + "*)vb6_Alloc(sizeof(" + sinkNameWE + "));");
                    c_.emitLine("if (" + srcVarWE + "->events) " + srcVarWE + "->eventsOwned = "
                                + srcVarWE + "->events;");
                    c_.emitLine("if (" + srcVarWE + "->events) {");
                    c_.indent();
                    c_.emitLine(srcVarWE + "->events->handler = (void*)" + ownerWE + ";");
                    for (const auto& evtName : weInfo.sourceEvents) {
                        bool handledWE = false;
                        for (const auto& hEvt : weInfo.handledEvents) {
                            if (Symbol::toLower(hEvt) == Symbol::toLower(evtName)) {
                                handledWE = true;
                                break;
                            }
                        }
                        std::string cbWE = "NULL";
                        if (handledWE) {
                            cbWE = "vb6_evt_wrap_" + cIdent(recvClsWE) + "_"
                                   + fldLowerWE + "_" + cIdent(evtName);
                        }
                        c_.emitLine(srcVarWE + "->events->on" + cIdent(evtName) + " = " + cbWE + ";");
                    }
                    c_.dedent();
                    c_.emitLine("}");
                    c_.dedent();
                    c_.emitLine("}");
                    crossWithEventsWired = true;
                }
            }
        }
    }
    {
        // 账 §56.48: **类成员**的 WithEvents 变量, 这一站的 target 文本是 "me->m_Src",
        // 而登记表的键是**裸变量名** "m_src" ⇒ 改前那一下查表必然落空 ⇒ 事件汇从来没接上线
        // (PD 的 m_ZipArchive_BeforeExtract 因此从不触发: pdCBZ.cls:322 处理器是死的,
        //  "解压前改掉文件名"那一路整条不生效)。模块级那一路 target 本来就是裸名, 一字未动。
        // 剥前缀只认 "me->" 一种形状 (本仓库既有写法, 见 cgen_setlet.cpp:321 等):
        //   查表 / 汇名 / 处理器名 一律用**裸名**;
        //   赋值那一行仍用**完整 target** ("me->m_Src" 才是对的 C 表达式)。
        std::string weVarName = target;
        if (isClassModule_ && weVarName.compare(0, 4, "me->") == 0) weVarName = weVarName.substr(4);
        std::string targetLower = weVarName;
        std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
        auto itWE = knownWithEventsVars_.find(targetLower);
        if (!crossWithEventsWired && itWE != knownWithEventsVars_.end()) {
            std::string sourceClass = itWE->second;
            std::string sinkName = "vb6_events_" + cIdent(sourceClass);
            // 查找源类符号，区分内部类与外部COM类
            auto* srcClsSym = symTab_.lookup(sourceClass);
            if (srcClsSym && srcClsSym->kind == SymbolKind::Class) {
                // 内部类 WithEvents: 把源实例的 `events` 指针接到一枚**汇**上。
                //
                // 账 §56.48 三处设计:
                //  (甲) **类成员**那一路 (target 带 "me->"): 汇必须**逐源实例一份**。函数内
                //       static 汇会被同类的多个实例共用, 后一个实例的 Set 把 handler 抢走 ⇒
                //       前一个实例的事件派发到别人身上 (串台)。所以汇改成**堆上**、由**源实例**
                //       持有 (源类的 `events` 字段指着它), 源实例出厂时连汇一起放手
                //       (cgen_com.cpp 的 _Destroy 那一腿)。
                //       另: 汇里的 handler 是**宿主实例** ("me") —— 处理器体里的 `me->…` 靠它;
                //       改前那一路根本没接上线, 处理器是死的 (PD 的 m_ZipArchive_BeforeExtract)。
                //  (乙) 模块级那一路 (handler = NULL, 没有实例可指) 维持原来的函数内 static 汇,
                //       一字未动 —— 那一路的形态被 PD 等语料冻结着, 不动最省事。
                const bool weMember48 = isClassModule_ && weVarName != target;
                // .cls 模块里 WithEvents 变量必是**字段** (VB6 的类模块没有全局变量) ⇒ target
                // 带 "me->" 前缀。裸名 = **局部变量**撞了同名字段 ⇒ 那不是那一枚 ⇒ 不接线
                // (落进静态汇那一支的话, 那一支的 handler 是 NULL ⇒ 处理器会以空宿主被调)。
                //
                // 账 §56.48 追加: 源类若在 **UC (.ctl) 那一路** ⇒ 也不接线。那一路的包装器
                // 按值、处理器按地址 (既有形状, 本来就对不上 —— 详见
                // ucTreeView/ClsTreeExplorer.cls 的 `Private WithEvents cTVP As ucTreeViewPlus`),
                // 把汇接上线 = 把那个既有不一致**接活** ⇒ 运行期拿错指针。
                // 判据问驱动下发的「工程内 .ctl 模块名」那张表 (唯一来源, 见 collectControlModuleNames)。
                const bool srcUcLane48 =
                    knownControlModuleNames_.count(Symbol::toLower(sourceClass)) > 0;
                const bool weSkip48 = isClassModule_ && (!weMember48 || srcUcLane48);
                if (weSkip48) {
                    // 不是那一枚 (局部撞名 / 源类在 UC 那一路) ⇒ **一个字都不发**
                    // (与改前同形: 查不到就不接, 连空壳 if 都不留)。
                } else {
                c_.emitLine("if (" + target + ") {");
                c_.indent();
                if (weMember48) {
                    // 逐源实例一份的汇: 堆上, 归源实例所有 (源实例出厂时放手)。
                    const std::string srcStruct48 = "vb6_cls_" + cIdent(sourceClass);
                    const std::string srcVar48 = "__src48_" + targetLower;
                    c_.emitLine(srcStruct48 + "* " + srcVar48 + " = (" + srcStruct48 + "*)" + target + ";");
                    c_.emitLine("if (!" + srcVar48 + "->events) " + srcVar48 + "->events = ("
                                + sinkName + "*)vb6_Alloc(sizeof(" + sinkName + "));");
                    // 账 §56.48: 归本实例所有那枚汇另记一格 (eventsOwned) —— 出厂只放它,
                    // 不放 `events` (UC 那一路把 `events` 指向函数内 static 汇, 那是别人的内存)。
                    c_.emitLine("if (" + srcVar48 + "->events) " + srcVar48 + "->eventsOwned = "
                                + srcVar48 + "->events;");
                    c_.emitLine("if (" + srcVar48 + "->events) {");
                    c_.indent();
                    c_.emitLine(srcVar48 + "->events->handler = (void*)me;");
                    // 为源类的每个事件接上回调指针 (没有对应处理器的接 NULL = 静默, VB6 语义)
                    for (auto& evtName : srcClsSym->eventNames) {
                        std::string handlerName = weVarName + "_" + evtName;  // VB6: obj_Click
                        auto* handlerSym = symTab_.lookup(handlerName);
                        std::string cb = srcVar48 + "->events->on" + cIdent(evtName) + " = ";
                        cb += handlerSym ? evtWrapperName(targetLower, evtName) : std::string("NULL");
                        c_.emitLine(cb + ";");
                    }
                    c_.dedent();
                    c_.emitLine("}");
                } else {
                    // 生成静态事件接收器实例
                    c_.emitLine("static " + sinkName + " " + targetLower + "_sink = {");
                    c_.indent();
                    // handler: 模块级没有实例可指 ⇒ NULL (那一路的处理器体不碰 me)
                    c_.emitLine(".handler = NULL,");
                    // 为源类的每个事件生成回调指针
                    for (auto& evtName : srcClsSym->eventNames) {
                        // 账 §56.48: 处理器名用**裸变量名** (VB6: obj_Click) —— 类成员那一路的
                        // target 带 "me->" 前缀, 直接拼会得到 "me->m_Src_BeforeExtract" 那种
                        // 查不到的串 ⇒ 改前回调槽恒为 NULL。
                        std::string handlerName = weVarName + "_" + evtName;  // VB6: obj_Click
                        // 查找处理器函数符号 (用lookup跨模块查找)
                        auto* handlerSym = symTab_.lookup(handlerName);
                        std::string cbField = ".on" + cIdent(evtName) + " = ";
                        if (handlerSym) {
                            // 生成包装函数名: vb6_evt_<EventName>_wrap_<varName>
                            std::string wrapperName = evtWrapperName(targetLower, evtName);
                            cbField += wrapperName;
                        } else {
                            cbField += "NULL";
                        }
                        c_.emitLine(cbField + ",");
                    }
                    c_.dedent();
                    c_.emitLine("};");
                    // WithEvents 变量在 C 侧声明为 void* (类实例统一用对象指针表示),
                    // 直接生成 "var->events" 会触发 C2223 ("->" 的左侧必须指向结构/联合)。
                    // 必须先 cast 回具体类结构体指针, 与 cgen_expr.cpp 中 void* 成员访问同机制。
                    c_.emitLine("((vb6_cls_" + cIdent(sourceClass) + "*)" + target + ")->events = &"
                                + targetLower + "_sink;");
                }
                c_.dedent();
                c_.emitLine("}");
                }
            } else if (srcClsSym && srcClsSym->kind == SymbolKind::ComClass && srcClsSym->comHasSourceIface) {
                // P13.23: External COM WithEvents
                std::string iidStr = srcClsSym->comSourceIfaceIid;
                std::string iidInit = emitGuidInitializer(iidStr);
                // Static declarations at function scope (before the if block)
                c_.emitLine("static int " + targetLower + "_evt_cookie = 0;");
                c_.emitLine("static const char* " + targetLower + "_evt_iid = \"" + iidStr + "\";");
                if (!iidInit.empty()) {
                    c_.emitLine("static const IID " + targetLower + "_evt_iid_struct = " + iidInit + ";");
                }
                c_.emitLine("if (" + target + ") {");
                c_.indent();
                c_.emitLine("if (" + targetLower + "_evt_cookie != 0) {");
                c_.indent();
                c_.emitLine("vb6_ComUnadvise((IUnknown*)" + target + ", " + targetLower + "_evt_iid, " + targetLower + "_evt_cookie);");
                c_.emitLine(targetLower + "_evt_cookie = 0;");
                c_.dedent();
                c_.emitLine("}");
                if (srcClsSym->comSourceIfaceIsDispOnly) {
                    // dispinterface: use existing IDispatch sink
                    std::vector<std::string> dispids;
                    std::vector<std::string> callbacks;
                    for (auto& evtName : srcClsSym->eventNames) {
                        std::string handlerName = target + "_" + evtName;
                        auto* handlerSym = symTab_.lookup(handlerName);
                        if (handlerSym) {
                            std::string evtLower = Symbol::toLower(evtName);
                            auto itDispId = srcClsSym->comEventDispids.find(evtLower);
                            int dispid = (itDispId != srcClsSym->comEventDispids.end()) ? itDispId->second : 0;
                            dispids.push_back(std::to_string(dispid));
                            callbacks.push_back(comEvtWrapperName(targetLower, evtName));
                        }
                    }
                    if (!dispids.empty()) {
                        std::string dispidsVar = targetLower + "_evt_dispids";
                        std::string dispidsInit;
                        for (size_t di = 0; di < dispids.size(); di++) {
                            if (di > 0) dispidsInit += ", ";
                            dispidsInit += dispids[di];
                        }
                        c_.emitLine("static int " + dispidsVar + "[] = {" + dispidsInit + "};");
                        std::string callbacksVar = targetLower + "_evt_cbs";
                        std::string callbacksInit;
                        for (size_t ci = 0; ci < callbacks.size(); ci++) {
                            if (ci > 0) callbacksInit += ", ";
                            callbacksInit += "(void(*)(void*,VARIANT*,int,VARIANT*))" + callbacks[ci];
                        }
                        c_.emitLine("static void (*" + callbacksVar + "[])(void*,VARIANT*,int,VARIANT*) = {" + callbacksInit + "};");
                        std::string sinkVar = targetLower + "_comsink";
                        std::string iidStructRef = iidInit.empty() ? "NULL" : "&" + targetLower + "_evt_iid_struct";
                        // P13.23: handler = 当前类实例(me), 传入包装函数供事件处理器调用
                        std::string handlerExpr = isClassModule_ ? "(void*)me" : "NULL";
                        c_.emitLine("void* " + sinkVar + " = vb6_CreateEventSink(" +
                            dispidsVar + ", (void**)" + callbacksVar + ", " + std::to_string(dispids.size()) +
                            ", " + iidStructRef + ", " + handlerExpr + ");");
                        c_.emitLine("vb6_ComAdvise((IUnknown*)" + target + ", " + targetLower + "_evt_iid, " + sinkVar + ", &" + targetLower + "_evt_cookie);");
                    }
                } else {
                    // vtable source interface: use custom vtable sink
                    std::string sinkVar = targetLower + "_comsink";
                    std::string sinkHandlerExpr = isClassModule_ ? "(void*)me" : "NULL";
                    c_.emitLine("void* " + sinkVar + " = vb6_vsink_" + targetLower + "_create(" + sinkHandlerExpr + ");");
                    c_.emitLine("vb6_ComAdvise((IUnknown*)" + target + ", " + targetLower + "_evt_iid, " + sinkVar + ", &" + targetLower + "_evt_cookie);");
                }
                c_.dedent();
                c_.emitLine("}");
            }
        }
        // 窗体 WithEvents: Set w = New frmX / Nothing 时接上/断开窗体事件分发器
        // (窗体是单实例 HWND, 事件按模块名桥接到宿主模块的 w_Event 处理器)。
        auto itWEF = knownWithEventsFormVars_.find(targetLower);
        if (itWEF != knownWithEventsFormVars_.end()) {
            const std::string formName = itWEF->second;
            const std::string setFn = "vb6_form_events_set_" + cIdent(formName);
            const std::string dispatchFn = "vb6_evt_form_" + targetLower;
            const std::string hostExpr = isClassModule_ ? "(void*)me" : "NULL";
            c_.emitLine("{ extern void " + setFn
                        + "(void* handler, void (*dispatch)(void*, const wchar_t*));");
            c_.emitLine("  if (" + target + ") " + setFn + "(" + hostExpr + ", " + dispatchFn
                        + "); else " + setFn + "(NULL, NULL); }");
        }
    }

    // P16: WithEvents控件变量赋值 - 无需额外操作
    // Set cmd = Command1 → cmd = ctrl_Command1 (HWND拷贝已在赋值行完成)
    // 事件通过WndProc的HWND匹配分发，不需要COM Sink/Advise
    {
        std::string targetLower = target;
        std::transform(targetLower.begin(), targetLower.end(), targetLower.begin(), ::tolower);
        auto itCtrl = knownWithEventsCtrlVars_.find(targetLower);
        if (itCtrl != knownWithEventsCtrlVars_.end()) {
            // 控件WithEvents变量已在赋值行 target = value; 完成HWND拷贝
        }
    }