// cgen_expr_member_class_fallback.inc - 函数体片段：类实例成员 fallback 与函数尾
// 由 src/backend/expr/cgen_expr_member.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 1255~1493 行，逐行未改。

    // Fix <vbeclipse> rev8: 局部判据 —— `node` 是"取某个类成员的属性", 且该成员
    // 的返回类型是 `As Object` (C 侧 void*)。定义在此处是因为要用到 node.object
    // 的 MemberAccessExpr 形态拆解, 而调用点在下方 class_fallback 的通用兜底。
    // `View.View.hWnd` 的 node.object = MemberAccessExpr(View, `View`) ⇒ 宿主类
    // 走 inferClassTypeOfExpr(它的 object) = "View", 成员名 = "View"。
    // 账 §11.291: 接收者文本是“返回对象的调用”时，成员必须晚绑定。
    //
    // 形状判据：`vb6_ComGetObjectProp(` / `vb6_ComCallObject(` 两档 COM 取对象，
    // 或 `vb6_<模块>_prop_get_<名>(...)`（工程类 / UC 属性读，C 侧返回 void*）。
    // ⚠ **必须先排除宿主伪对象**（`Extender`/`Ambient`/`UserControl`/`Parent` 访问器
    // 也长成 `vb6_…_prop_get_…`，晚绑定会把 10 份存量语料的发码文本改掉）。
    auto receiverCallReturnsObject291 = [](const std::string& o) -> bool {
        if (o.empty() || o.back() != ')') return false;
        if (o.rfind("vb6_ComGetObjectProp(", 0) == 0
            || o.rfind("vb6_ComCallObject(", 0) == 0) return true;
        if (o.rfind("vb6_", 0) != 0) return false;
        const size_t pg = o.find("_prop_get_");
        if (pg == std::string::npos) return false;
        // 属性名（`_prop_get_` 之后到 `(` 之前）才是判据所在：
        //   `vb6_ucScrollbar_prop_get_Extender(...)` 才是宿主伪对象访问器，
        //   按模块名前缀排除会漏（模块名是具体 UC 名，不叫 vb6_UC_）。
        const size_t nameBegin = pg + 10;   // strlen("_prop_get_")
        size_t nameEnd = nameBegin;
        while (nameEnd < o.size()
               && (isalnum((unsigned char)o[nameEnd]) || o[nameEnd] == '_')) {
            ++nameEnd;
        }
        const std::string prop = Symbol::toLower(o.substr(nameBegin, nameEnd - nameBegin));
        static const char* kHostPseudoProps291[] = {
            "extender", "parent", "ambient", "usercontrol",
            "controls", "parentcontrols",
        };
        for (const char* p : kHostPseudoProps291) {
            if (prop == p) return false;
        }
        return true;
    };
    // ⚠ node.object 是 ExprPtr (智能指针), 不是裸指针 —— lambda 形参用 ExprPtr。
    auto objIsAsObjectMemberV8 = [this](const ExprPtr& objAst) -> bool {
        if (!objAst) return false;
        if (objAst->kind == ASTNodeKind::MemberAccessExpr) {
            const auto& maV8 = static_cast<const MemberAccessExpr&>(*objAst);
            if (!maV8.object) return false;
            return classMemberReturnsAsObject(inferClassTypeOfExpr(*maV8.object),
                                             maV8.memberName);
        }
        // Fix 246c: **With 块内的 `.X` 是 WithMemberExpr, 不是 MemberAccessExpr** ——
        //   上面那条一个 kind 判断就把整族挡在门外, 于是 `.Picture.Handle` 在
        //   `With Button.ButtonMenus(i)` 里永远走不到 rev8 的 `vb6_ComGetProp` 分支,
        //   掉到最后的 `obj + "." + member` ⇒ C2224 "左侧必须具有结构/联合类型"。
        //   实测 ComCtlsDemo ToolBar.c 7147/7151/7153/7198/7202/7204 共 6 条
        //   (TbrButtonMenu.cls:137 `Property Get Picture() As IPictureDisp`)。
        //   宿主类改从 With 栈顶取 —— 与 inferClassTypeOfExpr 的 WithMemberExpr
        //   分支同一个来源, 不另立一套。
        if (objAst->kind == ASTNodeKind::WithMemberExpr) {
            if (withObjectInfoStack_.empty()) return false;
            const std::string& hostCls = withObjectInfoStack_.back().className;
            if (hostCls.empty()) return false;
            const auto& wm = static_cast<const WithMemberExpr&>(*objAst);
            return classMemberReturnsAsObject(hostCls, wm.memberName);
        }
        // Fix 262: **窗体的控件属性读**里也有返回对象的那几枚 —— 最典型是
        // `Picture` (`vb6_GetControlPicture(hwnd)` → void*, 即 IPictureDisp 的 C 面)。
        //   `ImagePicture.Picture.Handle` 的 node.object 是
        //   MemberAccessExpr(ImagePicture, Picture): 宿主不是类, 上面各分支都捡不到
        //   ⇒ 落 `obj + "." + member` → `vb6_GetControlPicture(hwnd).Handle`
        //   ⇒ C2224 "左侧必须具有结构/联合类型"。
        //   返回 true 后下游改发 `vb6_ComGetProp(<getter>, L"Handle")`
        //   (RTL 的 vb6_ComGetProp 对 HWND/宿主对象有专档, 见 vb6com_invoke.c:409)。
        //   实测 ComCtlsDemo PPStatusBarPanels.pag:1182/1323
        //   (`If Not ImagePicture.Picture Is Nothing Then If ImagePicture.Picture.Handle <> 0`),
        //   PPStatusBarPanels.c 1362/1548。
        if (objAst->kind == ASTNodeKind::MemberAccessExpr) {
            const auto& maC262 = static_cast<const MemberAccessExpr&>(*objAst);
            if (maC262.object && maC262.object->kind == ASTNodeKind::IdentifierExpr) {
                const std::string ctrlName262 = Symbol::toLower(
                    static_cast<const IdentifierExpr&>(*maC262.object).name);
                auto itC262 = knownFormControls_.find(ctrlName262);
                if (itC262 != knownFormControls_.end()
                    && getControlPropReadFn(itC262->second, maC262.memberName)
                           == "vb6_GetControlPicture") {
                    return true;
                }
            }
        }
        return false;
    };

    // Fix 091y: 接收者是**窗体对象值** (C 侧只有一枚 HWND void*) —— 属性读唯一出口是
    // 窗体那张表 (getControlPropReadFn(FrmControlType::Form, …)), 不能拼 `obj.member`。
    // 整编实测 C2224 "左侧必须具有结构/联合类型" ×16, 两种接收者形状:
    //   Interface.GetModalOwner()  ← `Public Function GetModalOwner() As Form`
    //       (Interface.bas:1392) ⇒ 此前 `vb6_Interface_GetModalOwner().hWnd`
    //       (15 处: FileMenu/Saving/Palettes/Printing/Plugin_EZTwain/…)
    //   Forms(0&)                  ← 内置 Forms 集合元素, 发射文本是 vb6_Forms_Item(i)
    //       ⇒ 此前 `vb6_Forms_Item((int32_t)(0L)).hWnd` (OS.bas:1250)
    // 判据刻意两半: ①接收者静态类型是窗体 (Form / 工程窗体模块 / 内置 Forms 元素);
    //   ②成员名在窗体属性表里查得到。两条都成立才改道, 所以不会把 void* COM 对象的
    //   同名成员误抢走 (那类要走晚绑定)。
    auto receiverIsFormValue090 = [this](const ExprPtr& objAst,
                                         const std::string& objText) -> bool {
        // 内置 Forms 集合元素 (Pattern M 发射 vb6_Forms_Item(i)) 就是窗体 HWND。
        if (objText.rfind("vb6_Forms_Item(", 0) == 0) return true;
        if (!objAst) return false;
        const ASTNode* calleeAst = nullptr;
        if (objAst->kind == ASTNodeKind::IndexOrCallExpr) {
            calleeAst = static_cast<const IndexOrCallExpr&>(*objAst).callee.get();
        }
        if (!calleeAst) return false;
        std::string fnName;
        std::string qualMod;
        if (calleeAst->kind == ASTNodeKind::IdentifierExpr) {
            fnName = static_cast<const IdentifierExpr&>(*calleeAst).name;
        } else if (calleeAst->kind == ASTNodeKind::MemberAccessExpr) {
            const auto& ma = static_cast<const MemberAccessExpr&>(*calleeAst);
            fnName = ma.memberName;
            if (ma.object && ma.object->kind == ASTNodeKind::IdentifierExpr) {
                qualMod = static_cast<const IdentifierExpr&>(*ma.object).name;
            }
        }
        if (fnName.empty()) return false;
        const Symbol* fnSym = nullptr;
        if (!qualMod.empty()) fnSym = symTab_.lookup(qualMod + "." + fnName);
        if (!fnSym) fnSym = symTab_.lookup(fnName);
        if (!fnSym || fnSym->variableTypeName.empty()) return false;
        const std::string rtLower = Symbol::toLower(fnSym->variableTypeName);
        return rtLower == "form" || rtLower == "vb.form"
            || knownFormModuleNames_.count(rtLower) != 0;
    };

    // Fix 010r-10: 类实例变量的成员访问 fallback
    // 需要区分: 数据字段(obj->member) vs 方法/属性(vb6_ClassName_MethodName(obj))
    // Fix 011r-1: 用 resolveClassMemberCall 精确解析 (避免原 vb6_cls_ 前缀bug
    // 同时处理Pattern D1 — 跨模块类Public数据字段访问)
    // Fix 014: 链式类成员访问 — 如 me.m_oSocket.Create(...)
    // emitExpr(node.object) 后 obj 可能是 "me->m_oSocket" 这样的 C 表达式,
    // 而 knownClassVars_ 中的 key 注册的只是简单名 "m_osocket" (不带 me-> 前缀),
    // 因此完整 objLower 在 map 中找不到. 此时提取 obj 尾部标识符
    // (即最后一个 "->" 或 "." 之后的标识符) 再做一次 fallback 查找,
    // 即可解析出 obj 的真实类类型, 让方法分发正确工作.
    {
        // Fix 026: 剥掉 (*name) 解引用外层 (ByRef class/UDT 参数 emit 形式为 (*name)).
        // ByRef class 在 C 中是 cls**, (*name) 得 cls*, 应走类成员路径 (obj->member).
        // ByRef UDT 在 C 中是 struct_t*, (*name) 得 struct_t, struct.field 仍正确.
        // 仅剥完整 (*X) 外层; 其他形式 (me->X / a.b / 直接 X) 不动.
        std::string objBase = obj;
        if (objBase.size() > 4 && objBase[0] == '(' && objBase[1] == '*'
            && objBase.back() == ')') {
            objBase = objBase.substr(2, objBase.size() - 3);
        }
        std::string objLower = objBase;
        std::transform(objLower.begin(), objLower.end(), objLower.begin(), ::tolower);
        auto itClassVar = knownClassVars_.find(objLower);

        // Fix 014: 链式成员访问 — 若完整 objLower 找不到, 尝试提取尾部标识符
        // 例: obj = "me->m_oSocket" → trailingLower = "m_osocket"
        //     obj = "vb6_x()->y"     → trailingLower = "y"
        //     obj = "(*p).field"     → trailingLower = "field"
        // Fix <vbeclipse>: 对象表达式是**函数调用结果** (vb6_List_Item(me->m_Tabs, ...))
        // → 禁止尾部标识符回退 (把 m_tabs 误当类实例 → .ViewId 发成 `->ViewId`
        // 且调用实参被丢 → C2039 + C2198). 调用结果整体交给 Variant/COM 通道
        // (P24-04/voidptr_com) 按 rvalue 处理. 仅 `.field` 形态 (结尾是字段名)
        // 才允许 Fix 014 启发式.
        bool objIsCallExpr090 = (!objLower.empty() && objLower.back() == ')');
        std::string trailingLower;
        if (!objIsCallExpr090 && itClassVar == knownClassVars_.end()) {
            size_t lastArrow = objLower.rfind("->");
            size_t lastDot = objLower.rfind('.');
            size_t start = std::string::npos;
            if (lastArrow != std::string::npos && lastDot != std::string::npos) {
                // 取后出现的边界: 对于 "->", '-' 在 pos, 跳过2字符到标识符; 对于 ".", '.' 在 pos, 跳过1字符
                start = (lastDot > lastArrow) ? lastDot + 1 : lastArrow + 2;
            } else if (lastArrow != std::string::npos) {
                start = lastArrow + 2;
            } else if (lastDot != std::string::npos) {
                start = lastDot + 1;
            }
            if (start != std::string::npos && start < objLower.size()) {
                // 跳过非标识符字符 ('>', '*', '(', ')', 空白 等)
                while (start < objLower.size()
                       && !isalnum((unsigned char)objLower[start])
                       && objLower[start] != '_') {
                    start++;
                }
                size_t endPos = start;
                while (endPos < objLower.size()
                       && (isalnum((unsigned char)objLower[endPos])
                           || objLower[endPos] == '_')) {
                    endPos++;
                }
                trailingLower = objLower.substr(start, endPos - start);
            }
            if (!trailingLower.empty()) {
                // 第381格 (VBMAN ActiveX DLL): 接收者是 **UDT 值** 时, 尾段是 UDT 字段名,
                // 不是同名变量。`uFile.Data.dwFileAttributes` 的尾名 "data" 撞上工程里
                // `Data As Dictionary` 的类变量 ⇒ 字段被发成 `uFile.Data->dwFileAttributes`
                // = C2232 (左侧是 struct; VBMAN 实测 19 条)。与下面 knownTypedComVars_
                // 那站的「obj 含 '.' 就跳过尾名匹配」同一条口径, 只是这里改问权威的
                // inferUdtTypeOfExpr。问不到 UDT 的发码逐字节不变。
                const bool recvIsUdt381 =
                    node.object && !inferUdtTypeOfExpr(*node.object).empty();
                auto itTrailing = recvIsUdt381 ? knownClassVars_.end()
                                               : knownClassVars_.find(trailingLower);
                if (itTrailing != knownClassVars_.end()) {
                    itClassVar = itTrailing;
                }
            }
        }

        if (itClassVar != knownClassVars_.end()) {
            // Fix 090a: obj 若是 As New 自动实例化项目类变量 (knownNewVars_, C 存储 void*),
            // 继续访问其成员前需 cast 回具体类指针 ((vb6_cls_X*)obj), 否则 void* 上
            // 直接 -> 触发 C2223 / COM 误 dispatch.
            // 例: cIni 内 Dim FileStream As New cToolsStream → me->FileStream->UseLine
            //     (C2223). 仅当 As New 目标是工程内 Class (kind==Class) 时 cast;
            //     As New 外部 COM (ADODB.Stream, kind==ComClass) 走 COM dispatch 不 cast.
            std::string obj090 = obj;
            if (!trailingLower.empty()) {
                auto itNew090 = knownNewVars_.find(trailingLower);
                if (itNew090 != knownNewVars_.end()) {
                    auto* newClsSym090 = symTab_.lookupModule(itNew090->second);
                    if (newClsSym090 && newClsSym090->kind == SymbolKind::Class) {
                        obj090 = "((vb6_cls_" + cIdent(itNew090->second) + "*)" + obj + ")";
                    }
                }
            }
            // 对象是类实例变量 — 用resolveClassMemberCall查证成员身份
            std::string resolvedFn = resolveClassMemberCall(itClassVar->second, node.memberName);
            // 类虚表 (tB B08d): `Me.<槽>` 的发码落在这里 —— 上面"优先级2"那一支整块在
            // `node.object` 是 IdentifierExpr 的分支里, `Me` 是 MeExpr → 从来进不到那一支, 是本支
            // 按 emit 出来的对象文本 ("me") 认出类实例的。所以两处都得改写, 且这一处必须派发:
            // 派发不了就由 virtDispatchCallee 出诊断, 不留静默直调。
            const std::string directFnFb = resolvedFn;
            const std::string dispatchFnFb = virtDispatchCallee(
                itClassVar->second, node.memberName, obj090, /*mustDispatch=*/true, node.loc);
            if (!dispatchFnFb.empty()) resolvedFn = dispatchFnFb;
            if (!resolvedFn.empty()) {
                // 方法/属性调用: vb6_<className>_<prefix><memberName>(obj)
                // Fix 089h: 值上下文无括号方法引用 (x = obj.ReadLine 或参数内引用)
                // 只发 this → C2198 参数太少 (ReadLine 声明3参). 补默认参数
                // (同 Fix 015 链式值上下文 / With 类 Fix 044a). asCallCallee_
                // (带括号调用) 由外层 IndexOrCallExpr 经 split 补参, 此处不 pad.
                if (!asCallCallee_
                    && directFnFb.find("_prop_") == std::string::npos) {
                    std::vector<ParameterInfo> params89h;
                    bool isBuiltin89h = false;
                    if (findClassMemberCallParams(itClassVar->second, node.memberName,
                                                   params89h, isBuiltin89h)
                        && !params89h.empty() && !isBuiltin89h) {
                        std::string argList89h = obj090;
                        for (size_t i = 0; i < params89h.size(); i++) {
                            const auto& param = params89h[i];
                            argList89h += ", ";
                            std::string defVal89h;
                            if (param.hasDefaultValue && !param.defaultValueExpr.empty()) {
                                defVal89h = param.defaultValueExpr;
                            } else {
                                defVal89h = defaultValueForParam(param);
                            }
                            if (param.isByVal) {
                                argList89h += defVal89h;
                            } else {
                                std::string cType89h = mapType(param.type);
                                if (param.type == Vb6Type::Variant
                                    || param.type == Vb6Type::Empty
                                    || param.type == Vb6Type::Null
                                    || param.type == Vb6Type::Object) {
                                    argList89h += "&(" + cType89h + "){0}";
                                } else {
                                    argList89h += "&(" + cType89h + "){" + defVal89h + "}";
                                }
                            }
                        }
                        for (size_t i = 0; i < params89h.size(); i++) {
                            const auto& param = params89h[i];
                            if (param.isOptional && !param.isParamArray) {
                                argList89h += ", 0";
                            }
                        }
                        lastExpr_ = resolvedFn + "(" + argList89h + ")";
                    } else {
                        lastExpr_ = resolvedFn + "(" + obj090 + ")";
                    }
                } else {
                    lastExpr_ = resolvedFn + "(" + obj090 + ")";
                }
            } else {
                // 非方法/属性 → 数据字段访问: obj->member
                // (此时obj类型为 vb6_cls_<className>*, ->访问可正确编译)
                // Fix 023: 检查该字段是否是 void* (外部 COM 指针). 若是, 在注释中
                // 加入 "voidptr" 标记, 由外层 MemberAccessExpr 的链式 COM 检测2
                // (~line 1477 之后) 识别并切换为 COM dispatch.
                // 例: Db.Rs (Rs As New ADODB.Recordset → C 结构体中 void* 字段)
                //     内层 emit: "Db->Rs  /* class var .Rs field voidptr */"
                //     外层 .EOF 识别 voidptr → vb6_ComGetIntProp(Db->Rs..., L"EOF")
                bool isVoidPtr = false;
                if (classVoidFieldMap_) {
                    auto itV = classVoidFieldMap_->find(itClassVar->second);
                    if (itV != classVoidFieldMap_->end()) {
                        std::string memLower = node.memberName;
                        std::transform(memLower.begin(), memLower.end(),
                                       memLower.begin(),
                                       [](unsigned char c) { return (char)std::tolower(c); });
                        if (itV->second.count(memLower) ||
                            itV->second.count("m_" + memLower)) {
                            isVoidPtr = true;
                        }
                    }
                }
                // Fix 092x: COM 接口字段 (如 cHttpServerRequest.Header As Dictionary)
                // 由 driver 预扫描记入 classTypedFieldMap_, 值为 "COM:<Interface>" 前缀,
                // 而 classVoidFieldMap_ 不含 (isVoidFieldType 为真时被 continue 跳过,
                // 但内置 COM 类走 COM: 前缀分支). 此处一并视为 COM 指针字段并追加
                // "voidptr" 标记, 供外层 MemberAccessExpr (Fix 023, line 2437) 切换为
                // COM dispatch. 例: Request.Header.Exists("Cookie") — 此前无标记 →
                // 外层 Fix 088b inferClassTypeOfExpr 遇 COM: 前缀返回空串 → 落入
                // obj->member 结构体访问 → C2037 (cHttpServer.c 821).
                if (!isVoidPtr && classTypedFieldMap_) {
                    auto itT = classTypedFieldMap_->find(itClassVar->second);
                    if (itT != classTypedFieldMap_->end()) {
                        std::string memLower = node.memberName;
                        std::transform(memLower.begin(), memLower.end(),
                                       memLower.begin(),
                                       [](unsigned char c) { return (char)std::tolower(c); });
                        auto itF = itT->second.find(memLower);
                        if (itF == itT->second.end()) itF = itT->second.find("m_" + memLower);
                        if (itF != itT->second.end()
                            && itF->second.compare(0, 4, "COM:") == 0) {
                            isVoidPtr = true;
                        }
                    }
                }
                // 账 #305 §B172 (第六十三刀): 这一整段「拼字段访问 + 尾注」收进唯一出口
                //   classFieldReadExpr —— 尾注里的档位 (` variant` 那一个词, §B171) 与
                //   字段名规范化 (Fix 092p) 从此只有一个作者, 站点只递"是不是 voidptr"。
                lastExpr_ = classFieldReadExpr(obj090, itClassVar->second, node.memberName,
                                               isVoidPtr, "class var", /*lazyAsNew=*/true);
            }
        // Fix 089b: trailing 变量名匹配在 obj 含 '.' 时跳过 — obj 是 UDT/属性字段链
        // (如 uFile.Data) 时, 尾段 "data" 是字段名而非变量名. 若外部 COM 变量恰好
        // 与 UDT 字段同名 (如 cSSE/cCsv 的 Public Data As Dictionary), trailing 匹配
        // 会误把 UDT 值字段当 COM 指针 → obj->member (C2232: uFile.Data->X).
        // 含 '.' 的链交由 Fix 088c / Fix 085(inferUdtTypeOfExpr) 兜底, 生成正确 . 访问.
        // 形如 me->field / 裸变量名的 trailing (Fix 014 场景) 不受影响.
        } else if (knownTypedComVars_.count(objLower)
                   || (obj.find('.') == std::string::npos && !trailingLower.empty()
                       && knownTypedComVars_.count(trailingLower))) {
            lastExpr_ = obj + "->" + cIdent(node.memberName);
        } else if (node.object && !ifaceViewOfExpr(*node.object).empty()) {
            // 账 #305 §B221 (形②): 接收者的值**已经是接口视图** —— `MakeDirect().Twice(21)`
            // 这种「返回工程内接口的调用」当接收者。下面 Fix 088c 那条会把接口名当工程类名
            // 使，于是发成字段访问 `vb6_Main_MakeDirect()->Twice(21)` (实测两台 C2039:
            // 视图结构体里只有一枚 vt)。正答案是按名那一臂 (cgen_expr_member_obj_dispatch
            // .inc 的 B04 臂) 交给 com_bind 的 vtable 发射 —— 这里只把「接收者不是裸变量」
            // 那一形接进同一条腿，不另写发射。接收者只许求值一次 (Fix 215b 为这件事钉过：
            // 返回对象的调用内部自带 AddRef) ⇒ 借 Fix 090q 的 addPending 通道先落一枚临时量。
            const std::string ivIface221 = ifaceViewOfExpr(*node.object);
            const std::string ivRecv221 = "__ivrecv" + std::to_string(ivrefSetSeq_++);
            c_.addPending(ivrefCType(ivIface221) + " " + ivRecv221 + " = " + obj + ";");
            comObjExpr_ = ivRecv221;
            comMemberName_ = node.memberName;
            ivrefIfaceName_ = ivIface221;
            isComMarker_ = true;
            isEarlyBoundCom_ = false;
            earlyBoundSym_ = nullptr;
            lastExpr_ = ivRecv221;
            return;
        } else if (node.object) {
            // G3-E2: 接收者是 `Mod.Fn` 且 Fn 为**无参**函数时, 值应是**调用结果**,
            //   不是函数地址。这里一次性把 `()` 补齐, 下面两条腿 (成员调用 / 数据字段读)
            //   共用同一个接收者文本 —— 此前只在成员调用那一支补, 字段读于是发出
            //   `vb6_PDImages_GetActiveImage->MainSelection` ⇒ C2223 (left of '->' must
            //   point to struct/union), 实测 PhotoDemon `PDImages.GetActiveImage.PublicField`
            //   共 283 处。值上下文那一支另见 cgen_expr_member_class_module.inc。
            if (findModuleQualifiedNoArgFunction(*node.object)
                && (obj.size() < 2 || obj.compare(obj.size() - 2, 2, "()") != 0)) {
                obj += "()";
            }
            // Fix 088c: AST 层兜底推断 — obj 是 knownClassVars_ 未覆盖的类实例
            // 表达式文本 (prop_get 调用文本 vb6_cY_prop_get_Z(a)、类方法链返回、
            // WithMemberExpr 等). inferClassTypeOfExpr 走 AST 递归
            // (knownClassVars_/classTypedFieldMap_/方法返回类型表), 成功后按类成员
            // 分发, 避免生成 obj'.'member/obj'->'member
            // → C2039 (SendData 不是 vb6_cls_cWinsock 的成员等).
            std::string clsFromAst = inferClassTypeOfExpr(*node.object);
            if (!clsFromAst.empty()) {
                std::string resolvedFn =
                    resolveClassMemberCall(clsFromAst, node.memberName);
                if (!resolvedFn.empty()) {
                    // 类虚表 (ai/022 B08e-6 站点⑩): 接收者是"任意已发码头"。纯读
                    // (`me->m_x` 这类) 与 ⑤ 同法接派发; 含调用的 (链式/属性返回对象) 由
                    // mustDispatch=true 出 VB3027 —— 这一支此前一律静默直调, 正是
                    // D27-13 那类"编得过、虚调用消失"的形状。
                    // 接收者的 `()` 已由本分支开头的 G3-E2 统一补齐 (含 asCallCallee_
                    // 上下文里提前发出的裸函数名)。
                    std::string thisArg088c = "(void*)" + obj;
                    if (!suppressVirtDispatch_
                        && resolvedFn.find("_prop_let_") == std::string::npos
                        && resolvedFn.find("_prop_set_") == std::string::npos) {
                        const std::string dispatchFn088c = virtDispatchCallee(
                            clsFromAst, node.memberName, thisArg088c,
                            /*mustDispatch=*/true, node.loc);
                        if (!dispatchFn088c.empty()) resolvedFn = dispatchFn088c;
                    }
                    if (asCallCallee_) {
                        // 外层 IndexOrCallExpr/CallStmt 前置 this 并补参数
                        pendingChainObj_ = thisArg088c;
                        lastExpr_ = resolvedFn;
                    } else {
                        lastExpr_ = resolvedFn + "(" + thisArg088c + ")";
                    }
                    return;
                }
                // 类中无此成员 → 数据字段
                //
                // Fix 219: 但接收者是 **Variant 载体** (`vb6_VariantFromComResult(...)`
                // 这类, 静态类型是 vb6_VARIANT 值, 不是 vb6_cls_X*) 时, 它压根没有
                // 结构字段可读 —— `obj->member` 必是 C2039 "不是 vb6_VARIANT 的成员"。
                // VB6 语义是在该 Variant 所持 IDispatch 上做后期绑定的属性读。
                // 实测 ComCtlsDemo: CoolBar.ctl:874 `Me.Bands(i).Caption` — 内层
                // `Bands(i)` 已按 Fix 086 走了晚绑定的 Item 调用 (冷知识: 那正是
                // "项目类默认成员" 的既有出口), 于是外层就不能再当结构体字段,
                // 否则同一表达式里一半是 COM 一半是结构体 (整族 135+53 处)。
                if (isVariantCarrierExpr(obj)) {
                    // 第382格 (VBMAN ActiveX DLL): 本节点是**外层调用的 callee** 时不发属性读 ——
                    // `Dic(k).Remove v` 的 `Remove` 是晚绑定的**方法名**, 把它当属性读
                    // 再加一层 "Item" 索引是两条错 (C2172 + 语义)。立晚绑定标记, 实参
                    // 由外层 IndexOrCall/CallStmt 交给 com_bind 那一发 ComCall。
                    if (asCallCallee_) {
                        comObjExpr_ = "vb6_VariantToObjectVal(" + obj + ")";
                        comMemberName_ = node.memberName;
                        isComMarker_ = true;
                        isEarlyBoundCom_ = false;
                        earlyBoundSym_ = nullptr;
                        lastExpr_ = obj;
                        return;
                    }
                    lastExpr_ = lateBoundReadOnVariantCarrier(obj, node.memberName);
                    return;
                }
                // 账 #305 §B172 (第六十三刀): **这一站就是那条被漏掉的成员读**。接收者是
                //   "文本没进 knownClassVars_ 的类实例" —— 实测类形参 `Private Sub UseAll(h As
                //   K63Holder)` 的标识符发成 `(*h)`, 于是走到这里, 而它以前只发裸的
                //   `(*h)->PV` (无尾注) ⇒ §B171 那两半判据都看不见它 ⇒ InStr(h.PV, …) 把整只
                //   vb6_VARIANT 递给 BSTR 形参 = C2440 (两台实测)。现在与上面那一站同出口、
                //   同尾注、同 variant 词。voidptr 那一问刻意仍交 false: 本刀只补"认槽",
                //   不顺手改 COM 指针字段的链式路由 (那是另一问, 台账 §B172 记着)。
                /* ucTreeView: 这一臂此前一律传 false —— `oParent->Parent->Childs`
                   (Node.cls 的 Childs As Collection) 于是不带 "voidptr" 尾注, 外层
                   `.Count` / `.Add` / `.Remove` 直发结构体成员 (C2224)。
                   单级 `DestNode->Childs` 已带尾注且 COM 分派正常 (Form4.c:390 是正例),
                   这里补同一份判据即可对齐。 */
                lastExpr_ = classFieldReadExpr(obj, clsFromAst, node.memberName,
                                               classFieldIsComPtr(clsFromAst,
                                                                  node.memberName),
                                               "class var", /*lazyAsNew=*/true);
                return;
            }
            // Fix 085: 更深嵌套的 UDT 链末端字段访问 (Fix 031 只覆盖直接 UDT 变量).
            // object 仍是 UDT 表达式时, 若 member 为对象字段则追加标记,
            // 由外层 MemberAccessExpr (Fix 085 消费点) 转类方法/COM 路径.
            std::string udtChainType = inferUdtTypeOfExpr(*node.object);
            if (!udtChainType.empty()) {
                lastExpr_ = appendUdtObjFieldMarker(obj, udtChainType, node.memberName);
            // Fix <vbeclipse> rev8: 接收者是**类成员且其返回类型是 As Object** ——
            // `View.View.hWnd` / `l_View.View.Caption` 里中段是
            // `Property Get View() As Object` (View.cls:66), C 侧 vb6_View_prop_get_View()
            // 返回 void*。此前列在这里走 `obj + "." + member` → C2224
            // "左侧必须具有结构/联合类型" ×63 (ucPerspective.c 36 .hWnd /
            // ucFolder.c 11 .Caption / 6 .Icon / modSubClass.c 6 .hWnd)。
            // 语义 = IDispatch 上的属性读, 必须晚绑定。
            } else if (objIsAsObjectMemberV8(node.object)) {
                // 作外层 callee 的成员是晚绑定方法名（如 `With cEngine: .p_CMultiTask.Add 1`）：
                // 此前的属性读形状会被外层无括号实参并入 `vb6_ComGetProp(obj, L"Add", 1)`；
                // 旧 cl 只报 C4020，新 cl (GA) 报 C2197。与 Variant 载体同口径，立 COM 标记，
                // 实参由外层 IndexOrCall/CallStmt 交给 com_bind 发 `vb6_ComCall`。
                if (asCallCallee_) {
                    comObjExpr_ = obj;
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = obj;
                    return;
                }
                lastExpr_ = "vb6_ComGetProp(" + obj + ", L\"" + node.memberName + "\")";
            } else if (isVariantCarrierExpr(obj)) {
                // Fix <vbeclipse>: Variant 表达式 (vb6_List_Item(...) 返回 vb6_VARIANT)
                // 上的 COM 属性读取 → 取回对象后用 ComGetProp 晚绑定, 避免
                // `.ViewId`/`->ViewId` → C2039 (ucTabStrip.c:260 / ucPerspective.c:331).
                // List.* 属函数返回对象型Variant, rfind 兜底 variantPrefixes 表缺失项.
                // Fix 219: 表达式形状挪进 lateBoundReadOnVariantCarrier —— 上面
                // clsFromAst 分支的同一个形状要与这里逐字一致, 不能再各写一遍。
                // 第382格: 作外层 callee 的成员是晚绑定**方法名**（不是属性读）——
                // `Dic(k).Remove v` 以前发成「读属性 Remove 再索引 Item」⇒ C2172。
                if (asCallCallee_) {
                    comObjExpr_ = "vb6_VariantToObjectVal(" + obj + ")";
                    comMemberName_ = node.memberName;
                    isComMarker_ = true;
                    isEarlyBoundCom_ = false;
                    earlyBoundSym_ = nullptr;
                    lastExpr_ = obj;
                    return;
                }
                lastExpr_ = lateBoundReadOnVariantCarrier(obj, node.memberName);
            } else if (receiverIsFormValue090(node.object, obj)) {
                // Fix 091y: 窗体值上的属性读 → 与 `FormMain.hWnd` 正例同一条出口。
                const std::string formReadFn090 =
                    getControlPropReadFn(FrmControlType::Form, node.memberName);
                if (!formReadFn090.empty()) {
                    lastExpr_ = formReadFn090 + "(" + obj + ")";
                } else {
                    lastExpr_ = obj + "." + cIdent(node.memberName);
                }
            } else if (!asCallCallee_ && !suppressVirtDispatch_
                       && isObjectValueSlot(node.object.get(), obj)) {
                // §11.282 (第三百刀): 对象**槽**（数组元素 `a(0)` / 返 `As Object` 的零参过程
                // `F()`）上的晚绑定成员读。真机 P338 M10/M11：这两形对 Nothing 同样报 **91**
                // （目标不动），M19 活 Collection 读得 0。改前它们落到本链最后一条
                // `obj + "." + member`，发出 `VB6_SA_AT(void*, a, 0).Count` /
                // `vb6_GetObj().Count` ⇒ **C2224**（左侧必须具有结构/联合类型）。
                // 位置必须在 receiverIsFormValue090 **之后**：`Function F() As Form` 的
                // `F().hWnd` 真机/旧形是 `vb6_GetControlHwnd(F())`（CI form_value_hwnd）。
                // 左值语境与调用被调方不接：前者要的是目标不是读，后者走 `vb6_ComCall` 站。
                comObjExpr_ = "(void*)vb6_ObjectRequireSet((void*)(" + obj + "))";
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = obj;
            } else if (obj == "vb6_Printer_FontObj()") {
                // b996: `Printer.Font.<member>` — the StdFont pseudo-object is a
                // vb6_ComIface_Font* (field read/write); use pointer member access.
                lastExpr_ = "((vb6_ComIface_Font*)vb6_Printer_FontObj())->" + cIdent(node.memberName);
            } else if (receiverCallReturnsObject291(obj)) {
                // 账 §11.291/§11.29x: 接收者是一枚**返回对象的调用** —— 工程类 / UC 的
                // `vb6_<模块>_prop_get_<名>(...)` 返回 void*，成员在上面不可能有 C 结构。
                // 实测 filterList：`lvFilter.ListItems.Clear` / `...ListItems.Add 0,0,"x"`
                // 此前发 `vb6_X_prop_get_ListItems(...).Clear` ⇒ C2224。
                // ⚠ 判据**不能**只看发码文本前缀（§11.289/290 的教训：宿主伪对象
                // `Extender`/`Ambient`/`UserControl`/`Parent` 的访问器也叫 `vb6_…_prop_get_`，
                // 把它们当 COM 会改掉 10 份存量语料）。receiverCallReturnsObject291 负责
                // 排除那一族。
                comObjExpr_ = obj;
                comMemberName_ = node.memberName;
                isComMarker_ = true;
                isEarlyBoundCom_ = false;
                earlyBoundSym_ = nullptr;
                lastExpr_ = obj;
            } else {
                lastExpr_ = obj + "." + cIdent(node.memberName);
            }
        } else {
            lastExpr_ = obj + "." + cIdent(node.memberName);
        }
    }