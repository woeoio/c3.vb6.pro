// cgen_helpers.inc - CCodeGen 的 private 方法声明段（类体片段）
// 由 src/backend/cgen.hpp 拆出（2026-09-17），在类体内被 #include，非独立头文件。
// 内容 = 原 cgen.hpp 第 616~993 行，逐行未改；类体收尾 `};` 由伞头给出。

    // ---- 类型映射 ----

    // Vb6Type → C类型字符串
    std::string mapType(Vb6Type type) const;

    // Vb6Type → COM vtable 方法参数 C类型字符串 (数组→SAFEARRAY*等)
    std::string mapComType(Vb6Type type) const;

    // IID字符串 {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} → GUID结构体初始化字符串
    std::string emitGuidInitializer(const std::string& iidStr) const;

    // TypeRefPtr → C类型字符串 (非const: P6.3收集COM接口类型名)
    std::string mapTypeRef(ASTNode* typeRef);

    // Fix 081e: Declare函数返回类型映射 - Long/LongPtr → intptr_t (x64指针安全)
    std::string mapDeclareType(ASTNode* typeRef);

    // Fix 010b: 尝试将AST表达式常量折叠为int64_t (用于enum成员值)
    // 成功返回true并设置result, 失败返回false
    bool tryEvalConstInt(ASTNode* expr, int64_t& result);

    // VB6默认值 → C表达式
    std::string defaultValue(Vb6Type type) const;

    // Fix 190: Optional 形参省略时, 按形参传值方式给出缺省实参表达式.
    // ByVal 形参直接给值; ByRef 形参 (C 形参是 T*) 必须给 &(T){缺省值} —— 否则把
    // T 值当 T* 交给被调方, 被调方解引用 (如 String 的 (*p)) 会把 T 的数据首几字节
    // 当指针用: Optional ByRef String 交 vb6_BSTR_Empty() 的 BSTR 值 → 被调方读到
    // BSTR 数据首 4 字节 (L"" 之后的未初始化堆字节) → 在 OLEAUT32 里 AV.
    // explicitDefault 非空时优先用它 (形参自带 `= 常量` 缺省).
    std::string defaultArgForParam(Vb6Type type, bool isByVal,
                                   const std::string& explicitDefault) const;

    // Fix 250: 形参**槽**的缺省值 —— 比 defaultValue(type) 多认一类: 类实例指针槽。
    //   `Optional ByVal RelativeNode As TvwNode` 这类形参, 符号层把类类型折成
    //   Vb6Type::Variant (真类名只在 ParameterInfo::typeRefName 里), 于是
    //   defaultValue(Variant) 给出 `vb6_VariantEmpty()`; 而定义侧按 typeRefName
    //   发出来的是 `vb6_cls_TvwNode*` ⇒ C2440 "无法从 vb6_VARIANT 转换为
    //   vb6_cls_TvwNode *"。
    //     实测 ComCtlsDemo TreeView.ctl:2115
    //       Friend Sub FNodesAdd(ByRef NewNode As TvwNode,
    //                            Optional ByVal RelativeNode As TvwNode, ...)
    //     调用点 TreeView.ctl:767 `Me.FNodesAdd SampleNode, , TvwNodeRelationshipFirst, ...`
    //     (第二实参**省略**) ⇒ TreeView.c 1261/1266/1348/1353 共 4 条 C2440。
    //   VB6 里对象形参省略时就是 Nothing, C 侧即 NULL。判据复用 cParamClassPtrType
    //   (与定义侧同一份 mapTypeRef 映射), 不另立第二套尺。
    std::string defaultValueForParam(const ParameterInfo& p) const;

    // ucTreeView: 按 (类名, 成员名) 判一枚字段是不是 COM 对象指针 (void* / "COM:" 前缀)。
    // 与 cgen_expr_member_class_fallback.inc 内联查的那两问同源, 供 Fix 088c 的 AST
    // 推断臂复用 —— 否则 `oParent->Parent->Childs.Count` 里的中段 Childs 不带
    // "voidptr" 尾注, 外层 .Count/.Add/.Remove 直发结构体成员 (C2224)。
    bool classFieldIsComPtr(const std::string& clsName, const std::string& memberName) const;

    // ucTreeView: `As DataObject` 形参作为 RTL 首参时的取值形态。C 侧形参类型随
    // 传值方式变化 —— ByVal 是 `void*` (直接给名字), ByRef 是 `void**` (给 `(*name)`)。
    // 以前三处硬写 `(void*)(*name)`, 遇到 `ByVal Data As DataObject`
    // (Form4.c:422 `vb6_oleDD_SetText((void*)(*Data), …)`) 就是 C2100。
    std::string dataObjectArgExpr(const std::string& name) const;

    // ucTreeView: ByRef 实参是一枚 UC 控件实例名时给出可寻址的临时槽表达式;
    // 不是 UC 控件则返回空串 (调用方保持原路径)。控件在生成 C 里只有 vb6_hwnd_<名>。
    std::string ucInstanceByRefArgExpr(const std::string& name) const;

    // ucTreeView: 语句级调用串里若出现 `&<UC控件名>` / `&(<UC控件名>)`, 重写成
    // `&((vb6_cls_X*){ (vb6_cls_X*)vb6_UC_InstanceOf(vb6_hwnd_<名>) })`。
    // 控件在生成 C 里没有同名变量, 取址必是 C2065 (Form2.c:240 `cTE.Init TVP, …`)。
    void fixUCInstanceAddrInExpr(std::string& expr) const;

    // ---- 标识符命名 ----

    // VB6标识符 → 安全C标识符 (处理关键字冲突、特殊字符)
    std::string cIdent(const std::string& vb6Name) const;

    // P8.4: 根据表达式类型推断Variant构造函数
    // 例如: 整数字面量→vb6_VariantLong, 浮点→vb6_VariantDouble, BSTR→vb6_VariantString
    std::string wrapVariantValue(ASTNode* valueNode, const std::string& cExpr) const;

    // 账 #305 §B164 (第五十五刀): 「把一枚值收进 Variant 槽」这一问的唯一出口。两半句
    // 是一个决定: ① 放掉槽里原来那份(不放就没人回收)，② 槽对新值必须自己持有(照抄借来的
    // 指针 = 别人一释放这槽就悬垂)。rhsOwnsValue 答第②问:
    //   true  右值是这一句刚 mint 的带权值(vb6_VariantFromStackVARIANT / vb6_VariantLong
    //         那一路) —— 所有权随结构体拷贝移交，Clear + 直赋即可，不必再拷一遍；
    //   false 右值是借来的(vb6_VariantFromValue(VB6_SA_AT(...)) 交的是**数组自己**那只
    //         BSTR) —— 走 vb6_VariantAssign(Clear + 深拷贝)。
    // 少一半会怎样，本轮两台实测都在案: 只有②没有① = 每遍历一个元素漏 81/71 字节；
    // 只有①没有② = 把数组还活着的串 free 掉(实测 arr-sum 820 变 813/815)。
    // viaTemp: 右值里出现目标自己(`v = CDate(v)`) —— 先清目标会把右值要读的自己清成 0，
    // 故先把右值收进栈上临时量再走同一对清+搬。发码形状与第五十四刀那台逐字节相同。
    void emitVariantSlotStore(const std::string& target, const std::string& expr,
                              bool rhsOwnsValue, bool viaTemp = false);

    // 账 #305 §B169 (第六十刀): 收进 **BSTR 槽** 与收进 **Variant 槽** 这两问各收成一枚出口,
    // 直接赋值那一站与 With 块那一站 (cgen_assign_prop_write.inc) 都问它们 —— 右值折算/所有权/
    // 发码形状不许有第二份。fixedLen 非空 = 定长串目标 (账 #118 那一档收口);
    // udtFieldSlot = 目标是 UDT 的 Variant 字段 (与数组元素同属长期槽, 走接管语义)。
    void emitBstrSlotStore(const std::string& target, Expr* rhs, std::string value,
                           const std::string& fixedLen, bool udtFixedField = false);
    void emitVariantSlotAssign(const std::string& target, Expr* rhs,
                               const std::string& value, bool udtFieldSlot);

    // §11.285 (第三百零三刀，续): 裸对象变量 / `Nothing` 字面量进 Variant 槽的**唯一出口** ——
    // 直接赋值那一站与 With 块的类字段槽（cgen_assign_prop_write.inc:923）共用它。
    // 答 true = 已发码（vb6_ObjectBareVariant）；false = 不是这一形，调用方走原路。
    bool emitObjectBareVariant285(const std::string& target, const Expr* rhs,
                                  const std::string& value);

    // 账 #305 §B164 形⑤ 站③ (第一百八十四刀): 「这一发赋值的目标是不是一枚 Variant 槽」——
    // AssignmentStmt 与 LetStmt 两站共用这一位主人 (原先只在 AssignmentStmt 里内联了一份)。
    // 判据依序 = 裸名/本模块类成员表 / 目标标识符名 / `VB6_SA_*(vb6_VARIANT, …)` 下标宏 /
    // UDT 的 Variant 字段 / `<对象>.<类的公共 Variant 字段>`; 命中 `udtField` 时交回 true
    // (调用方据此选深拷贝槽位语义)。false = 不是槽, 调用方维持自己原来的路。
    bool variantSlotTargetOf(const Expr* target, const std::string& targetText, bool& udtField);

    // 账 #305 §B166 (第五十六刀): 「这一次调用现造的 ParamArray 数组, 出口该销毁」收成这一枚 ——
    // Sub/Function/Property 三个过程出口各调一次, 站点不许再各自抄那三行。
    void emitParamArrayReclaim(const std::vector<std::unique_ptr<ParameterDecl>>& params);

    // 账 #305 §B167 (第五十七刀): 「这枚要收进 Variant 槽的右值自己持有它交出的那份值吗」——
    // emitVariantSlotStore 的 rhsOwnsValue 那一问的答案只住在这里, 站点不许再各自抄。两形都答:
    //   形④(第五十五刀) 右值本身是一枚活着的 Variant 槽 —— vb6_VariantFromValue 对槽是 identity
    //         浅拷贝, 两枚槽共用同一只 BSTR / 同一个 x86 DECIMAL 缓冲;
    //   形⑪(本刀) 右值是一处**借来的串存储** —— vb6_VariantString 只盖 vtBSTR 的章、既不拷也不
    //         AddRef, 于是槽与源头共用同一只 BSTR(源头一次重赋值 = 槽里悬空读, 槽一次 Clear =
    //         把源头还活着的那只块 free 掉)。
    // 两种都答 false, 都由 emitVariantSlotStore 走 vb6_VariantAssign(Clear + 深拷贝)收尾。
    bool variantRhsOwnsValue(Expr* rhs, const std::string& rawC) const;
    // 上面那一问的第二形, 单独露出来是给哨兵与后来的站点(§B164 形⑥ 那一站)当口径用的。
    bool exprBorrowsBstrStorage(Expr* rhs, const std::string& rawC) const;

    // 账 #464 §B164 回收刀: 在**发码的实参表**上提名「整枚实参 = 一个 mint 调用」的那一格,
    // 把它提成一个**具名临时量**, 语句末按**档**收回。
    //
    // 提名的口径全部来自 src/common/owned_temp_keeps.hpp（那张表由
    // scripts/check_owned_temp_keeps.ps1 从 RTL **推导** ⇒ 哨兵双向对账 ⇒ 漂不了）:
    //   ① 档号 = **mint 出口的返回档**（BSTR / VARIANT），**不是**消费者的 VB 形参档
    //      （#461 拿形参档当 C 档 ⇒ 一枚 double 被声明成 BSTR ⇒ cl C2440）
    //   ② 消费者那一格：不带走指针（keeps=0）· 不在 closed 族 · **不在消费轴**上
    //      （消费者自己放掉这一格 ⇒ 再放就是双放 ⇒ 堆损坏）
    //   ③ mint 出口在 [own] 节（新造且归我们所有）—— 借来/别名/「返回值是形参」一律不提名
    // 另外三道「宁可不收」的闸（发码这一侧独有的）：
    //   ④ **只提名单实参的调用** —— 多实参时把一枚实参提成临时量会**改动求值次序**
    //      （那一枚提前到调用之前求值，而基线里实参的求值次序本来就是编译器定的）
    //   ⑤ **拼接站的左操作数里的一切不提名** —— 拼接站那条判据读的是**左操作数的发码文本**
    //      （"左文本里含 vb6_BSTR_Concat 子串" ⇒ 发 ConcatFree，而 ConcatFree 放掉左操作数）
    //      ⇒ 提了名那条子串判据会**翻面** ⇒ 行为变了（台账 #463 记的那条暗道）
    //   ⑥ 文件作用域（!currentProc_）不收 —— 那里没有「语句末」可以收回
    //
    // 返回 true = argList 被改写过（有临时量提了出来）。
    bool hoistOwnedTempArgs(std::string& argList, const std::string& callee);

    // 同一把刀的**单格**那一版：只提名**指定的那一格**（拼接站的右操作数用 ——
    // 左操作数那条「含 vb6_BSTR_Concat 子串」的判据不许动，右操作数可以）。
    // 拼接站那一格是安全的：左操作数**在右操作数之前就已经求完值**了（发码时先发左后发右），
    // ⇒ 把右操作数提成临时量**不动求值次序**。
    bool hoistOwnedTempSlot(std::string& arg, const std::string& consumer, int slot,
                            const std::string& siblingText = "");

    // 账 #468 §B164 拼接站那一族：这一枚文本**整枚**是不是一个「owned 且档是 BSTR」的 mint？
    //   拼接站的左操作数若是 ⇒ 拼接站**自己**放掉它（发 ConcatFree）⇒ 那一枚不漏。
    bool exprIsOwnedBstrMint(const std::string& text);

    // Fix 198: 装箱点上的布尔口径修正. `As Boolean` 在 C 层就是 int16_t (与 Integer
    // 同型), 布尔字面量又是裸 (-1) (int) → 交给 _Generic vb6_VariantFromValue 会分别
    // 选到 short:/int: 分支, 装箱成 VT_I2 / VT_I4: 实测 VarType(b)=2、
    // TypeName(True)="Long"、经 Variant 的 CStr/Format 打成 -1/0.
    // 本助手只在 inferExprType 判为 Boolean 时把包装换成 vb6_VariantBool, 其余表达式
    // 逐字节回退到 vb6_VariantFromValue(原样) —— 非布尔路径的生成码不变.
    // expr 允许为 nullptr (该位置没有 AST 实参, 如命名实参) → 按原样装箱.
    std::string boxToVariant(Expr* expr, const std::string& cExpr) const;
    // 账 §11.181 (第一百九十八刀): Date 数组的**元素**装进 Variant —— 元素在 C 侧是 double,
    // _Generic 只能答 VT_R8; 这一问按声明档把标签补成 VT_DATE。认不出就交空串。
    std::string dateElemVariantBox(const Expr* expr, const std::string& cExpr) const;
    // C30-10 第三十二刀: 「这枚节点在 VB6 里是 Integer 档 (VarType 2)」——与装箱权威
    // boxToVariant 同一份判据 (字面量 / `As Integer` 变量两形)。两位调用者:
    // wrapVariantValue 的 `case Long` (它不能把这档抢去装 VT_I4) 与 boxToVariant 自己。
    bool isNarrowIntExpr(const Expr* e) const;
    // C30-10 第三十五刀: 「这枚**内置函数**在 VB6 里返回 Integer、而 C 侧一个 int32_t」那条问。
    // 数据在 cgen_builtin_return_type_table.inc 的 builtinReturnsVbInteger（只喂装箱站）。
    bool builtinReturnsVbIntegerName(const std::string& name) const;
    // VB6标识符 → C全局函数名
    // 本模块: vb6_<ProcName>
    // 跨模块(外部): vb6_<ModuleName>_<ProcName>
    // b970: 类模块里名字形如 `<Implements接口末段>_<成员>` 的过程（Implements 实现）——
    // COM 包装器适配器要跨 TU 调用它们，定义/声明不能是 static。
    bool isImplementsProcName(const std::string& procName) const;
    std::string cProcName(const std::string& procName, AccessLevel access,
                          const std::string& sourceModule = "") const;

    // 账 §56.52: 登记「本模块引用到的外部模块」(小写)。空串 = 本模块自有符号, 不登记。
    // 见 cgen_state.inc 里 usedExternalModules_ 那段注释 —— 它是 include 瘦身的唯一权威。
    void noteExternalModule(const std::string& sourceModule) const;

    // 账 §56.52: 裁掉本模块**没用到**的跨模块 include (固定行为, 无开关)。
    // 在发码器这一侧做, 不在 driver: 裁掉一行 include 要补一行
    // `vb6_mod_<X>_init` 前向声明, 那个函数名的拼法 (cIdent) 是发码器的口径 ——
    // 放 driver 就得把命名口径抄第二份 (两处权威 ⇒ 迟早对不上)。
    void trimCrossModuleIncludes();

    // Fix 269: 类属性 C 函数名的**成员段** (即 `vb6_<Cls>_` 之后那一段)。
    // 属性前缀 (prop_get_/prop_let_/prop_set_) 是函数名的一部分, 所以关键字/特殊
    // 字符判定必须对 **prefix + member 整串** 做 —— 与定义侧
    // makePropertySignature 的 `cProcName(prefix + node.name, …)` (内部就是
    // `cIdent(prefix + node.name)`) 逐字对齐。
    // 反例: 成员名 `Default`。定义侧拿整串 "prop_get_Default" 判 ⇒ 不是 C 关键字
    // ⇒ 发 `vb6_ComboBoxW_prop_get_Default`; 调用侧若对成员名单独 cIdent ⇒
    // "default" 命中关键字表 ⇒ 发 `..._prop_get_vb6_Default` ⇒ 调用/定义错位,
    // 链接期 LNK2019 (实测 ComCtlsDemo 11 个 .ctl 的 Default 属性全中, 22 条)。
    std::string propFnSegment(const std::string& prefix,
                              const std::string& member) const;

    // ---- 表达式求值 ----

    // 生成C表达式字符串, 存入lastExpr_
    void emitExpr(Expr& expr);

    // 账 #258 (§B87): Set 语句的右值 = **对象引用上下文**（VB6 在这里交出对象本身，
    // 默认属性只在值上下文展开）。这一问的唯一出口 —— 五个 Set 右值发码点都转调它，
    // 不许再在别处抄第二份（P16 那种"发好之后在文本里截 vb6_hwnd_"的事后手术已撤）。
    void emitSetObjectRhs(const ExprPtr& value, bool foldPictureCtrlDefault = false);

    // 账 #258 (§B87): 「把这枚控件名当**对象**交出去」发什么 C —— 与折叠那支的接收者同一份权威。
    // 改前 suppressDefaultProp_ 那一支手拼 "vb6_hwnd_" + 名，对 WithEvents 控件变量
    // (C 侧是 static HWND cmdW)、ListView 槽变量、ImageList (vb6_com_<名>) 与 Menu 四档都拼错。
    std::string ctrlObjectRefExpr(const std::string& lower, const std::string& cNameFallback) const;

    // ---- 语句生成 ----

    // 生成语句列表
    void emitStmtList(StmtList& stmts, bool emitResumePoints = false);

    // ---- 声明生成 ----

    // 生成模块级声明
    void emitModuleDecl(Decl& decl);

    // 生成函数签名 (不含函数体)
    std::string makeProcSignature(SubDecl& node);
    // 账 #222: 事件处理器的 ABI 与"这枚处理器的首形参是不是元素号"两处判断的唯一实现。
    void applyEventHandlerAbi(SubDecl& node);
    // 账 #305 256: evtByAddr = 事件声明里每一位形参要不要保住 ByRef（emitEventSink/thunk/
    // 处理器三处同问 src/common/event_param_abi.hpp 那一位主人）
    bool prepareEventHandlerProc(Module& mod, const std::string& loweredName,
                                 const std::vector<char>& evtByAddr);
    // 链接期收口 C: 事件处理器在**本模块**里的声明拼写 —— thunk / 包装器的调用目标只能用它
    // (VB6 名字不区分大小写, 定义按声明拼写发)。找不到返回空串。
    std::string handlerDeclaredName(Module& mod, const std::string& handlerName) const;
    // 账 b722 (第二十一刀): 「一枚工程内 UC 的 Public Event 声明」只许一处解析。
    // 这份解析原先长在 cgen_form_prelude.inc 的**窗体车道**里 (账 #222 缺 Variant/Integer 档、
    // #259 数组形参的右括号、#305-256 按地址位, 三条教训都刻在那段注释上)。`.ctl` 容器车道
    // 要的是同一份答案 —— 抄第二遍正是这张表历次漏档的来历, 故收成一条。
    // 形参 C 类型问 mapTypeRef、按不按地址问 eventParamByAddress, 与 emitEventSink 的 typedef、
    // thunk、容器侧处理器原型三处同源。
    struct UcEventSpec {
        std::string name;                  // 事件名 (原始拼写)
        std::string lowName;               // 小写
        std::vector<std::string> ptypes;   // 每一位形参的 C 类型
        std::vector<char> pbyaddr;         // 每一位形参按不按地址递
    };
    std::vector<UcEventSpec> parseUcPublicEvents(const FrmFile* ucSpec);
    // 事件 thunk 的唯一发射口: 形参表与实参串都在这里拼 (账 #305 256 的星号由主人挂)。
    //   callee   = 目标处理器的全名 (拼写问 handlerDeclaredName)
    //   leadArg  = 调用目标的首实参: 窗体车道空串 (窗体是单例, 处理器无 me);
    //              .ctl 容器车道交**父实例** `(vb6_cls_<父>*)handler`
    //   withIndex/index = 控件数组元素号那一枚形参 (账 #222)
    void emitUcEventThunk(const std::string& thunkName, const UcEventSpec& ev,
                          const std::string& callee, const std::string& leadArg,
                          bool withIndex, int index);
    std::string makeProcSignature(FunctionDecl& node);

    // ai/vb-asm-extension-spec: 过程体 = 单个 Asm 块时降级为独立 MASM 过程 (v1: x64/ml64)。
    // 返回 true = 已接管该过程 (调用方应立即 return, 不再走常规 C 体发射)。
    //   x64: 只发 extern 原型 + 收集元数据到 asmProcs_ (driver 生成 MASM → ml64 → 链接);
    //   x86: 直接发 C 函数体, 内含 MSVC `__asm { }` 内联块;
    //   混排/类方法/Optional/ParamArray/(x64)>4参/浮点参 → 3037; 参数或返回类型越界 → 3037。
    //   isNaked = 过程上的 `<Naked>` (spec §7): 不生成保存/对齐/ret。
    bool tryEmitAsmProc(const std::string& procName, AccessLevel access,
                        std::vector<std::unique_ptr<ParameterDecl>>& params,
                        ASTNode* returnType, const StmtList& body, SourceLocation loc,
                        bool isNaked);

    // 混排 (项2/项3): 在语句流里就地降级一条 AsmStmt。由 emitStmtList 的
    // AsmStmt 分支调用。
    //   x86: 发 MSVC `__asm { }` 内联块 —— [X] → C 变量名 (MSVC 按名解析), 天然
    //        指向 VB 局部变量/参数; 非 Naked 时自动 push/pop 踩到的 callee-saved。
    //   x64: 没有内联汇编, 片段降级为**独立** MASM 过程, 被引用的 VB 变量以**地址**
    //        作参数传入 ([X] → [rcx] 等); 调用点发 `vb6_asm_<proc>_<n>(&X, ...)`。
    //   细节与限制见 ai/vb-asm-extension-spec §12.5。
    void emitAsmStmtMixed(AsmStmt& node);

    // 混排辅助: 扫描汇编块里出现的 [名字] 引用, 分类成
    //   regs  —— 寄存器名 (原样保留)
    //   vbVars —— 解析到可见 VB 变量/参数的名字 (原名 + 是否 ByRef 参数)
    //   function —— 是否出现 [Function]
    // 解析不到 (既非寄存器也非可见变量) 的名字收进 unknown。
    struct AsmRefScan {
        std::vector<std::string> vbVars;        // 出现顺序, 去重
        std::vector<std::string> byRefVars;     // vbVars 里属于 ByRef 参数的
        std::vector<std::string> unknown;       // 无法解析的名字
        bool function = false;
    };
    AsmRefScan scanAsmRefs(const AsmStmt& node);

    // --- Delegate (tB 扩展): 桩类型名/桩名/声明趟发射/收尾定义/直调 ---
    std::string delegateTyName(const std::string& delName);
    std::string delegateThunkName(const std::string& delName, const std::string& procName);
    // 重载 C 名后缀 (O2): 变体符号/AST 键后缀 → "_ov<fp消毒>", 非变体 = 空串
    std::string ovlCSuffix(const Symbol* sym) const;
    std::string ovlCSuffixFromKey(const std::string& suffixKey) const;
    void emitDelegateDecls(Module& module);
    void emitDelegateThunks();
    // --- AddressOf 回调桩 (账 #184) ---
    // VB6 的 AddressOf 交出去的是 __stdcall 调用桩, 不是本体地址。x86 下本体是
    // __cdecl ⇒ 直接把本体给 OS/COM = 每次回调少弹 N*4 字节 (VBFlexGrid 起窗即
    // 0xC0000374 的根因)。被标记的过程 (Symbol::addressOfCallback) 在**定义模块**
    // 里另发一枚 __stdcall 桩, AddressOf 站点取桩地址; 本体约定一字不动 ⇒
    // 现有直接调用与 RTL 的 cdecl 登记面完全不受影响。x64 忽略该约定。
    std::string addressOfThunkName(const std::string& procCName);
    std::string addressOfTargetCName(const Symbol* sym, const std::string& procCName);
    void emitAddressOfThunkDecls(Module& module);   // decl pass: 桩原型
    void emitAddressOfThunkDefs();                  // epilogue: 桩定义
    // b923: VB6 成员地址惯用法 (`pvAddressOfX.Member(args...)`) 的 VB6 ABI 适配桩。
    // decl pass 扫描当前类模块里的调用点，为每个被取址的类方法发一枚
    // `__stdcall(this, args..., hidden retptr)` 转发桩（类方法本体仍是 cdecl）。
    void emitMethodAddrThunkDecls(Module& module);
    std::string methodAddrThunkName(const std::string& className, const std::string& memberLower);
    void emitDelegateCall(IndexOrCallExpr& node);
    // 委托桩目标过程声明查找 (O2: procFp 非空时按重载变体指纹精确匹配)
    Decl* findDelegateTargetDecl(Module& module, const std::string& name,
                                 const std::string& procFp);

    // 生成参数列表
    // staticEntry: ai/024 T02 —— true 表示这条声明要直连**静态归档**里的真实导出
    // 符号 (不是 Win32 DLL 导入库)。此时 `ByVal <x> As String` 声明为 `char*`,
    // 与调用点实际发出的 ANSI `char*` 口径对齐 (见 makeParamCType 的注释)。
    std::string makeParamList(std::vector<std::unique_ptr<ParameterDecl>>& params,
                              bool isDeclare = false, bool staticEntry = false);

    // Fix 084k: 生成单个参数的C类型+名字 ("int32_t x" / "vb6_cls_cWinsock** o"),
    // 与makeParamList逐参数逻辑完全一致, 供事件包装器等复用
    std::string makeParamCType(ParameterDecl* p, bool isDeclare = false, bool staticEntry = false);

    // 生成Property签名 (不含函数体)
    std::string makePropertySignature(PropertyDecl& node);

    // Fix <vbeclipse>: 接口类成员的**默认实现** (VB6 `Public x As New <Interface>`
    // 实例化接口本身 → 接口成员声明即默认实现, 非抽象). 有返回值的发 `return 零值;`,
    // 其余发空操作体. 实现见 cgen_decl_prop.cpp.
    void emitIfaceMemberStub(const SubDecl& node, const std::string& sig, bool returnsValue);
    void emitIfaceMemberStub(const FunctionDecl& node, const std::string& sig, bool returnsValue);
    void emitIfaceMemberStub(const PropertyDecl& node, const std::string& sig, bool returnsValue);
    void emitIfaceStubBody(const std::string& sig, const std::string& retType,
                           const std::string& slotKey, Decl* d);

    // 生成类工厂函数 (New/Destroy)
    void emitClassFactory(Module& module);
    // Fix 099: 生成 Public 字段的 COM 读写访问器 (ActiveX DLL 专用, 见 cgen_com.cpp)
    void emitClassFieldAccessors(Module& module);
    void emitInterfaceVtable(Module& module);
    // tB Interface 契约发码 (ai/022 D2/D3, 批次 B04, 见 cgen_iface_vtbl.cpp)
    // ---- Inherits 发码 (tB, ai/022 B07b; 实现在 cgen_inherit.cpp) ----
    const ClassChainView* classChainOf(const Module& module) const;  // 空 = 本模块无继承链
    std::vector<VariableDecl*> structFieldDecls(Module& module);      // 继承字段 (根→叶) + 自有字段
    std::string inheritedRetType(Decl& d);
    std::string inheritedStubSig(Decl& d);
    void emitInheritedProcDecls(Module& module);   // .h: 桩声明
    void emitInheritedProcDefs(Module& module);    // .c: 桩定义

    // ---- 类虚表发码 (tB, ai/022 B08d; 实现在 cgen_inherit.cpp) ----
    // 表类型/字段/实例三处同源: 槽的 C 字段名与签名都取自 stage 3.4b 的 virtSlots。
    const ClassChainView* classViewOf(const Module& module) const;   // 按模块身份取视图 (含链根)
    const ClassChainView* classViewByName(const std::string& cls) const;  // 按类名取 (调用点用)
    void emitClassVirtField(Module& module);       // .h: const void* __cvtbl 字段
    void emitClassVirtType(Module& module);       // .h: vb6_cvtbl_<X> 类型 + extern 表实例声明
    void emitClassVirtNewInit(Module& module);    // .c: _New() 里装载本类的表
    void emitClassVirtImpl(Module& module);       // .c 末尾: 表实例定义
    std::string cvtblImplName(const ClassChainView& v,
                              const ClassChainView::VirtSlot& s) const;  // 表项目标函数 C 名
    std::string virtDispatchCallee(const std::string& cls, const std::string& member,
                                   const std::string& objExpr, bool mustDispatch,
                                   const SourceLocation& loc);  // 空 = 本类不派发这个成员

    // ---- MyBase 显式基调用 + 构造链 (tB, ai/022 B09; 实现在 cgen_inherit.cpp) ----
    // 去虚化: `MyBase.M` 直调基类会跑的那一份实现, 不查 __cvtbl。
    bool tryEmitMyBaseMember(MemberAccessExpr& node);  // true = 已接管 (含判死)
    bool tryEmitMyBaseAssign(MemberAccessExpr& ma, const std::string& rhsC,
                             bool forSet = false);  // MyBase.X = v / Set MyBase.X = obj
    const ClassChainView* myBaseClassOf(MemberAccessExpr& node);  // 空 = 已判死 VB3028
    std::string chainInitCName(const std::string& clsName) const;  // vb6_<X>_chain_init
    bool classIsBaseOfSomething(const std::string& clsLower) const;
    void emitChainInitDecl(Module& module);   // .h: 桥接声明 (仅"有 Class_Initialize 且被继承")
    void emitChainInitDef(Module& module);    // .c 末尾: 桥接定义
    void emitClassInitChain(Module& module);  // .c: 派生类 _New() 里根→叶跑祖先初始化

    void emitIfaceContractTypedefs();                 // .h: 工程级 vb6_ivtbl_/vb6_ivref_ 类型

    // ---- 账 #305 第50刀 (blade-450, typelib-sink 桥 B): typelib 纯 vtable 接口的服务端薄 vtable ----
    //   复用 tB 那套标准 COM 薄面对 (vb6_ivtbl_/vb6_ivref_/vb6_iv_iid_), 但数据源是
    //   typelibSinks_ (driver 从 ComInterfaceInfo 建), 且 IID 一律取真 IID、不派生。
    //   只喂发码, 与语义层 ifaces_/checkNewStyleInterface 分道 (见 interfaces_registry.hpp 注释)。
    void emitTypelibSinkContractTypedefs();           // .h: 工程级 typelib sink 接口的 vb6_ivtbl_/vb6_iv_iid_
    void emitTypelibSinkImplTables(Module& module);   // .c: 实现类侧 __iv_/vtable/QI/Invoke 桩
    // 本类 (module) 按 Implements 书写序, 命中的 typelib 纯 vtable sink 接口 (typelibSinks_ ∩ implements)
    std::vector<const TypelibSinkIface*> tvImplementedSinks(Module& module);
    // 方案2 路1 (blade-450 B2b): 形参/类型名是否为 typelibSinks_ 里的 sink 接口, 是则返回规范名。
    std::string tvSinkNameOfType(const std::string& typeRefName) const;
    // typelib sink 成员形参/返回的原生 C 型 (raw COM: VARIANT 形参按指针, 接口/对象按 void*)
    std::string tvParamCType(const TypelibSinkParam& p) const;
    std::string tvRetCType(const TypelibSinkMember& m) const;
    // ---- legacy VB6 接口 (.cls 宿主、没进 tB 登记表) 的槽表 (账 #305 新账 #464) ----
    // 形状读 driver 预扫描那张只读表, 发码层只渲染不采集 ⇒「一枚接口一份表」是结构上的
    // 保证, 不是发射顺序上的运气。表类型住接口自己那一趟 (每份模块头 + #ifndef 守卫),
    // 实现类只发**自己的实例**与**带自己名字的 wrap**。
    struct LegacyIfaceSlot {
        std::string field;     // 结构体字段名 = cIdent(裸成员名), 唯一的读者按接收者写的名字取它
        std::string slotKey;   // 带档的槽键 (D2: 属性 = get_/put_/putref_ + 裸名; 账 #489 之后 legacy 也用这把)
        std::string retType;   // C 返回类型; "void" = Sub 或 Property Let/Set
        std::string params;    // 不含 me 的形参声明, 带前置 ", "; 无参 = 空串
    };
    std::vector<LegacyIfaceSlot> legacyIfaceSlots(const std::string& ifaceName);
    void emitLegacyIfaceContractTypedefs();           // .h: 每枚 legacy 接口一份 vb6_vtbl_/vb6_iface_
    std::string legacyIfaceWrapFn(const std::string& ifaceName,
                                  const std::string& implName) const;  // wrap 名唯一出口
    // 账 #305 新账 #471 (第一百七十四刀): 「按运行期类名选中那一枚 wrap」这一发 —— 名字唯一出口
    // 与铸那一发 (声明跟着表类型走, 定义铸在接口自己那份 .c)。站点只问这一处: For Each 那一站。
    std::string legacyIfaceViewFromFn(const std::string& ifaceName) const;
    void emitLegacyIfaceViewFrom(Module& module);     // .h 声明 + .c 定义, 都在接口自己那份 TU
    // 账 #305 (R4 收口): 上面那一位的**新式**兄弟 —— 同一站 (For Each 循环变量是视图),
    // 只是视图是薄指针 `vb6_ivref_<I>*`。名字唯一出口 + 铸那一发 (同样在接口自己那份 TU)。
    std::string ivrefIfaceViewFromFn(const std::string& ifaceName) const;
    void emitIvrefIfaceViewFrom(Module& module);
    void emitIfaceClassFields(Module& module);        // .h: 类结构体里的 __iv_<I> 字段
    void emitIfaceImplTables(Module& module);         // .c: 适配器 + 类侧槽表实例
    void emitIfaceNewInit(Module& module);            // .c: _New() 里回填 vt
    void trackIvrefLocalForRelease(const std::string& cName);  // B05: 登记局部接口变量
    // 账 #305 §B218 (甲) 腿④: 工程类那一档的登记入口 + 两档共用的那条夹
    void trackClassSlotForRelease(const std::string& cName, const std::string& clsName);
    // 账 #305 §11.109 (第一百二十七刀): 腿④ 的第四档 —— 局部 `As Object` (C 侧 void*)。
    // 出口那一发是 vb6_ReleaseObject((void**)&x): 包装器/真 IDispatch 退一轮, 裸工程实例
    // 与 HWND 由 Fix 191 那道判据拦下 (只清槽)。循环变量 (For Each) 与地址交出去过的那
    // 两格由 dropLateObjSlotRelease 撤登 (无对价的退)。
    void trackLateObjSlotForRelease(const std::string& cName);
    void dropLateObjSlotRelease(const std::string& expr);
    // 账 #305 §B218 (甲) 腿④ 第二道夹: 这一格的地址交给了外部 Declare ⇒ 出口不放手 (只撤类档)。
    void dropClassSlotRelease(const std::string& expr);
    // 第一百五十二刀: arrayName 非空 = 第三档「数组载体」(clsName 那一格空着不用)。
    void trackSlotForRelease(const std::string& expr, bool isView,
                             const std::string& clsName,
                             const std::string& arrayName = std::string(),
                             bool freeCarrier = false);
    // 账 #305 §B218 (甲) 腿④: 局部数组出作用域那一格的唯一登记口 (第一百五十二刀立,
    // 第一百五十六刀放宽) —— 每一档局部数组都登记; 元素认不出类就不交回元素, 载体照样收尾,
    // 收尾那一发只在过程入口预扫说「这枚载体在本过程里没被整体用掉」时才发。
    void trackArrayCarrierForRelease(const std::string& cName,
                                     const std::string& arrayName);
    // 隐式 ReDim 数组声明唯一的登记口 (Func/Proc/Prop 三处共用, 防止只填一张表或漏登记收尾)。
    void emitImplicitReDimArrayDecl(const std::string& n, const std::string& nLower,
                                    Vb6Type elemType);
    // 账 #305 §B218 (甲) 第一百六十刀: 「这枚局部声明要不要 C 的 static 存储」的唯一一问。
    //   标量那一路 (storageClass) 与数组那三支都问它, 站点不许自己再拼 `var.isStatic || inStaticProc_`
    //   —— 那正是数组三支从前掉这一档的成因 (判据只长在出口那道闸上, 存储级没人问)。
    bool wantsStaticLocalStorage(const VariableDecl& var) const;
    // 账 #305 §B218 (甲) 第一百六十刀: 数组载体声明那一发的唯一形状。非静态照旧就地建;
    //   静态那一档发 `static T* x = NULL;` + 一发「指针本身」当首轮守卫 (C 不许静态局部用非常量
    //   初始化器, 同 Fix 084aa 那条老规矩)。initCode 本来就是 NULL (动态数组那一支) ⇒ 只加前缀、
    //   不发守卫 —— VB6「没 ReDim 过就读 = 错误 9」那条语义由 NULL 这一格自己保住。
    //   第一百六十四刀加第三档 (declaredInPrelude): 嵌在块里那几档定长/多维载体的**声明**由提升
    //   那一趟发到序言, 原位这一发只剩那一发创建 —— 块可能一次都不进、也可能进多次, 守卫同 Static。
    void emitArrayCarrierDecl(const std::string& cType, const std::string& cName,
                              const std::string& initCode, bool staticStorage,
                              bool declaredInPrelude);
    // 账 #305 §B218 (甲) 第一百六十四刀: 「拿指针本身当首建守卫」那一块的形状 —— Static 那一档与
    //   序言那一档共用 (两处不同成因、同一个下限: 那一发创建每调用只许落地一次)。
    void emitArrayCarrierGuardedCreate(const std::string& cName, const std::string& initCode,
                                       const std::string& why);
    // 「这枚载体在 C 里是哪一档描述符指针」的唯一一问 —— 序言那一发与原位那三支同一个答案
    //   (答错 = 拿 1D 的指针去接 ND 的创建, cl C2440)。
    std::string arrayCarrierCType(const VariableDecl& var);
    // 序言那一发的形状: 只有指针、没有创建。
    void emitArrayCarrierPreludeDecl(const VariableDecl& var);
    // 「提升开着没有」那一问 (C3_NO_HOIST ⇒ 关): 提升那一趟与闸① 那一问共用一位主人。
    bool hoistingLocalDeclsEnabled();
    // 账 #305 §B218 (甲) 第一百五十六刀: 过程入口跑一趟, 把「载体被整体用掉」的数组名收进
    // escapedLocalArrays_ (与 clear 那张表同一位置调用)。
    void scanLocalArrayEscapes(const StmtList& body);
    void emitIvrefScopeRelease();                     // B05: 过程出口发 Release
    std::string ivrefCType(const std::string& typeName);   // 空串 = 不是新式接口
    // 账 #305 第二百零四刀: 「一枚**工程类实例**怎么交进视图槽」那一发形状的唯一主人
    // (`&(实例)->__iv_<I>`)。今天问同一件事的三站 = Set 覆写那一站 (cgen_setlet_set_rhs.inc)、
    // Set 按名那一站 (cgen_setlet_set_prop.inc)、ByRef 视图形参的实参站 (deliverToClassSlot)，
    // 三站都调它 = 同一个答案；谁再自己拼一遍 `->__iv_`，就是同一形状的第二位作者
    // (哨兵 check_iface_view_authority 钉这一发的作者数)。
    std::string ivrefInstanceViewExpr(const std::string& ifaceName,
                                      const std::string& instExpr, bool nullable) const;
    const IfaceView* ivLookupIface(const std::string& written);
    // 账 #305 §B221/#449 (§B222): 「这一枚表达式的值**已经是接口视图薄指针**
    // (vb6_ivref_<I>*)了吗」 —— 这一问只许住在这里。答「是」时给接口名，答「不是」
    // 给空串。四个消费站点 (Set 目标侧 / Set 返回槽 / 成员访问接收者 / 实参) 都只问它，
    // 别各写一遍「名字是不是接口」，那正是 #448 数出来的多主人病灶。
    std::string ifaceViewOfExpr(const ASTNode& expr);
    // 账 #305 §B218 第一百六十五刀: 「这一格**槽**装的是不是 legacy 那一档接口视图」——
    // knownIfaceVars_ 那张名册的唯一问句。与上面那一问的分工 = 上面问**新式薄指针**
    // (vb6_ivref_<I>*) 与「返回接口的调用」，本问只认名册里那一档值结构体 (vb6_iface_<I>)。
    // 工程类那一位主人 (emitClassSlotRefSet) 接手它就铸一枚从没造过的 `vb6_cls_<接口名>`。
    bool slotIsLegacyIfaceView(const std::string& nameLower) const;
    // 账 #305 新账 #471 (第一百七十四刀): 同一次查表的**带名字**那一档 (不是视图 ⇒ 空串)。
    // 上面那句问句是这一句的投影 ⇒ 名册只这一处读。For Each 那一站 (站A) 是唯一要名字的读者。
    std::string slotLegacyIfaceViewName(const std::string& nameLower) const;
    // 账 #305 第二百一十七刀: 「一枚值结构体槽怎么清成空」那一发的唯一主人 (整枚零化，不退旧)。
    // 两位消费者 = 类工厂字段初始化 (注: 不写 note，发的是它今天那一条) 与 Set 置空那一站。
    void emitValueStructSlotClear(const std::string& slotExpr,
                                  const std::string& note = std::string());
    // 账 #305 新账 #407 第一百七十一刀: 视图值进 Variant 装箱站该发的那一句 (唯一出口)。
    // 不是视图 ⇒ 空串。调用者只有两位 = wrapVariantValue 与 boxToVariant，别添第三位。
    std::string legacyViewBoxExpr(const ASTNode* expr, const std::string& cExpr) const;
    // 账 #305 (R4 收口): 同一站的**新式**那一档 —— 视图是薄指针 `vb6_ivref_<I>*` (没有 `.obj`
    // 这一格)。身份仍按指针问 (与 legacy 同一句答案)。不是新式视图 ⇒ 空串。
    std::string ivrefViewBoxExpr(ASTNode* expr, const std::string& cExpr);
    // 账 #305 新账 #471 站D (第一百七十五刀): 「接收者是一枚视图时那一发方法调用怎么拼」的唯一出口
    // (`x.vtbl-><成员>(x.obj, 实参…)`)。两位消费者 = 表达式路 (cgen_expr_call_com_bind.inc 的 P6.4，
    // 换主人不换形状) 与语句路 (cgen_call.cpp 落在 COM 兜底之前)。不是视图 ⇒ 空串，站点按原路走。
    // 站D′（`With <视图>`）已由第一百七十七刀接上：它不需要第二位形状主人 —— 临时量按视图值发 +
    // 把临时量登记进名册，体内成员本来就由下面这两位消费者答。属性读写那一站是站F (#474)，见下面那位读者。
    std::string legacyViewCallExpr(const std::string& objExpr, const std::string& memberName,
                                   const std::vector<std::string>& args) const;
    // 账 #305 新账 #474 站F (第一百七十八刀): 视图接收者的**属性读**那一发。站点把自己本来要发的
    // 那一发 (晚绑定 helper 文本) 交进来，同型且那一席是零实参有返回值的槽 ⇒ 换成 `.vtbl-><槽>(….obj)`
    // (形状仍由上面那位主人答)；任何不合 ⇒ 空串，站点保留自己那一发。
    std::string legacyViewGetterReadExpr(const std::string& objExpr, const std::string& memberName,
                                         const std::string& lateCall);
    // 账 #305 新账 #474 站F (写侧, 前置 = 新账 #489): 视图接收者的**属性写**那一发。站点把自己那一发
    // 的**目标档** (写方向形参的 C 类型) 与值实参一起交进来; 那一席是 `put_<裸名>`/`putref_<裸名>`
    // (按 setKind 选档) 且 retType=void 且形参恰好一枚且类型同型 ⇒ 换成 `.vtbl-><槽>(….obj, 值)`
    // (形状仍由上面那位主人答)。任何不合 ⇒ 空串, 站点保留自己那一发 (多入口参数那形 / 类型不合, 照旧 = 不掩盖)。
    // 第一百八十五刀把 `Set <视图>.<属性> = …` (putref_ 档) 接进同一枚 —— 值实参那一头交 `void*`。
    // prefixArgs = 多入口参数那一形的下标实参 (第一百八十六刀): 槽形参数必须 = 前缀数 + 1,
    // 且末段类型逐字节等于 wantParamCType; 空 vector = 老的单入口形。
    std::string legacyViewSetterCallExpr(const std::string& objExpr, const std::string& memberName,
                                         const std::string& valExpr, const std::string& wantParamCType,
                                         ProcKind setKind,
                                         const std::vector<std::string>& prefixArgs = {});
    // 同一张槽表的**只读查询** (第一百八十六刀): 「这一席写槽的末形参是什么 C 类型」。
    // 站点在发码**之前**用它把「值那一头与槽同型吗」问出来 (同型才换路, 不然原样落回)。
    // 空串 = 没这一席 / 不是 void 返回 / 形参数 ≠ argCount + 1。
    std::string legacyViewSetterLastParamCType(const std::string& objExpr, const std::string& memberName,
                                               ProcKind setKind, size_t argCount);
    // B04 那条 vtable 发射 (`x->vt-><slot>(x, args)`) 的唯一作者：com_bind 与
    // 「接收者是视图值的调用」那一站都调它 (账 #305 §B221 形②)。槽名解析不出来返回空串。
    // 账 #305 第二百一十刀 S1: 视图属性读那一问的文本投影 + 新式臂（定义在 cgen_iface_vtbl.cpp）
    std::string slotIvrefViewName(const std::string& nameLower);
    std::string ivrefViewGetterReadExpr(const std::string& objExpr, const std::string& memberName,
                                         const std::string& lateCall);
    // 账 #305 (R4 收口): 新式视图的**属性写** —— `legacyViewSetterCallExpr` 的新式对应物。
    // 名册问 slotIvrefViewName, 槽档问 ifaceSlotKeyNamed (put_/putref_)，形状交 ivrefVtableCall。
    // 形参恰好 = prefixArgs + 1 且 retType=void 才换路；不合 ⇒ 空串，站点保留自己那一发。
    std::string ivrefViewSetterCallExpr(const std::string& objExpr, const std::string& memberName,
                                        const std::string& valExpr, ProcKind setKind,
                                        const std::vector<std::string>& prefixArgs = {},
                                        Expr* valueNode = nullptr);
    // 账 #305 第63刀 (blade-462b): positional/omittedArgs 供 ivref 直调侧对齐槽形做
    // ByVal-Variant 装箱与 ParamArray 打包; 省略 (默认空) 时装箱走纯文本、PA 落文本分桶。
    std::string ivrefVtableCall(const std::string& ifaceName, const std::string& member,
                                const std::string& recv,
                                const std::vector<std::string>& args,
                                const std::vector<ExprPtr>* positional = nullptr,
                                const std::set<size_t>* omittedArgs = nullptr);
    // 账 #305 第63刀 (blade-462b): ParamArray 打包的唯一主人 (见 cgen_expr_call.cpp 定义)。
    std::string packParamArrayTail(const std::vector<std::string>& args,
                                   const std::vector<ExprPtr>& positional,
                                   const std::set<size_t>& omittedArgs,
                                   int normalCount, int paArgCount);
    // B06a 那条视图→视图的 QueryInterface 发射 (存旧 → QI → 覆盖 → 放手旧)，
    // 由按名那一臂与 §B221 的调用表达式那一臂共用。
    // 账 #305 §B218 第一百三十四刀: 多收一个 rhsTransferred = 「右值那枚临时量自带对价」，
    // 真就当场把接管来的那一枚交回 (只在这一位主人里交, 站点不许自己补一行)。
    // 账 #305 第二百零三刀 (1): B05「存旧 → 覆盖 → AddRef 新 → Release 旧」那一发的唯一主人。
    // 站点原先内联这八行；提出来是为了让字段档也能用同一位主人（本件 = 零行为改动，
    // 判据 = 产物逐字节不动）。skipAddRef = 右值自带移交引用（New 那一形）。
    void emitIvrefRefSet(const std::string& target, const std::string& ifaceName,
                         const std::string& ivPtr, bool skipAddRef);
    void emitIvrefQiSet(const std::string& target, const std::string& ifaceName,
                        const std::string& valueExpr, bool rhsTransferred);
    // 账 #305 §B218 (甲): 工程类形参登记的一处出口 (按名表 + 本过程形参名册)。
    void registerClassFormal(const std::string& pLower, const std::string& clsName);
    // 账 #305 §B218 (甲) 腿②③②': typed 工程类槽的「覆写 / 置空 / 写进出参槽」一位主人
    // (valueExpr 传空串 = 置空; 与上面那位接口主人同形, 几条腿共用一条顺序。
    //  outSlot = true: 目标在计数系统外 (ByRef 出参那一格) ⇒ 只补 claim, 不碰旧值)。
    // 账 #305 §B218 第一百四十刀: slotElemType 非空 = 「目标是一枚**可寻址的数组元素**，
    // 其元素档是这个 C 类型 (类数组 = void*)」⇒ 先把地址落一枚临时量，**下标算术只算一次**
    // (第一百三十九刀两栏读数：今天算一次、本机 VB-family 运行期也答一次)；留空 = 今天那一直写形状。
    void emitClassSlotRefSet(const std::string& target, const std::string& className,
                             const std::string& valueExpr, bool rhsTransferred, bool outSlot,
                             const std::string& slotElemType = std::string());
    // 账 #305 §B218 第三百十四刀: 「这格 C 存储是不是一枚**指针形**对象槽」= 第二百七十一刀那枚
    // 站点内 lambda 的原文提到成员位, 当唯一问句 (两位读者: ByRef 对象出参的取址闸 + 下面那位
    // 泛对象返回槽的主人)。vb6_VARIANT / vb6_ivref_X 两档**值**结构体刻意不算 (原判语照搬)。
    bool ctypeIsObjectSlotPtr(const std::string& t) const;
    // 账 #305 §B218 (甲) 腿②″: 「覆写一枚**泛对象**槽」的一位主人。工程类那一档由上面 腿② 铸
    // `vb6_cls_<X>_AddRef`、视图那一档由 emitIvref* 接手, 剩下 C 档 = void* 这一族从没主人 ⇒
    // 被调方交出去的指针**不带对价**, 而调用方按契约 (见 rhsTransfersProjectRef 那段) 认定它自带
    // 一枚、不再 claim ⇒ 两下都不取 ⇒ 原主 `Set x = Nothing` 一退就散 (= 靶工程 Command2 的 AV)。
    // 只 claim、不退旧值 = 与 腿②' 同一条口径: 这一族今天整个在计数系统外, 退它 = 多退一次。
    void emitLateSlotRefClaim(const std::string& target, const std::string& valueExpr);
    // 账 #305 §B218 (甲) 腿②″ 的第二问: 右值那一格是不是**本过程的局部** (它的引用今天靠裸拷贝
    // 交出去, 站点不许再取; 模块级槽 / me-> 字段那一档计数系统自己会放手 ⇒ 必须 claim)。
    bool localSlotHandsOverRef(const std::string& rhsText, const ASTNode* rhs) const;
    // 账 #305 §B218 (甲) 刀3: 「这一发右值是不是**已经带着一枚移交过来的引用**」—— 上面那位
    // 主人手上「不 claim」那条臂的全部成因共用这一条问句（**三形**：裸名调用 / 成员调用 /
    // 无括号的属性读；`New <类>` 那一发仍由调用点自己答）。问句只此一位，别在别处再答一遍。
    // 账 #305 §B218 第一百三十四刀: 多收一个 forViewSlot = 「本站的槽装的是接口视图还是工程类」——
    // 同一条契约问句, 两站各自报自己要的那一档返回类型 (视图那一站 = 视图腿② 交回接管值)。
    bool rhsTransfersProjectRef(const ASTNode& expr, bool forViewSlot);
    // 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): 实参那一站的两枚出口 —— 问句把上面那条
    // 契约问句与 `New` 那一形成因合起来只答一次 (forViewSlot 取**形参槽自己**那一档),
    // 发码只在这一位主人里登记交回, 站点不许自己补一行。
    bool argHandsOverProjectRef(const ASTNode& expr, const std::string& clsPtr);
    void registerClassArgRefHandback(const std::string& clsPtr, const std::string& tmp);
    // 账 #305 §B218 (甲) 形A (第一百四十四刀): 交回的另一半 —— 实参读来的是**借的**时,
    // 临时量先落一枚自有引用 (并按运行期问一句是不是包装器)，与上面那条交回配对使用。
    void registerClassArgRefCopyIn(const std::string& clsPtr, const std::string& tmp);
    // 账 #305 §B218 (甲) 腿⑤ 第三格 (第一百四十六刀): 载体销毁那一族 (`Erase` / `ReDim` 不带
    // Preserve) 的发码主人 —— 只调这一枚，站点不许自己拼 `vb6_SA_ReleaseElements`; 认不出就一声不出。
    // note = 只改注释那一截 (语句站点 / 过程出口两读法共用同一位主人, 臂与问句只有一份)。
    void emitClassArrayElemHandback(const std::string& carrierExpr, const std::string& arrayName,
                                    const std::string& note = "载体销毁前逐枚交回");
    std::vector<const IfaceView*> ivImplementedIfaces(Module& module);
    Decl* ivFindImplMember(Module& module, const IfaceView& v, const IfaceSlotView& slot);
    // §56.69: 窗体模块 Implements 的**静态薄接口单例** (窗体没有实例结构体,
    // `Me` 的默认发码是窗体 HWND —— 不能当接口指针用)。
    void emitFormIfaceImplTables(Module& module);
    // 窗体 Implements 的 legacy / typelib COM 接口 (如 WinSubHook.iSubclass):
    // 发 VB6 双接口布局的静态薄对象 (槽 7/8 = After/Before 的 stdcall thunk),
    // 供 `Subclass Me.hWnd, Me` 后 ObjPtr(Owner) 被手写壳代码 `call [eax+0x1C/0x20]` 使用。
    void emitFormLegacyComIfaceImplTables(Module& module);
    // tB 委托式实现 (ai/022 B10): 本类把接口 v 整份转交给哪个持有字段 (无则 nullptr)
    const ViaView* ivViaFor(const Module& module, const IfaceView& v);
    std::string ivSlotRetType(const Decl* sig);
    std::string ivParamDecls(Decl& d);
    std::string ivParamDeclsRef(const Decl* sig);
    std::string ivForwardArgs(Decl& d);
    std::string ivImplCName(Decl& d);
    // 账 #305 第四百卅八刀 (S2/路线 B): 为一个 (类/窗体 × 接口) 生成 VB6 组合 shadow 表 + trampoline + CRT 注册。
    void emitVtbl6Shadow(Module& module, const IfaceView& v, const std::string& clsId, const std::string& id);
    std::string ivSlotKeyForMember(const IfaceView& v, const std::string& member);
    void emitEventSink(Module& module);
    void emitComVtableSinkDecls();  // .h 前向声明
    void emitComVtableSinks();      // .c 实现



    // P7: 生成Win32窗体框架代码 (WndProc + 控件创建 + 消息映射)
    void emitFormFramework(const FrmFormDesc& frmDesc, Module& module);

    // P7.8: 递归生成菜单项 (VB.Menu子项)
    void emitMenuItem(const std::string& parentVar, const FrmControl& menuCtrl, int& menuId);

    // P7.8: 递归生成菜单点击事件派发 (WM_COMMAND中)
    void emitMenuClickDispatch(const FrmControl& menuCtrl, int& menuId);

    // M22: 转义宽C字符串（UTF-8→\xNNNN），用于AppendMenuW等宽字符API
    static std::string escapeWideCString(const std::string& s);

    // M22: 将非BSTR表达式包装为BSTR (用于字符串连接运算)
    std::string wrapToBSTR(const std::string& expr, Expr& node);

    // §11.225 (第二百四十三刀): `&` 的操作数「能不能是 Null」。
    // 只认两位主人: LiteralKind::Null 字面量、静态档 Variant（排除 knownBstrVars_ ——
    // 那是 inferExprType 对未知符号的回退，不是真的 Variant）。Empty 不是 Null：
    // 它在 `&` 里恒当空串，永远不会让结果变 Null（真机 B6 `Empty & Empty` ⇒ ""）。
    bool concatOperandCanBeNull(const Expr& e) const;
    // §11.225: 能是 Null 的那一侧的折算文本 —— 走 vb6_AmpStr（Null⇒NULL、Empty⇒""），
    // 不走过 wrapToBSTR：后者对 Null 是 94（String 形参口径），`&` 恰好相反。
    std::string concatOperandToBSTR(const std::string& expr, Expr& node);

    // §11.226 (第二百四十四刀): `+` 是否会走 Variant 加法出口 (vb6_VarAddV)。
    // 唯一主人：发码站 (cgen_expr_binary.cpp) 与 inferExprType 各问一次，两边同源。
    bool addNeedsVarArith226(const Expr& e) const;

    // B11 第三批: Print # / Write # 的**单项文本**出口 (按真 VB6 实测字节)。
    // writeMode=false → " " + CStr + " " (Print #); true → Str 去前导 0/空格 (Write #)。
    // 返回的 C 表达式是 BSTR; 类型判不准时回退旧数值路径 (vb6_Str(int32_t))。
    std::string printWriteTextExpr(Expr& expr, const std::string& val, bool writeMode);

    // Fix 194: 字符串型控件属性写入的**唯一**取值入口。RTL 的
    // vb6_SetControlText(hwnd, void* bstr) / vb6_SetMenuCaption 第二参是 BSTR 指针,
    // RHS 若是数值就会被当成指针 —— 必须在此统一转 BSTR, 否则每个属性写入点都得
    // 各贴一遍守卫, 漏一处就静默 UB (见实现处注释)。
    std::string controlPropValueExpr(const std::string& writeFn,
                                     const std::string& valExpr, Expr& valueNode);

    // Fix 100a: 判断表达式本身是否为"返回 BSTR 的调用" (顶层前缀判定, 非子串判定).
    // 用于 wrapToBSTR 的 BSTR 直通分支 — 实参中含 vb6_BSTR_FromStr 的标量函数
    // (vb6_Len("abc") 等) 不得因未锚定子串检查被判为已是 BSTR.
    static bool isBstrReturningCall(const std::string& expr);

    // P7.8: 转义C字符串中的特殊字符
    static std::string escapeCString(const std::string& s);

    // P7.5: 判断控件属性访问 → 返回RTL读取函数名 (如"vb6_GetControlText")
    // 空字符串表示不是已知控件属性
    std::string getControlPropReadFn(FrmControlType ctrlType, const std::string& propName) const;

    // P7.5: 判断控件属性写入 → 返回RTL写入函数名 (如"vb6_SetControlText")
    std::string getControlPropWriteFn(FrmControlType ctrlType, const std::string& propName) const;
    // P20-36: 生成控件属性访问的HWND参数 (Menu控件用GetMenu+menuId)
    std::string makeCtrlHwndArg(const std::string& ctrlNameLower, FrmControlType ctrlType) const;
    // Fix <vbeclipse>: 控件数组属性写的 callee 实参串。普通控件 = CtrlArr_GetAt(...);
    // 菜单 (vb6_SetMenu* 三参: HMENU, menuId, 值) = "(GetMenu((HWND)窗体), 基址+下标)"。
    std::string ctrlArrWriteCalleeArgs(const std::string& writeFn,
                                       const std::string& arrOrigName,
                                       const std::string& idxArg) const;
    // 控件数组属性读的 callee 实参串（与上面写侧成对）：普通控件 =
    // vb6_CtrlArr_GetAt(...)；菜单数组读 (vb6_GetMenu*) = "(HMENU, 基址+下标)"。
    std::string ctrlArrReadCalleeArgs(const std::string& readFn,
                                      const std::string& arrOrigName,
                                      const std::string& idxArg) const;
    // 账 #305 第三百零九刀: 「这条 callee 是不是窗体 Show 转发子、它还欠哪几枚形参」的
    //   唯一作者。原型住在 cgen_form_ctrl_registry.inc —— 两参 (void* hMDIClient, int modal)。
    //   两条发码路交出的 callee 都已自带 hMDIClient: 半成品 `vb6_form_show_<F>(NULL)`
    //   (cgen_expr_with.cpp 的 With 体内 / cgen_expr_member_form_builtin.inc 的外部窗体),
    //   以及被 cgen_expr_call_com_bind.inc 拆包后剩下的裸名 `vb6_form_show_<F>` (NULL 进了
    //   classMethodObjArg)。两种形状都问得到同一个答案, 所以键按前缀认, 不看尾巴。
    //   交回的表**只列还欠的那一枚** (mode) ⇒ 省略时由 opt_pad 补 0、写多了由 named_args
    //   的 Fix 041b 截断, 两头都不再有各自的特判。
    //   VB 的 Form.Show(Mode, OwnerForm) 里 OwnerForm 没有槽 —— 窗体归属从没建模,
    //   多写那一发按形参表丢掉 (实测 VBFlexGridDemo MainForm.frm:846/861/1138
    //   `.Show vbModal, Me`; 丢掉之前它被一并追加 ⇒ 三参打二参原型, runner 那台新 cl
    //   报 C2197 参数太多, 门红 FlexGridX86)。
    bool formShowForwarderParams(const std::string& calleeText,
                                 std::vector<ParameterInfo>& out) const;
    // Fix <vbeclipse>: 在其他窗体的设计器描述里找控件 (frmViewViews.tvwViews)。
    // 命中返回该控件描述, 否则 nullptr。designerFiles_ 未设 / 非窗体名都返回 nullptr。
    const FrmControl* findExternalFormControl(const std::string& formName,
                                              const std::string& ctrlName) const;

    // 应用 .frm 设计期样式属性 (BorderStyle / Alignment)。顶层控件与容器子控件共用，
    // hwndExpr 为控件句柄表达式 (如 "vb6_hwnd_Foo")。
    void emitDesignerStyleProps(const FrmControl& ctrl, const std::string& hwndExpr);

    // 账 #125: 应用 .frm 设计期的**状态**三件 (Enabled / Visible / CheckBox·OptionButton 的 Value)。
    // 顶层控件与容器子控件两条创建路共用; hwndExpr 同 emitDesignerStyleProps。
    void emitDesignerStateProps(const FrmControl& ctrl, const std::string& hwndExpr);
    // 账 #142: 设计期那两条**字符串**属性（ToolTipText / Tag）的发码。与上面那条一样被
    // 顶层控件与容器子控件两条创建路共用；只在 .frm 写了非空值时发。
    void emitDesignerStringProps(const FrmControl& ctrl, const std::string& hwndExpr);

    // 账 #154（C29-SL-q）: 设计期 `FontName` / `FontSize` 打到窗口上。
    // 与 #125 / #142 同一形状 —— **两条创建路都要调**（顶层那趟与容器子控件那趟），只接一头就是本线踩过几次的那声不响。
    void emitDesignerFontProps(const FrmControl& ctrl, const std::string& hwndExpr);

    // 账 #160: 设计期 `TabIndex` 下发到窗口（存窗口属性 `VB6_TabIndex`）。
    // `.frm` 写了照发的，没写用 `declarationIndex`（同一父窗内的声明序号）兜底 ——
    // 兜成 0 会让多枚控件同时声称 TabIndex=0。两条创建路都要调。
    void emitDesignerTabIndexProp(const FrmControl& ctrl, const std::string& hwndExpr,
                                  long declarationIndex);

    // 账 #197: 设计期 `ScaleMode` 下发到窗口属性 `VB6_ScaleMode`（写了才发）。
    // **三条落点共用这一处**：顶层创建路、容器子控件创建路、窗体自己的 WM_CREATE。
    void emitDesignerScaleModeProp(const FrmControl& ctrl, const std::string& hwndExpr);

    // 返回控件类型相关的 Win32 样式位 (BS_*/SS_*/ES_*/CBS_*/LBS_*/WS_BORDER...)。
    // 顶层控件与容器(Frame/PictureBox)子控件必须使用同一套逻辑，否则子控件缺
    // SS_NOTIFY/BS_GROUPBOX 等样式会导致外观/交互 (含 tooltip) 异常。
    long controlTypeStyleBits(const FrmControl& ctrl) const;

    // 账 #83(a)（C29-SL-r，读数见 029 的 `C29-SL-r-0`）: 创建时要不要立 `WS_TABSTOP`。
    // VB6 的 `TabStop` 默认是 True，而这个位在**两条创建路上以前都没立过**（backend 里这个常量
    // 一次都没出现过）⇒ 所有控件读回 False、模态窗体里 Tab 不走。两处调用（顶层 + 容器子控件），
    // 拿不到焦点的那几类不立，`.frm` 显式写了 `TabStop` 的按写的来。
    long controlTabStopStyleBit(const FrmControl& ctrl) const;

    // 账 #83(b2): 容器（Frame / PictureBox / SSTab）要不要挂 `WS_EX_CONTROLPARENT`。
    // `IsDialogMessage`（账 #83(b1) 刚给主泵接上）默认只看**活动窗口的直接子窗口**，
    // 不走进没挂这一位的容器 ⇒ 容器里的控件压根进不了 tab 序（实测站点序列
    // `cmdIn1 → cmdTop2 → cmdTop1`，Frame 里的 cmdIn2/cmdDeep 一步都不到）。
    // 容器清单与 `cgen_form_frame_menu.inc` 里那条递归清单同一族 —— **两条创建路都要挂**
    // （容器自己也可以是子控件：嵌在 Frame 里的 Frame 走第二条路）。
    // 账 #167：这类型算不算**容器**（会发子控件、要挂 CONTROLPARENT、子控件要吃派发）。
    // 创建侧与两趟派发侧共用这一处 —— 派发侧以前少认 SSTab ⇒ 子控件 id 整体错位。
    bool controlIsContainerType(const FrmControl& ctrl) const;

    long controlContainerExStyleBit(const FrmControl& ctrl) const;

    // 账 (TeeChart 夹具): 窗体树里有没有「程序化赋值会派发事件」的控件 ——
    // CheckBox/OptionButton 的 Value 真变化发 Click，H/VScrollBar 的 Value 真变化发 Change
    // （口径见 RTL 的 vb6_Form_SetLoading 注释）。有这类控件才需要在 CreateControls 外面
    // 挂/摘 loading 闸；没有就一行都不发，免得把每一张只有按钮/文本框的窗体也改出形状差异。
    bool formTreeHasEventLoadingUsers(const FrmControl& root) const;

    // 账 #158（按钮那一半）: BUTTON 类的焦点通知（`BN_SETFOCUS=6` / `BN_KILLFOCUS=7`）只有创建时
    // 挂了 `BS_NOTIFY` 才会往父窗发（裸码实测 `.build/bnnotify/bnnotify.c`，两枚按钮只差这一位）。
    // 两条创建路共用这一处判断（顶层 + 容器子控件）。`BN_CLICKED` 不需要这一位，
    // 所以按钮的 `_Click` 一直是通的——但挂上这一位之后，通知里多了 6/7，
    // 所以 Click 那条 arm 必须开始按 `code == 0` 过滤（见 create 那一趟）。
    long controlButtonNotifyStyleBit(const FrmControl& ctrl) const;

    // 账 #157: VB6 把窗体显示出来时，焦点交给**这枚窗体里 TabIndex 最小的那枚拿得到焦点的控件**
    // （不是创建顺序 —— `.frm` 里控件的书写顺序与 TabIndex 常常相反，实测探针里 cmdB 先创建、
    //  cmdA 才是 TabIndex=0）。这一份**留在发码期算**（账 #160 之后运行期已经有了 `VB6_TabIndex`，
    //  可选改运行时；挪过去要连带把排除表与"每父窗自己编号"的口径一起搬，不值当为省一行发码去冒这个险）。
    // 算出来的目标一次性存到窗体句柄上，由 RTL 的 `vb6_ShowForm` 在激活之后应用。
    void emitFormInitialFocus(const FrmControl& formNode);

    // C29-SL-h: Slider 的创建样式位（TBS_AUTOTICKS / TBS_VERT / TickStyle 那三位）。
    // 顶层与容器子控件两条创建路各自都要它，所以单独一处折算、两处调用（账 #83）。
    long sliderStyleBits(const FrmControl& ctrl) const;
    // C30-UD-a: UpDown 的创建样式位（UDS_*），同样两条创建路共用。
    long updownStyleBits(const FrmControl& ctrl) const;

    // C29-SL-l（账 #143）: 控件的**零实参方法**（`SetFocus` / Slider 的 `ClearSel` 这一族）。
    // 一形带括号（走表达式路）、一形不带（走语句路），两条码头都调这两个函数，
    // 免得又只接一头、留下编得过而运行期一声不响的那条静默空转。
    // objExpr 两种形态都认：`vb6_hwnd_List1`（表达式路）与裸小写名 `list1`（语句路）。
    bool formCtrlSlot(const std::string& objExpr, FrmControlType& outType,
                      std::string& outHwndExpr) const;
    std::string controlZeroArgMethod(FrmControlType ctrlType,
                                     const std::string& memberLower,
                                     int* outArgc = nullptr) const;  // 账 #278 §B72: 名字 + 实参个数
    // 账 #196: **一个实参**的控件方法表（TextHeight / TextWidth）。只交名字，实参由码头拼 ——
    // 与上面那张表同一套规矩，With 形与带括号裸形两条码头都要接。
    std::string controlOneArgMethod(FrmControlType ctrlType,
                                    const std::string& memberLower,
                                    int* outArgc = nullptr) const;

    // 账 #196 第三条: 控件的单位换算方法（ScaleX/ScaleY，三个实参）名字表 —— 同一套
    // 「表只交名字、实参由码头拼」的规矩，且刻意不给通用行（理由见定义处）。
    std::string controlScaleMethod(FrmControlType ctrlType,
                                   const std::string& memberLower,
                                   int* outArgc = nullptr) const;

    // 第十五刀 (b716): 窗体**自身**的内建方法名表 (Show / Hide / Refresh / SetFocus /
    // Move / ZOrder)。与上面几张表同一族, 但只答「是不是方法」这一问 —— 这几枚的出口
    // 不在发码侧拼函数名, 而是交宿主模型的调用链 (uc_hostmodel_call.inc) 按名应答,
    // 所以表里不需要 RTL 函数名与实参个数。用途见 cgen_expr_call_com_bind.inc 那道
    // 「取属性 + 默认成员下标」闸门: 方法不许走那一档。
    bool formBuiltinIsMethod(FrmControlType ctrlType,
                             const std::string& memberLower) const;

    // 账 #278 §B72 第十三刀: Winsock 那一族八枚成员的名字 + 各自的实参个数（一条答案）。
    // 与上面几张表同一套规矩: 表交名字与个数，实参由码头拼。
    std::string controlWinsockMethod(const std::string& memberLower,
                                     int* outArgc = nullptr) const;

    // 账 #221 = C29-PL-a: 控件的**画表面方法**名表（目前只有 Line，六个实参）。
    // 与上面三张表同一套规矩: 表只交名字、实参由码头拼，且**刻意不给通用行** ——
    // VB6 只有画得上去的那几枚（Form / PictureBox）有 Line，给成通用行就等于允许
    // `List1.Line (0,0)-(1,1)` 也答一次成功（同 #192/#196 那条"别伪造成功"的口径）。
    std::string controlCanvasMethod(FrmControlType ctrlType,
                                    const std::string& memberLower) const;

    // C29-SL-n（账 #141）: 「这枚控件要不要子类化」的**唯一一份**判据。
    // 这一趟原本被抄成三份：发 arm 的 `cgen_form_wndproc_subclass.inc`（按 info.hasXxx 汇总）、
    // 装的 `cgen_form_frame_menu.inc`、拆的 `cgen_form_wndproc_dispatch.inc` —— 后两份各写一遍，
    // 实测两份都**少了 `_DblClick` 与 `_Paint`**：只挂 `xxx_DblClick` 的控件，子类过程与
    // `WM_LBUTTONDBLCLK` 那一条 arm 在产物里生成得好好的，却**一次都没被 install**
    // ⇒ 处理器编得过、永不触发（`Slider` 首当其冲，本页 §3 就写着 DblClick）。
    // ⚠ 内容与发 arm 那一趟的 info.hasXxx 逐条对应，**两边一起改**才有意义；
    //   焦点与 Click 那两条必须带排除表，否则同一次操作会从两条路各发一次（C29-SL-g / SL-d）。
    // 账 #189: 控件数组整体成员 (Count/LBound/UBound) 的唯一出口; 不是这三条返回空串。
    std::string ctrlArrayMetaMemberExpr(const std::string& arrName,
                                        const std::string& memberLower) const;
    // 账 #190: 事件处理器的 C 函数名 = 符号自己的拼写 (与 Sub 的写法一致); 没处理器返空串。
    std::string eventHandlerFn(const std::string& ctrlName,
                               const std::string& suffix) const;
    // 账 #191: 工程内 UC 的实例成员访问 (Fix 112 的出口)。recvExpr = 该实例的宿主句柄表达式,
    // 单枚控件与控件数组元素两条路只差这一个串。命中返回 true (已填 lastExpr_/pendingChainObj_)。
    bool emitUcInstanceMemberExpr(const std::string& ucClass, const std::string& member,
                                  const std::string& recvExpr);
    // 账 #191 续: 「宿主句柄 → UC 类实例指针」这一形也只住在本文件 —— ByRef 实参要的是
    // **可寻址**的左值 (外层再取地址), 不是成员调用结果; expr/ 里不再手拼 vb6_UC_InstanceOf。
    std::string ucInstanceThisPtrExpr(const std::string& clsPtr, const std::string& recvExpr);
    bool controlNeedsSubclass(const FrmControl& ctrl) const;
    // 账 #305 第394刀: VB6 Graphical 风格的 OptionButton/CheckBox (Style=1)。原生
    // BS_AUTORADIOBUTTON/BS_AUTOCHECKBOX 的 push 态主题画成灰钮, 从不读设计器 BackColor
    // (CheckBoxCombo demo 的 optBackColor/optForeColor 色块全灰 = 症状③)。判据一处收口,
    // 供 controlNeedsSubclass + 子过程发码 + 两条创建路共用; 非虚, 不改 CCodeGen 数据布局。
    bool isGraphicalButtonCtrl(const FrmControl& ctrl) const;

    // C29-SL-o（账 #83 的 Slider 半边）: Slider 的**设计期值面**下发。
    // 这段原本内联在 cgen_form_ctrl_style_apply.inc（只有顶层控件走得到），容器
    // （Frame / PictureBox / SSTab）里的子滑杆拿不到 ⇒ `.frm` 写的 Min/Max/Value/
    // Small·LargeChange/TickFrequency/Sel* 整条丢（实测顶层读回 10/100/42/2/9/5、
    // Frame 内读回 0/100/0/1/20/0 = 原生默认档）。抽出来两条创建路共用，hwndExpr 由调用方给
    // （顶层那趟自己算槽、子控件那趟用 childHwndRead）。
    void emitSliderDesignTimeInit(const FrmControl& ctrl, const std::string& hwndExpr);
    // C30-UD-a: UpDown 的设计期值面（Min/Max/Value/Increment/Wrap/Alignment/Orientation/
    // SyncBuddy/BuddyControl）—— 与 Slider 同一条口径，两条创建路调同一个出口。
    void emitUpDownDesignTimeInit(const FrmControl& ctrl, const std::string& hwndExpr);
    // b1004: Animation / FlatScrollBar 的设计期值面（两条创建路共用）。
    void emitAnimationDesignTimeInit(const FrmControl& ctrl, const std::string& hwndExpr);
    void emitFlatScrollBarDesignTimeInit(const FrmControl& ctrl, const std::string& hwndExpr);
    long animationStyleBits(const FrmControl& ctrl) const;
    long flatScrollBarStyleBits(const FrmControl& ctrl) const;

    // VB6 PictureBox/Image 的 STATIC 控件不显示 Caption (标题在创建时应清空)。
    bool controlTypeClearsCaption(const FrmControl& ctrl) const;

    // C29-1a: Shape / Line 的两条创建路 (顶层控件 与 Frame/PictureBox 子控件) 共用一份
    // 口径 —— 之前这两类在 controlTypeToWin32Class 里返回 nullptr, 控件被当"不可见控件"
    // 跳过 (句柄永远 NULL), 而属性表/自绘窗口类其实早就写好了, 缺的就是创建那一刀。
    //  1) Line 没有 Left/Top/Width/Height: 窗口矩形 = X1/Y1/X2/Y2 (容器缇值) 的包围盒;
    //  2) 设计期的 Shape/FillStyle/BorderStyle/BorderWidth/两个颜色 要落到控件属性上。
    static void lineRectFromEndpoints(const FrmControl& ctrl,
                                      int& l, int& t, int& w, int& h);
    void emitShapeLineProps(const FrmControl& ctrl, const std::string& hwndExpr);
// ImageCombo 设计期初始化: Style/Locked/Indentation/Text (创建后落到 RTL 容器/内嵌 combo 上)。
void emitImageComboDesignProps(const FrmControl& ctrl, const std::string& hwndExpr);
    // 控件初始化时的句柄表达式: 控件数组走 CtrlArr_GetAt, 其余走 vb6_hwnd_<名>。
    // (Shape/Line 的设计期初始化以前硬写 vb6_hwnd_*, 控件数组那条路会打到空句柄上)
    std::string ctrlHwndExprForInit(const FrmControl& ctrl) const;

    // C29-SL-d: 该控件的 Click 是否已由原生通知（BN_CLICKED / *_SELCHANGE /
    // TCN_SELCHANGE …）送出。子类化那一路补 Click 档时必须按它排除，否则双发。
    // 定义与逐条来源清单在 cgen_util_ctrl.cpp；两个使用点分别是
    // cgen_form_wndproc_subclass.inc（发不发这条 arm）与 cgen_form_frame_menu.inc
    // （要不要装子类化）。
    static bool controlClickFromNativeNotify(FrmControlType ctrlType);
    // 账 #222: 控件数组元素的键 (见 cgen_util_ctrl.cpp 的定义处)。
    static std::string ctrlElemKey(const std::string& ctrlName, int index);
    // 账 #229: `对象.成员` 的对象位是不是窗体控件（单枚 / 数组元素两形同归），
    // 定义与实测症状在 cgen_util_ctrl.cpp。
    bool ctrlTypeOfMemberObject(const Expr* obj, FrmControlType& outType) const;
    // 账 #231 的唯一问话口：`对象.成员` 若是窗体控件（或跨模块窗体默认实例）的属性，
    // 答出 controlPropType 表里的类型。定义在 cgen_util_type.cpp —— 那里是它唯一的调用者，
    // 表本身（controlPropType）与控件身份判定（ctrlTypeOfMemberObject）各自只留这一处调用。
    bool ctrlMemberPropType(const Expr* obj, const std::string& memberName, Vb6Type& outType,
                            FrmControlType* outCtrlType = nullptr) const;
    // C29-SL-g: 同理，但排除的是**焦点**通知（TextBox/ComboBox/ListBox/命令按钮那六类的
    // GotFocus/LostFocus 由父窗的 WM_COMMAND 码供，见 cgen_form_wndproc_dispatch.inc 开头）。
    // 三处使用点：发 arm（subclass）、装子类化（frame_menu）、拆子类化（dispatch）——
    // 这一句判据在仓里本来就被抄成三份，任何一处不同步都会留下"装了不拆"或"发了不装"。
    static bool controlFocusFromNativeNotify(FrmControlType ctrlType);

    // P11.7: 返回控件类型的默认属性名 (如 TextBox->"Text", Label->"Caption")
    // 空字符串表示该控件类型无默认属性
    static const char* getDefaultPropertyName(FrmControlType ctrlType);

    // 账 #256: 上面那张名字表配套的一问 —— 「折出来那个值是什么型」。
    // 只有裸控件名被折成默认属性那一路问它（打包档），别的属性读法仍问 controlPropType。
    static Vb6Type defaultPropType(FrmControlType ctrlType);

    // 生成类方法函数体中的Me引用名
    std::string classMeParam() const;

    // Fix 019: 在事件包装函数体内把 void* handler 转换为类指针类型
    // 用于替代历史上误用的 classMeParam() (那是参数声明, 不能作为函数调用实参)
    std::string classHandlerCast() const;

    // ---- 二元运算符映射 ----
    std::string mapBinaryOp(BinaryOp op) const;

    // ---- 表达式类型推断 ----
    // 推断表达式的Vb6Type（简化版，用于Select Case等需要类型判断的场景）
    Vb6Type inferExprType(Expr& expr) const;
    // ai/030 续 (§性能): 上面那枚是按节点缓存的薄包装, 真身在这里。缓存 epoch 由
    // bumpInferEpoch 推进 (过程入口 / emitStmtList 的语句边界), 见 cgen_util_type.cpp。
    Vb6Type inferExprTypeImpl(Expr& expr) const;
    // 账 #305 §11.157 (第一百七十四刀): 数组元素读的**声明元素档**只问 Boolean 这一格
    // (拼串站要用它把 VB6 的 "True"/"False" 保住)。证据与窄化站同源:
    // arrayElemTypes_ / inferUdtFieldVb6Type —— 不新开第二张表。
    bool arrayElemIsDeclaredBoolean(const IndexOrCallExpr& call) const;
    static void bumpInferEpoch();

    // 账 #305 第311刀: 「一条 Select Case 的 Case 标签落在哪一档」的**唯一**回答处
    // （主语静态答 Variant 时，承载档由这里回答，见 cgen_select.cpp 的契约注释）。
    // 一个标签都不许漏：`Case Is` 的右操作数、`Case a To b` 的两端都算标签；`Case Else`
    // 不在这张表里（它在 SelectCaseStmt::elseCase）。空表答 NoString —— 没有标签就没有证据。
    // 第319刀多一档：Mixed = 至少一枚 String 且并非全是 ⇒ 主语是槽时逐项 VarCmp。
    enum class SelectCaseLabelClass { AllString, Mixed, NoString };
    // 账 #305 第324刀: 同一次遍历顺带回答「有没有一枚标签**本身就是整枚 Variant 槽**」。
    // 传 *outSlotLabel 即写；不开第二处问句 —— 承载档由标签回答这条口径只有一个主人。
    SelectCaseLabelClass selectCaseLabelClass(SelectCaseStmt& node,
                                              bool* outSlotLabel = nullptr) const;

    // ai/009 §5.10 (P3): 给**窄整型目标**的赋值右值套上溢出检查 (vb6_ChkByte/
    // ChkInt/ChkLong), 越界即 run-time error 6。原先这类赋值是裸 `t = v;`, 由 C
    // 静默截断 (`a As Byte: a = -1` ⇒ a=255)。
    // 只在右值类型**可能**超出目标范围时套; 同宽/更窄的右值套上去是恒真的噪声。
    // 目标的窄整型档由下面那条出口答 (账 #261 起不再是"只认裸标识符")。
    std::string narrowCheckAssign(Expr* target, Expr* value, const std::string& cValue) const;
    // 账 #305 §11.158 (第一百七十五刀): Currency 赋值圈的**唯一**出口。
    // Assignment 与 Let 两条语句站共用它 (VB6 的 Currency 是定点 4 位, C3 用 double 承载)。
    std::string currencyAssignWrap(Expr* target, const std::string& cValue,
                                   const Expr* rhs = nullptr) const;
    // 账 #305 §11.160 (第一百七十七刀): **ByVal Currency 形参**的调用点折数出口。
    // VB6 把实参交给 ByVal Currency 形参时先折到 4 位 (探针 .temp/k177p 的 A1..A6 /
    // B1/B2/E1: 真 VB6 交 1.2346, 改前我们交 1.234567)。只圈 ByVal 那一形 ——
    // ByRef 交的是地址, 折数发生在被调方的赋值站 (H1 两边相同)。
    std::string currencyByValArgWrap(Expr* arg, const std::string& cValue,
                                     Vb6Type paramType, bool isByVal) const;
    // 账 #305 §11.161 (第一百七十八刀): **Currency 变量的身份**在装箱站的唯一出口。
    // VB6 里 `Dim c As Currency: v = c` 得到 VT_CY(6)，而 Currency 在 C 侧就是 double，
    // inferExprType/_Generic 都只能答 VT_R8(5)。判据只问 knownCurrencyVars_（与赋值站、
    // 实参折数站同一张表）；不认成员/数组元素/运算结果（各自在册）。
    std::string currencyVariantBox(Expr* expr, const std::string& cExpr) const;

    // 账 #261 (§B77②): 「这枚左值是哪档窄整型」的**唯一**回答处 —— 标量标识符、
    // UDT 字段 (含 With 成员、数组元素身上的字段)、本模块数组的元素三形都问这里。
    // 只许答 Byte / Integer / Long; 认不出 (Array 旗标 / UDT 整体 / Variant / 对象 /
    // String / 推不出) 一律 Unknown ⇒ narrowCheckAssign 原样发, 与改前同形。
    Vb6Type narrowTargetTypeOf(Expr* target) const;

    // 账 #305 §B184 (第七十五刀): 「这一档 VB 窄整型要套哪一枚范围闸、闸的位宽是多少」
    // 的**唯一**答案处。返回 nullptr = 这一档不是窄整型 (调用方原样发)。
    // 两位主人: ① 赋值路 narrowCheckAssign (还要按**源**宽决定套不套, 所以取 bits);
    // ② COM 字段写回路的 let 腿 (cgen_com.cpp) —— 值是以 Variant 的 lVal 交回来的,
    //   恒为 int32, 存进比它窄的那一档就会被 C 静默截断, 所以那一侧只问闸名。
    const char* narrowCheckFnForVbType(Vb6Type t, int* bits) const;

    // P20-42: 窗体控件的**属性返回类型**。见 cgen_util_type.cpp 的 MemberAccessExpr
    // 分支: 那里对 `对象.成员` 的兜底是 lookupModule(memberName), 只按成员**裸名**
    // 查模块符号 —— 于是 `SSTab1.Tab` 会命中返回 BSTR 的内置函数 vb6_Tab 而被判成
    // String, 生成码不给 vb6_CStr(vb6_VariantFromValue(...)) 包装, 而 RTL 的
    // vb6_SSTab_GetTab 返回的是 int32_t → 整数被当 BSTR 指针解引用 → 0xC0000005。
    // 返回 Unknown 表示"这张表不管", 调用方照旧走原有兜底。
    Vb6Type controlPropType(FrmControlType ctrlType, const std::string& propName) const;

    // 账 #255: COM 调用交回的 VARIANT* 当对象引用用时唯一的解封点 (cgen_util_com.cpp)。
    static std::string comObjectRefFromCallExpr(const std::string& expr);

    // 账 #305 第二百四十九刀: 上面那一问的反向 —— 值语境吃到「交回对象的那一枚出口」时,
    // 换成同元的通用出口 (对象出口对非对象档压根交回 NULL, 见定义处注释)。空串 = 不管。
    std::string comValueTwinForObjectReadExpr(const std::string& cExpr) const;

    // Fix 029: 严格 Variant 推断 — 仅当表达式"明确"为 Variant/Variant 数组时返回 true.
    // 与 inferExprType 不同: inferExprType 对内置函数/Udt 字段访问等无法识别的情况
    // 会回退到 Variant (默认值), 此处不认为那些是 Variant, 避免误用 vb6_VariantToXxx 包装.
    // isArrOut: 若不为 nullptr, 用于返回是否为 Variant() 数组类型.
    bool isDefinitelyVariantExpr(Expr& expr, bool* isArrOut = nullptr) const;

    // 账 #305 第381刀: 索引式控件属性访问器 (vb6_Get/SetSelected、Get/SetListItem、Get/SetItemData、
    // RemoveItem、AddItem 插入位) 的 index/位置形参在 RTL 是 int，但 VB6 调用侧常传 `As Variant`
    // 索引 (如 UserControl.RemoveItem(ByVal Index_or_Item As Variant) 体内 .Selected(Index_or_Item))。
    // 直接把 vb6_VARIANT 递进 int 形参 → C2440。此处统一发码：判定"确为 Variant 标量"
    // (isDefinitelyVariantExpr 读声明那几张表, 不走 inferExprType 的未知回退假阳) 才包 vb6_VariantToLong;
    // 真 int/字面量索引原样交出 → 既有夹具发码逐字节不变 (零回归)。emitExpr 副作用照旧在此发生。
    std::string ctrlIndexIntArg(Expr& idxNode);

    // 账 #238: 「这个操作数能不能当 vb6_VARIANT* 取址」只有一处判据。vb6_VarCmp*(&A,&B)
    // 那四个取址点以前只看名字形状 (裸标识符就 & 取址), 于是 `Dim d As Double` 的地址被当
    // vb6_VARIANT* 递进 RTL —— 按 VARIANT 的布局读一个 8 字节标量: 答案错, 且越界读。
    // 裸名字那一形交回 isDefinitelyVariantExpr (声明那几张表 + 符号表); 其余形状不在这里回答。
    bool cmpOperandMayTakeAddr(const std::string& c, Expr* ast) const;

    // Fix 038b: 基于 C 表达式字符串的 Variant 检测 — 补充 isDefinitelyVariantExpr
    // 的 AST 级检测. 当 codegen 生成的 C 表达式包含已知返回 vb6_VARIANT 的函数调用
    // (如 vb6_VariantArrayGet, vb6_VariantFromComResult 等) 时, 判定为 Variant.
    // 仅检查顶层表达式 (去除前导括号后), 避免对子表达式误判.
    bool cExprIsVariant(const std::string& cExpr) const;

    // 账 #305 第二百四十四刀: 「这发交回的 C 是不是裸晚绑定调用的结果」—— 那四枚 RTL 出口
    //   (vb6_ComCall / vb6_ComCallByDispid / vb6_ComGetProp / vb6_ComGetObjectProp) 的签名都
    //   返回 void* 承载一枚堆上 VARIANT*。只认这四枚: vb6_ComCallInt/BSTR/Double/Object 与
    //   vb6_ComGet*Prop 那些带类型的出口交回的已经是具体 C 档, 算进来就是二次解包。
    //   按位置 0 的严格前缀认, 不剥外层括号 —— 剥了就分不清「一整发裸调用」和「(裸调用 & 裸调用)」
    //   那种已经折过的式子, 后者交进真值出口会把整只式子当槽读。
    bool cExprIsBareComResult(const std::string& cExpr) const;
// 第394格: 对象出口 `vb6_ComCallObject(...)` 只交 IDispatch* —— 方法实际答标量时
// (实测 cToolsStr.IsEmptyEx 答 VT_BOOL) 它恒交 NULL。用在**标量上下文**时换主 VARIANT
// 出口：两者形参完全同形 (disp, name, args, argc)，只换函数名，尾巴逐字不动。
// 换不了（不是这个前缀）返回空串。
std::string comCallObjectToVariant(const std::string& cExpr) const;

    // 账 #305 第二百四十四刀: 「把这条 C 表达式折成 VB6 的真值测试」的唯一主人 —— 条件那一族
    //   七站 (If / ElseIf / Do While / Do Until / Loop While / Loop Until / While Wend) 都问它。
    //   裸晚绑定调用走 vb6_ComResultToBool; 整只槽走 vb6_VariantToBool (Fix 090ag 那条老答案,
    //   逐字沿用); 其余原样交回。
    std::string conditionTruthExpr(const std::string& cExpr, Expr* cond) const;

    // §11.277 (第二百九十五刀): 「这枚表达式是不是**静态 Object 变量**」的唯一判据。
    //   三道否决（都是实测撞过的）：变体槽/布尔/字符串三张 per-过程 表先否决；
    //   文本必须是这个变量本身（`If Err Then` 的 cond 文本是 `vb6_ErrNumber()`，
    //   按名字认会把它当对象站）；最后先问符号表类型（`Vb6Type::Object`），
    //   查不到声明才退回名表。
    bool isStaticObjectVarExpr(const Expr* e, const std::string& cExpr = std::string()) const;
    // §11.280 (第二百九十八刀): 同一道判据的**严格版** —— 本作用域（当前过程）先问，
    // 命中就以它为准（`New_Value As Long` 这类同名参数立刻否决），不命中才问模块级。
    // 带类型 COM 变量（knownTypedComVars_）不算 —— 那一族在语料里大量出现，没量过。
    bool isStaticObjectVarExact(const Expr* e, const std::string& cExpr = std::string()) const;
    // §11.281 (第二百九十九刀): 对象值站的**非裸变量**槽 —— 真机 P334 的三种形：
    //   ① `Abs(a(0))`，a 是 `Dim a(1) As Object`：Nothing ⇒ 91、活 ⇒ 450，目标不动；
    //   ② `Abs(GetObj())`，过程返 `As Object`：同上两档；
    //   ③ 裸变量本身（§11.279/§11.280 已接）。
    // `o.Count` 那一形**不在这里**：成员读先走 COM 取值，读回的 Variant 再进 Abs
    //（真机 E01 `Abs(lObj.Count)` = 0 且无错）。
    bool isObjectValueSlot(const Expr* e, const std::string& cExpr = std::string()) const;

    // §11.255 (第二百七十三刀): 「这枚右值是不是**可能为 Null** 的比较/逻辑表达式」的
    //   唯一装箱入口。命中则交回 vb6_VARIANT 表达式（比较站/逻辑站那两枚既有守卫），
    //   否则空串 —— 调用方原样发码。只问守卫，不另立第二份判据。
    std::string nullGuardBoxV255(const ASTNode* valueNode, const std::string& cExpr) const;

    // 第一百零一刀 (§11.79): 「这一枚节点本身是不是晚绑定成员读/调用」—— 判据与第九十八/
    //   九十九/一百刀同一枚：接收者按**链根**判（晚绑定 Object 变量），排除控件数组 /
    //   伪宿主 / Me / 同工程函数名。条件位那一族（If / ElseIf / Do While / While Wend）问它。
    bool lateBoundComReadExpr(Expr* e) const;
    // 同一判据的**树**版：这棵表达式里有没有任何一枚晚绑定成员读。
    bool exprHasLateBoundComRead(Expr* e) const;
    // 第一百九十一刀 (§11.174): 「这枚表达式求值时可能 raise」—— 语句位置调用的实参
    //   守卫开闸判据。第一百零二刀只认晚绑定 COM 读，普通过程调用 / 内建 / 除零没有
    //   开闸，于是真机 A7/A8 的「坏实参之后不求值、被调方不进入」在 C3 里不成立。
    //   判据取**保守的宽**：树里有调用（用户过程 / 内建 / 方法 / 下标）或除零算符即真。
    bool exprCanRaiseStmt(Expr* e) const;
    // §11.248: 右值树里是否有本语句直接 raise 的内建/算符；显式 Let 复用同一守卫。
    bool exprCanRaiseDirect(Expr* e) const;
    // 第二百三十一刀 (§11.214): 「变体目标这一句的右值可能 raise」—— 比 exprCanRaiseStmt
    //   宽一档：任何算术算符（Add/Sub/Mul 也算）在**整只变体槽**参与时都会先做数值提取，
    //   而那次提取会 raise（真机 .temp/k225p/P325 W7: `w = v + 1`，v="x" ⇒ 13 且目标不动）。
    //   只给「Variant 目标赋值」那一站用；语句实参那一族仍走 exprCanRaiseStmt，
    //   两者不合并（合并会把第一百九十一刀已量的格重新洗一遍）。
    bool exprCanRaiseVariantStore(Expr* e) const;
    // 第一百九十二刀 (§11.175): 赋值站的「右值里有一次**必然爬出被调方**的 raise 调用」。
    //   与 exprCanRaiseStmt 的区别 = 被调方自带 On Error 与否（真机 D2/D10 两个反例）。
    bool exprCallsUnprotectedProc(Expr* e) const;
    // 第一百九十三刀 (§11.176): 过程体里有没有 `On Error Resume Next`。
    bool hasResumeNextInStmts(StmtList& stmts) const;
    // 第一百九十二刀: 建 procHasErrHandler_（本模块过程 → 是否自带 On Error）。
    void scanProcErrHandlers(Module& module);
    // 第一百零一刀 (§11.79): 条件位收口 —— 条件里含晚绑定读时，先发一行序号捕获，
    // 再把条件表达式折成 vb6_CondIfErr(<序号>, (<cond>))：求完序号变了就按真。
    // 真机 H1–H5: 单行 If / 多行 If 块 / ElseIf / Do While 的条件报 438 之后那一支都执行。
    // 不含晚绑定读的条件**逐字节不变**（直接交回 cExpr）。
    std::string guardCondLateRead(const std::string& cExpr, Expr* cond);
    // 第一百零三刀 (§11.81): 取反站 / 后测站的条件守卫 —— 报错 ⇒ 条件按假
    // （真机 J 族：前测不进退出、后测两站出循环）。
    std::string guardCondLateReadNoErr(const std::string& cExpr, Expr* cond);

    // 账 #305 §B171 (第六十二刀): 「这一枚 C 文本是不是**类字段里那枚 Variant 槽的读**」——
    // cExprIsVariant 的一条来源, 单独成一枚是因为它是**唯一可寻址**的那一档: 装箱站对
    // 「槽的函数结果」只能复制, 对「槽字段本身」可以直传 &(...)。判据 = 尾注里那个
    // ` variant` 词, 由两条成员读的发码路按 classFieldKind (§B169 的唯一出口) 盖上。
    bool cExprIsVariantSlotFieldRead(const std::string& cExpr) const;

    // §B172 同一出口的**识别半**: 「这枚 C 文本是不是类数据字段的读」。
    // 尾注由 classFieldReadExpr (本文件上方声明) 唯一拼出, 三种形态只差后缀:
    // ` field */` / ` field variant */` / ` field voidptr */`。值成员空括号那个判据
    // (cgen_expr_call_builtin_argtype.inc 的 §38-C/D/E) 问的就是这一问 —— 它不许自己
    // 去认尾注那段文字 (check_variant_slot_store.ps1 的 R5d 钉死这一点), 只许调这里。
    bool cExprIsClassFieldRead(const std::string& cExpr) const;

    // 账 #305 §B172 (第六十三刀): 上面那个词的**唯一作者** —— 「把一枚类数据字段的读发出去」
    // 这一件事收成一枚出口。三条成员读的发码路 (点号走 knownClassVars_ 的那一站 / 点号走
    // Fix 088c 由 AST 推类的那一站 / With 体内那一站) 都调它, 尾注与 ` variant` 词因此
    // 只有一个来源。测量在案的教训: 本函数落地前只有前两条调得到那个词, 第三条 (类形参
    // `UseAll(h As K63Holder)` 发 `(*h)->PV`) 不写尾注 ⇒ 「按文本认槽」一律答否 ⇒
    // InStr(h.PV, …) 把整只 vb6_VARIANT 递给 BSTR 形参 = C2440, 两台都没 exe。
    std::string classFieldReadExpr(const std::string& objC, const std::string& clsName,
                                   const std::string& memberName, bool isVoidPtr,
                                   const std::string& markerLabel,
                                   bool lazyAsNew = false) const;

    // 账 #305 §B174 (第六十五刀): 「数值实参交进 VB 的字符串形参 ⇒ 按 VB6 的隐式 CStr 折」这一条
    // 规则的三个问句, 各一处答案, 站点只有一位 (Fix 175, cgen_expr_call_arg_emit.inc):
    //   哪一位算字符串形参 = 形参表 (工程过程 + 92 枚带表的内在函数), 表没有的那族问
    //                      builtinNoParamTableStringSlot (InStr 一族 —— 它故意没形参表);
    //   哪一档要折           = typeTakesImplicitCStr (两位旧主人两份清单的并集);
    //   折成哪一种 CStr      = wrapToBSTR (全仓唯一的 数值→BSTR 形状出口)。
    // 原来第二、三问还有另一位主人 = Fix 108c 那张 13 枚名单 (在 argList 拼成串之后做文本替换),
    // 本刀整段撤掉。
    // 账 #305 §B176 (第六十七刀): 「没有形参表的那一族, 第 pos 位要什么 C 档」收成**一枚出口**
    // (builtinNoParamTableFormalCType, 按**写出来的** arity 数位号), 上面那枚「是不是字符串位」
    // 降级成它在 BSTR 档上的投影; 读者 = 这一位出口自己 (投影) + arg_variant 那条臂 (Fix 038b-2),
    // 而 `getRuntimeParamCType` 那张按 callee 名登的 C 签名表**不再答位号** —— 它的 InStr 行是
    // 按 VB 两参形登的, 按发码位号问就会把 int32_t 的 start 位答成 BSTR (§B176 形②)。
    bool typeTakesImplicitCStr(Vb6Type t) const;
    std::string builtinNoParamTableFormalCType(const std::string& callee, size_t argc, size_t pos,
                                               Vb6Type firstArgType) const;
    // 账 #433 §B207 (第一百零五刀): 「这一位要的是不是**日期**」—— 与上面那一问**刻意分开**。
    // 为什么不能从 C 签名反推(§B174 教训① 的同一形状): C 侧全叫 `double`，可引擎对文本实参的
    //   口径按 builtin 分两种 —— `FormatDateTime("46027",0)` = 2026/1/5(纯数字文本按序列号那天)，
    //   而 `Sqr("4")` = 2、`Pow("2",3)` = 8 都是**数值折算**。同一个 `double` 形参，两种问法。
    //   所以这一问自带名单，不许拿 `rtParamType == "double"` 当答案。
    bool builtinNoParamTableFormalIsDate(const std::string& callee, size_t argc, size_t pos) const;
    // 账 #434 §B208 (第一百零六刀): 「这一位要的是不是**数值**(文本实参按数字折算)」
    //   —— 与上面那一问**同形而不同答**。同形: C 侧也都是 double, 同样不许照签名反推。
    //   不同答: 判别格就是引擎读数 —— 同一枚 `DateAdd` 的两个位给出两种问法:
    //     DateAdd("d", "3", "2026/1/5") = 2026/1/8  ⇒ 位 1(number) 走**数值**折算(3 天)
    //     DateAdd("d", 3,   "2026/1/5")            ⇒ 位 2(date)   走**日期**解析
    //   而 Sqr("2026/1/5") = err13 ⇒ 数值那一族**不许**复用 vb6_CDate(会把日期串折成序列号)。
    bool builtinNoParamTableFormalWantsNumericFold(const std::string& callee, size_t argc, size_t pos) const;
    bool builtinNoParamTableStringSlot(const std::string& callee, size_t argc, size_t pos,
                                       Vb6Type firstArgType) const;
    // 账 #305 §B177 (第六十八刀): 同一张表的**第三问** —— 「这一位是不是那枚 _Generic 宏的分派位」。
    // 位号只在 builtinNoParamTableDispatchSlot 里数一遍, 上面「第 pos 位要什么档」与这一问都是它的
    // 投影: needle 那一位对**数值**实参答 BSTR (要折, §B175), 对 **Variant** 实参要**裸交**
    // (宏自己选 vb6_InStrVar 解包并 free) ⇒ 一枚 C 档串表达不了这一位, 六十七刀就是被这一维绊住的
    // (它按「裸交」把整格答成空, 数值那一半跟着掉了, `InStr(2, s, 7)` 当场 AV)。
    // 读者 = arg_variant 那条臂一枚 (Fix 038b-2), 站点数不许增加。
    size_t builtinNoParamTableDispatchSlot(const std::string& callee, size_t argc,
                                           Vb6Type firstArgType) const;
    bool builtinNoParamTableVariantMayStayRaw(const std::string& callee, size_t argc, size_t pos,
                                              Vb6Type firstArgType) const;
    // 账 #305 §B180 (第六十九刀): 「这一位要不要收**整枚槽**而不是收串」—— 一枚出口三件一起答
    // (callee + 位号 + **实参本身是不是槽**)，读者**恰好两枚**：arg_variant 用它撤回 Variant→BSTR
    // 的解包，builtin_fixup 用它把 callee 换成收槽的那枚出口 (`vb6_StrPtr` → `vb6_StrPtrVar`)。
    // 为什么不并进上面那张按位号答档的表: `vb6_StrPtr(` 在语料里 1720 次调用有 1478 次交的是
    // **普通 String 变量** (§B180 的普查) ⇒ 无条件按 callee+位号答 `vb6_VARIANT` 会把那 1679 处
    // 打成 BSTR 进 vb6_VARIANT 形参 = C2440；这一问必须**看实参**。
    // 只认 AST 那一半 (`isDefinitelyVariantExpr`)：文本那一半 (`cExprIsVariant`) 今天还含
    // 「裸 COM 结果」一类形状，那些形状下的解包是 Fix 113c 的活，没量过就不撤。
    bool builtinWantsRawSlotFromVariant(const std::string& callee, size_t argc, size_t pos,
                                        Expr& actual) const;

    // 账 #305 §B147: 「这枚 C 表达式是不是整只 vb6_VARIANT 槽」的 **AST 那一半** ——
    // 与上面 cExprIsVariant (文本前缀表) 合起来回答同一个问句。为什么必须分两头供出：
    // 类型 oracle 手上只有 AST (它先于发码), 而发码改道能吃两半。于是规矩是
    //   改道 = AST ∪ 文本,  oracle = AST —— 「oracle 答 Variant」⊆「改道必然交出真槽」。
    // 反方向的不一致 (oracle 说是槽、发码给的是裸标量) 实物 = §B147 那一族静默丢掉
    // 窄整型目标的取整与范围检查。定义见 cgen_util_type.cpp。
    bool variantOperandAST(const Expr* e) const;

    // <vbeclipse>: 与 cExprIsVariant 相对的一侧 —— C 表达式是否**已经是
    // vb6_SafeArray1D\* 载体** (Split/Filter/Array 等内置函数的 C 返回, 以及 _arr_N
    // 匿名临时量)。数组槽实参的 vb6_VariantToSafeArray1D 提取对这类表达式必须跳过,
    // 否则 C2440 (载体指针 → vb6_VARIANT)。见 cgen_util_type.cpp 的定义。
    bool cExprIsSafeArrayCarrier(const std::string& cExpr) const;

    // ============================================================
    // P1.2: 「Variant 槽」的三问命名接口
    // ============================================================
    // 只立接口, **不改任何调用点** (86 站替换属 P1.3), 所以产物逐字节不变:
    //   isVariantType(ast)       —— 这枚表达式的 **VB 类型**是不是 Variant (只吃 AST;
    //                              Variant() 数组的 VB 类型仍是 Variant, 故不排除数组);
    //   isVariantSlot(text,ast)  —— C 侧这段文本是不是**整只槽** (而不是槽的地址/指针)。
    //                              文本那一半 = cExprIsVariant 的既有判据, AST 那一半
    //                              = variantOperandAST (§B147: 改道 = AST ∪ 文本);
    //   isSafeArrayCarrier(text) —— 这段 C 是不是 vb6_SafeArray1D* 载体 (vb6_Split/Filter/
    //                              ArrayCreate 那一族 + _arr_N 匿名临时量)。
    // 等价性: cExprIsVariant(text) == isVariantSlot(text, nullptr),
    //         cExprIsSafeArrayCarrier(text) == isSafeArrayCarrier(text) ——
    // 旧名只是既有站点的投影, 判据各只有一份 (定义见 cgen_util_type.cpp)。
    bool isVariantType(const Expr* e) const;
    bool isVariantSlot(const std::string& text, const Expr* ast) const;
    // 账 042: COM 接收者位置的 Variant 槽 → 对象指针。
    // `(*rs)` / `rs` / `me->x` 是整只 vb6_VARIANT, 而 vb6_ComGetObjectProp /
    // ComCallObject / ComGetProp / ComCall 收的是 IDispatch* (void*) —— 直接发就是
    // C2172「实参不是指针」(filterList 的 `rs.Fields.Count` / `rs.EOF` 整条链)。
    // 答非空 = 要套的 `vb6_VariantToObjectVal(...)` 整串; 原样返回 = 不动。
    std::string variantReceiverToObject(const std::string& objExpr) const;
    // 账 #305 §B219 (第七十一刀): 「这发 Len/Trim/LTrim/RTrim/UCase/LCase 要不要改道到
    // 变体位」的唯一判据 —— 发码站 (cgen_expr_call_arg_variant.inc) 与类型 oracle
    // (inferExprTypeImpl 的 IndexOrCallExpr 分支) **共用**同一条: 两边要么同时改道、要么
    // 同时不改。不同步的代价是 C2440 或静默错值 (账 §B147 那条方向性教训)。
    // 答非空 = 该发的 C 名 (vb6_LenV 等); 空 = 不改道。
    std::string nullFamilyVExitCName(const IndexOrCallExpr& call) const;
    // §11.262 (第二百八十刀): `Like` 的操作数里「可能是 Null」的那一枚。
    //   真机 P296: A1/A2/A3 三形 `Null/0`；A6/A7 落条件位当假、A5 落 Boolean 目标报 94、
    //   A8 的 `Not (...)` 仍是 Null。判据只这一处，发码站 (cgen_expr_binary.cpp 的 Like 那一支)
    //   与类型 oracle (inferExprType 的 BinaryExpr 分支) 共用 —— 两边不同步就是 C2440 或静默错值。
    bool likeOperandMayNull(const Expr* e) const;
    bool isSafeArrayCarrier(const std::string& text) const;

    // <vbeclipse>: 装箱权威用它判断"这个 C 表达式顶层已经是 vb6_VARIANT 了"。
    // 必须结构化判 (顶层 vb6_Variant* 且不是 vb6_VariantTo*), 不能靠 ctor 名字清单 ——
    // 清单漏一枚 (vb6_VariantByte / 新增的 VariantSingle / VariantDate) 就会把
    // 已是 VARIANT 的表达式再按 VB 类型装一层, 换来 C2440 + C2198。
    bool cExprIsVariantCarrier(const std::string& cExpr) const;
    // 账 #305 §B150 (第四十刀): 「这枚晚绑定槽的第 N 维元素」以前在四个发射点各抄一遍,
    //   而每一遍都只吃 positional[0] —— v(1,2) 发成 vb6_VariantArrayGet(&v, 1), 第二枚下标
    //   整块丢掉 (实测读回空), 可同一枚槽的 UBound(v,2) 却按 ND 问 ⇒ 同一个决定说了两遍漏了一遍。
    //   秩数 = 实参个数, 这一问只在这里答: 一枚走一维出口, 两枚及以上走 GetND。
    std::string variantSlotElemRead(const std::string& slotArg,
                                    const std::vector<ExprPtr>& positional);
    //   写侧同一条: 已发出来的元素读改写成那一对写出口 (Get→Set / GetND→SetND,
    //   装箱后的值追加在参数表末尾 —— 两枚 ND 出口的形参顺序就是为这个改写定的)。
    bool variantSlotAssignLine(const std::string& target, const std::string& boxedValue,
                               std::string& outLine) const;
    //   认文本那一问也收成一处: 「这串已发出的 C 是不是槽元素读」原先由六处各写一遍字符串
    //   比较, 抄的还是两种前缀 —— 带括号的 "vb6_VariantArrayGet(" (四处) 与
    //   不带括号的 "vb6_VariantArrayGet" (两处)。本刀新增多维那枚名之后, 带括号那四处
    //   对 ND 一律答 false: VarPtr 那一路退成 C2440, Set 那一路退成整条赋值被丢掉 (静默)。
    bool isVariantSlotElemRead(const std::string& text) const;
    // 「这段 C 表达式已是一整枚 vb6_VARIANT 值」—— 只给装箱站用（含 CVar 宏出口）
    bool isVariantValueText(const std::string& text) const;
    //   取址改写 (As Any ByRef 实参 / VarPtr(...)) —— 读、取址、写三枚名的参数形态同形
    //   (槽 [, 秩数] , 下标...), 所以改写只是换函数名。空串 = 这串文本不是槽元素读。
    std::string variantSlotElemAddrRead(const std::string& text) const;

    // <vbeclipse>: 只有声明名（没有 AST 类型引用）时的 C 类型入口 —— 合成一次
    // SimpleTypeRef 走 mapTypeRef, 不复制那份映射。dll/COM 入口的 extern 原型用它，
    // 以便工程类形参与类模块的定义给出同一个类型。详见 cgen_base_type.cpp 定义处注释。
    std::string cTypeForDeclaredTypeName(const std::string& name);
    // <vbeclipse> <VBFlexGridDemo>: 与 cTypeForDeclaredTypeName 平行的一条判据 ——
    // 专问"这个形参槽是不是类型化 COM 接口 (vb6_ComIface_X*)"，走全局 symTab_.lookup
    // 绕开当前模块作用域 (mapTypeRef 的截短名只看当前模块，TLB 注入的接口挂在
    // 全局，caller 侧就查不到 → 兜底 void*)。空串 = 不是接口槽。
    std::string cParamTypedComIfaceCType(const ParameterInfo& p);

    // <vbeclipse>: 该形参槽在 **C 侧**是否收工程类/接口的**实例指针**。是 → 返回那个
    // 指针类型 (mapTypeRef 的原样结果, 不含 ByRef 的再取址)；否 → 空串。
    // 为什么单独立一条：`Sub Wire(ByVal h As DemoShape)` 这种形参在符号表里 p.type 就是
    // Vb6Type::Variant（类名只留在 p.typeRefName），于是全代码库那句
    // `calleeParams[i].type == Vb6Type::Variant` 会把它当 Variant 槽 —— 调用点装箱成
    // vb6_VARIANT、类模块的定义却是 vb6_cls_DemoShape* ⇒ C2440。所有"这个槽要不要装箱"
    // 的判断都必须再过这一道，否则原型和调用点各按各的理解写（本条就是那次分叉的收口）。
    // 只认 vb6_cls_ / vb6_ivref_ 两档：legacy 接口的 vb6_iface_<I>（非指针）和 COM 的
    // vb6_ComIface_X* 一律返回空串 = 维持本改动之前的行为，不在这里顺手扩大。
    std::string cParamClassPtrType(const ParameterInfo& p);
    // 账 #305 §B219 (第二百二十刀): 这一枚形参的**入站声明档** —— 「服务端该把递进来的 VARIANT
    // 换算成哪一档，好让上面那条读臂取到的联合体成员就是答案」。交回 VARTYPE 的 C 字面量
    // (`VT_I4`/`VT_R8`/`VT_BSTR`/`VT_DISPATCH`) 或 `VB6_ARGVT_SKIP`(= 这一格本刀不问)。
    // 唯一一条规矩：**只认读臂已经证明取的是哪一格的那些档**。ByRef 那一臂交的是格子的**地址**
    // (换算等于把写回丢掉，要的是另一座桥)、Variant/数组那一臂交的是整槽(§B159/§B160 的主人)、
    // 兜底那一臂(枚举/UDT/Date/Currency/Decimal/LongPtr/…)的 C 存储还没量过 ⇒ 一律 SKIP，
    // 猜一档就是再造第二套口径。判据按读臂同一串 if-链抄在**这一处**，别处不许再数一遍。
    std::string cDispatchArgVt(const ParameterInfo& p);
    // 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): cParamClassPtrType 交回来的那个 C 类型名
    // 装的是**视图薄指针**还是工程类实例 —— 前缀名单只住在上面那位主人出生的那份文件里,
    // 站点与所有权主人都不许再抄一遍视图那一档的前缀 (check_iface_view_authority ③ 钉的就是这张名单)。
    bool clsPtrIsViewSlot(const std::string& clsPtr) const;
    // 账 #305 第二百零四刀: 上面那一问的**带名字**那一档 —— 「这一档 C 类型是哪张接口的视图
    // 薄指针」(交回 `vb6_ivref_<I>` 里那个已 cIdent 过的名, 认不出 = 空串)。与 `legacyIfaceNameOfCType`
    // 同形；前缀知识照旧只住 cgen_base_type.cpp，站点再写一遍 `substr(10, find('*', 10))`
    // 就是把「谁认得 vb6_ivref_」这张名单扩大。
    std::string ivrefNameOfCType(const std::string& cType) const;
    // 账 #305 第一百七十二刀 站B: 上面那位主人**不认**的那一档 —— legacy 接口的 `vb6_iface_<I>`
    // 值结构形参槽 (交回 VB 声明名, 认不出 = 空串)。与 clsPtrIsViewSlot 同住 cgen_base_type.cpp,
    // `vb6_iface_` 这串前缀别处不许再抄 (哨兵 check_legacy_view_arg_owners V1 钉的就是这一处)。
    std::string cParamLegacyIfaceSlotName(const ParameterInfo& p);
    // 账 #305 第一百八十八刀: 返回槽那两问 —— ① 这一档返回类型是不是值聚合 (`vb6_type_` ∪
    // `vb6_iface_` ⇒ 零初始化必须 `{0}`, 不许 `= 0`); ② 是视图的话交回接口名 (否则空串,
    // 调用方据此把返回槽登进 knownIfaceVars_)。前缀比较只住 cgen_base_type.cpp。
    bool cTypeIsValueAggregate(const std::string& cType);
    std::string legacyIfaceNameOfCType(const std::string& cType);
    // 账 #305 第一百八十九刀: 表达式接收者的按值适配器名 (铸 + 问同一出口)。
    std::string legacyIfaceSlotCallFn(const std::string& ifaceName, const std::string& field) const;
    // 账 #305 §B218 第一百四十刀: 「这枚目标表达式是不是可寻址的数组元素槽」= VB6_SA_AT 那一形，
    // 交回元素 C 档 (认不出 = 空串)。与上面那位前缀主人同住 cgen_base_type.cpp。
    std::string classArraySlotElemType(const std::string& target);
    // 账 #305 §B218 (甲) 腿⑤ 第一百四十刀: 「mapTypeRef 这一档是不是本工程类的指针」= 出厂那一站
    // 两档 (标量字段 / 数组元素) 共用的那一问；交回 `vb6_cls_<类>` (认不出 = 空串)。
    std::string projectClsStructOfCType(const std::string& cType);
    // 账 #305 §B218 (甲) 形A (第一百四十四刀): 出参槽那一格的两问 —— 「`(*名)` 里的名是不是本过程
    // 声明过的工程类形参 (交回类名)」与「这一枚实参**持有**它交出去的那一枚引用吗 (才许直传地址)」。
    // 两位主人同住 cgen_base_type.cpp；两站 (覆写 / 置空) 与调用侧都只问这两句，不许各抄一遍。
    std::string classOfProjectRefOutSlot(const std::string& target);
    bool argHoldsProjectRefInOwnSlot(const std::string& ident, const std::string& clsPtr);
    // 账 #305 §B218 (甲) 腿⑤ 第三格 (第一百四十六刀): 「这一枚**数组变量**握着的元素是不是工程类
    // 实例」= 载体销毁那一族 (`Erase` / `ReDim` 不带 Preserve) 唯一的那一问，交回 `vb6_cls_<类>`
    // (认不出 = 空串 = 维持今天的裸销毁)。三道闸 (只认裸名 / 得是本工程类 / 形状) 一道不能少，
    // 与上面几位主人同住 cgen_base_type.cpp；站点只调 emitClassArrayElemHandback，不许自己查表。
    std::string classOfArrayCarrier(const std::string& name);
    // 账 #305 §B218 (甲) 腿⑤ 第五格 (第一百四十九刀): 「这一枚载体是多维的吗」= 销毁那一族挑
    // 一维/多维出口用的唯一一问，只许 emitClassArrayElemHandback 那一处主人问，站点不许自己判。
    bool carrierIsMultidim(const std::string& name);

    // <vbeclipse>: 该名字是否为本工程的某个类/窗体模块 (它的 prop_let_/成员函数真会被发出)。
    // 与 cParamClassPtrType 同一口径, 见 cgen_base_type.cpp 定义处注释。凡是要"按类实例
    // 发码"的地方都该先过这一道 —— RTL/typelib 里同名的"类"没有那份定义。
    bool isProjectClassName(const std::string& name);

    // <vbeclipse>: 配套 cParamClassPtrType 的**交付**侧：实参要放进那个类槽时该怎么发。
    // clsPtr 为空 (= 不是类槽) 时原样返回，所以调用点写成 argVal = deliverToClassSlot(...)
    // 是不分支的一句，不必每个站点各写一遍"是类槽就跳过装箱"。
    // 账 #305 第二百零四刀补第三个入参 = **实参那棵 AST**：槽装的是视图薄指针时，交付侧
    // 必须知道右值是不是一枚自己交出引用的实例 (`New <类>`) 才铸视图。站点没有 AST 可交
    // (= 缺省 nullptr) 时这一臂压根不成立 ⇒ 发码与今天一字相同，本刀只放开两位有 AST 的读者。
    std::string deliverToClassSlot(const std::string& clsPtr, const std::string& argVal,
                                   const ASTNode* actual = nullptr) const;

    // 账 #305 §B187 第四腿: 与 cParamClassPtrType 对称的另一档 —— 形参声明的是**泛对象槽**
    // (VB 写 `As Object`, C 侧是 void* 里装 IDispatch*) 时返回 "void*", 其余返回空串。
    // 判据与那边同一条纪律: 只问定义侧那份映射 (cTypeForDeclaredTypeName → mapTypeRef),
    // 不拿 p.type 当第二判据 (rev13 那条教训在这一族里一字不改地适用)。名字也要问 =
    // 只认 Object 关键字本身: `As IPictureDisp` / typelib 里的 coclass 名同样映射成 void*,
    // 但那一档要的是**接口指针**, 塞一枚 IDispatch 包装器反而是另一种坏指针, 不在本腿范围。
    std::string cParamLateSlotType(const ParameterInfo& p);

    // 账 #305 §B187 第五腿: ByRef 泛对象形参那一座桥 —— 调用前就地装箱、调用后剥回。
    // 判据、所有权与两条负条件全在定义处 (cgen_base_type.cpp)。站点只有把实参按
    // `&<名字>` 交付那一支能调它 (实参必须自己拥有存储，否则写回没处落)，两处
    // (位置实参 / 命名实参) 同问这一句，别处不许再抄一份。
    bool bridgeByRefLateSlotArg(const ParameterInfo& p, const std::string& slot,
                                const ASTNode* actualAst);

    // 账 #305 §B187 装箱腿的**唯一发码处**: 把一枚工程类实例交给泛对象槽 (void* 里该装
    // IDispatch*) 时换成借用型包装器。三处站点都问它 = Set 那一站 (目标槽) + 位置实参
    // 那一站 + 命名实参那一站 (形参槽) —— 条件不齐时原样返回, 所以站点写成一句不分支
    // (与 deliverToClassSlot 同形)。
    std::string boxIntoLateSlot(const std::string& argVal, const ASTNode* argAst) const;

    // <vbeclipse> rev7: 配套 deliverToClassSlot 的**落临时**侧名生成器。ByRef 类形参
    // 收到右值实参时必须先落局部再取址 (&(右值) = C2102)。名里只保留标识符字符
    // (`vb6_ivref_IScheme*` 截断会带 '*'), 详见 cgen_base_type.cpp 定义处。
    std::string classSlotTempName(const std::string& clsPtr, int idx) const;

    // Fix 038b: 运行时函数参数 C 类型查找表 — 当 calleeParams 为空 (运行时/内置函数)
    // 时, 通过函数名和参数索引查找期望的 C 类型. 返回空字符串表示未知.
    // 用于在函数调用参数生成时插入类型转换 (VARIANT→具体, 具体→VARIANT).
    static std::string getRuntimeParamCType(const std::string& funcName, size_t paramIdx);

    // §11.265 (第二百八十三刀): 「串实参交进**数值**形参」的唯一折算站。
    // 两位主人共用: ① 工程内过程 (Fix 431); ② 内置函数的数值槽 (本刀)。
    // 返回 true = 已改写 argVal; allowDate=false 时 Date 档不动 (日期位另有 §B207 那一站)。
    bool stringArgToNumericBridge(Vb6Type formal, std::string& argVal, bool allowDate) const;

    // ---- AST辅助 ----
    // 检测语句列表中是否包含GoSubStmt
    bool hasGoSubInStmts(StmtList& stmts) const;
    // P12.3: 检测语句列表中是否包含OnErrorStmt
    bool hasOnErrorInStmts(StmtList& stmts) const;
    // P14.1.2: 检测语句列表中是否包含Resume/Resume Next
    bool hasResumeInStmts(StmtList& stmts) const;
    // 账 #305 §11.119 (第一百三十九刀): 活载体名册的槽数上界 (= 过程体里 With 语句条数, 递归)。
    int countWithStmts(StmtList& stmts) const;
    // §11.116 五 (第一百四十一刀): 标签 → With 层深 (见 cgen_util_scan.cpp 里的实现)。
    void collectLabelWithDepth(StmtList& stmts, int depth,
                               std::unordered_map<std::string, int>& out);
    // Bug #1 fix (082h): 预扫描语句中的UBound/LBound(arr,N>1)收集ND数组名
    void scanNDArraysInStmts(StmtList& stmts);
    void scanNDArraysInExpr(Expr& expr);

    // Fix 086: 局部声明过程级作用域提升
    // VB6 的 Dim/Const 是过程级作用域 (块内 Dim 在块外仍可见), 而 C 块作用域
    // 会造成 "分支内 Dim, 另一分支使用" 时 C2065 未声明标识符. 过程体发射前
    // 预扫描收集所有可提升的 LocalDeclStmt (非数组标量/动态数组指针/Const),
    // 在函数序言处统一声明, 原位置的 visit 跳过.
    void hoistLocalDecls(StmtList& body);
    // 「把这枚嵌在块里的定长/多维载体的声明提到序言」那一小步 = 发那一行 + 写名单。
    void hoistFixedArrayDeclToPrelude(const VariableDecl& var);
    void collectLocalDeclStmts(const StmtList& stmts, std::vector<LocalDeclStmt*>& out);
    // 已提升的声明节点集合 (按指针, 每过程清空)
    std::set<const ASTNode*> hoistedLocalDeclSet_;
    // Fix 086: 工程内窗体模块名集合 (小写), driver预扫描填充
    std::unordered_set<std::string> knownFormModuleNames_;
    // 账 #b848 (KafraDesk 簇 A1): 已加载 typelib 的库名/模块名 (小写), driver 下发。
    //   VB6 里 `WinSubHook.MSG_BEFORE` 的 `WinSubHook` 是类型库限定名; C3 此前把它当
    //   "模块名" 兜底拼成未声明的 `vb6_WinSubHook_MSG_BEFORE`。有此集合 → 成员按已登记的
    //   裸枚举/常量符号折值。空集 = 不激活 (既有工程零漂移)。
    std::unordered_set<std::string> knownTypelibLibNames_;
    // 账 #b851 (KafraDesk 簇 D/A3): 本模块调用到的 typelib [dllimport] DI 桩 extern 原型
    //   (target 名 → 原型行), 发码期按需登记, epilogue 统一注入本模块头最后一个 #endif 前。
    std::unordered_map<std::string, std::string> typelibDiProtos_;
    // 账 §56.48: 工程内用户控件 (.ctl) 模块名 (小写) —— 发码侧那一问
    // 「这个 WithEvents 的源类是不是 UC」的唯一来源 (名单由驱动下发, 见 collectControlModuleNames)。
    std::unordered_set<std::string> knownControlModuleNames_;
    // 账 #305 第三百三十一刀: As <窗体类型> 的变量 (小写变量名 → 窗体名, 原大小写)。
    // `Public fMainForm As frmMain` 这类跨模块窗体引用变量 —— C3 单实例模型下
    // 即窗体默认实例, 成员访问/裸值引用改道 form_builtin 的外部窗体支。
    std::unordered_map<std::string, std::string> knownFormTypeVars_;
    // Fix 086: For方向拆分的循环体副本索引 —— 与 forSplitLabelStack_ 同深度的栈
    // (0=首份, 1=第二份). Fix 092b: 原来是**单值** int, 嵌套拆分时内层把外层的副本
    // 位覆盖掉 (内层收尾又清零) ⇒ 同一标签在「外层第二份 × 内层第一份」与
    // 「外层第一份 × 内层第二份」都发 _d2 (C2045 label redefined), 外层循环体里
    // 内层 For 之后的标签更是两份都不带后缀 (同样 C2045)。
    std::vector<int> splitCopyStack_;
    // Fix 090o: For方向拆分期间各被拆 body 内定义的标签名栈 (嵌套层)。
    // GoTo 目标若定义在(某个被拆的) For body 内 → 第二份副本 goto 须加 _dN 后缀与
    // 副本内 LabelStmt 配对; 若目标在 body 外 (函数级出口标签如 QH/EH/ErrHandler,
    // VB6: GoTo 跳出循环到过程尾) 只在过程尾定义一份 → 盲目加后缀会 C2094 标签未定义。
    std::vector<std::unordered_set<std::string>> forSplitLabelStack_;
    // Fix 092b: 副本后缀的唯一出口 (Label 定义与 GoTo 引用共用), 见 cgen_jumps.cpp。
    std::string forSplitLabelSuffix(const std::string& labelLower) const;
    void collectForBodyLabels(const StmtList& stmts, std::unordered_set<std::string>& out);
    // Fix 090m/090p: ReDim/Erase 目标是 Variant 数组判定 (顶层 As Variant 变量 /
    // UDT 的 As Variant 字段如 (*uFile).BufferArray)
    bool isVariantArrayTarget(const std::string& name);
    // Fix 086: 各模块 Public 常量表 (driver预扫描填充, 本体归driver所有)
    const std::unordered_map<std::string,
        std::unordered_map<std::string, long long>>* modulePublicConsts_ = nullptr;

    // Fix 093b: 跨模块同名模块级变量集合(小写), 本体归 driver 所有
    const std::unordered_set<std::string>* staticModuleVarNames_ = nullptr;

    // 富贵竹 FIX-004 (账 #610 第340刀): 跨模块同名模块级变量集合(小写, **不分 access**),
    // 本体归 driver 所有。命中且本模块的副本非 Public 时, 定义改用影子名并补一条
    // #define 宏把本模块全部裸名引用换绑到自家副本 (VB6「模块内 Dim 遮蔽全局」语义),
    // 同时避开本 TU include 进来的 extern 声明与自家 static 定义的 C2370/C2369。
    const std::unordered_set<std::string>* shadowModuleVarNames_ = nullptr;

    // Fix 093b: WithEvents 事件包装函数名 (带模块前缀).
    // 不同模块里的同名 WithEvents 变量 (如各处的 m_ListenSocket / m_socket) 会生成
    // 同名包装函数 → LNK2005; 包装函数只在本模块内使用 (sink 是 Set 处的函数内
    // static 局部变量), 带模块前缀即可彻底消除撞名, 且不改变链接属性.
    std::string evtWrapperName(const std::string& varLower, const std::string& evtName) const {
        return "vb6_evt_wrap_" + cIdent(moduleName_) + "_" + varLower + "_" + cIdent(evtName);
    }
    // Fix 093b: COM 源接口事件包装函数名 (带模块前缀, 同上)
    std::string comEvtWrapperName(const std::string& varLower, const std::string& evtName) const {
        return "vb6_com_evt_" + cIdent(moduleName_) + "_" + varLower + "_" + cIdent(evtName);
    }

    // ---- COM辅助 (P6.2) ----
    // 推断COM参数的封装函数: 根据表达式类型选择vb6_ComPackBSTR/Int/Double/Object
    std::string comPackExpr(Expr& expr);

    // 账 #305 §B224 第二半 (第二百三十九刀): 「这枚实参该不该按引用发」(空 = 按值)。
    // 口径见实现处注释: 简单 lvalue + 数值/布尔五档, 按 C 存储宽度选 VT_BYREF|<型>。
    // allowVariantRef: 富贵竹 FIX-011 (账 #610 第341刀) —— 只在早绑定已知签名且
    // 该形参非 ByVal 的调用点开启; 晚绑定无签名一路保持按值 (保守, 不把入参变可写)。
    // packFn: 账 #305 §11.144 (第一百六十二刀) —— 调用点已经把这块实参的打包器算出来了，
    // 成员访问那一形只能靠它说话（发射文本里只有字段名、没有型）。
    std::string comByRefArgExpr(Expr& expr, const std::string& argText,
                                bool allowVariantRef = false);
    // 账 #305 §11.147/§11.148: 「属性读当 ByRef 实参」的读-改-写 —— 唯一一位主人。
    // 成立就往两条登记道里写 (addPending = 调用前拷临时量 / addPostLine = 调用后经 Let 写回)，
    // 交回临时量名与属性型；不成立交回 false，调用点维持原形。
    // 晚绑定实参 (comByRefArgExpr) 与早绑定实参 (复合字面量那一族) 问同一句。
    bool comPropReadWriteArg(Expr& expr, const std::string& argText,
                             Vb6Type& outVt, std::string& outVar,
                             const std::string& wantCType = std::string(),
                             Vb6Type wantVt = Vb6Type::Unknown);
    // 账 #305 §11.156 (第一百七十三刀): 形参的**声明档**也递进来 —— `int16_t` 盖着
    // Integer 与 Boolean (CStr 结果一个 "12" 一个 "True")、`double` 盖着 Date 与 Currency。
    // 晚绑定调用点答 Unknown ⇒ 那一格不开 (本刀只接早绑定)。
    // 账 #305 §11.145 (第一百六十三刀): 「这枚 VB 型该按哪个 *Ref 打包器发」(空 = 没有那档，按值)。
    // 裸标识符 / 数组元素 / 类字段 三处共用它 —— 配对表只住 cgen_util_com.cpp 一处。
    std::string comByRefPackFnForVbType(Vb6Type vt) const;

    // 账 #256: 「这枚裸控件名会不会被折成默认属性读数、折出来是什么 VB 型」只此一处回答。
    // 两个消费点共用它：标识符发码那条路拿 readFn/prop/ctrlType 去发 `readFn(句柄)`，
    // 晚绑定实参的打包档只问 valueType。以前打包档只听 inferExprType —— 它对控件名答
    // Object ⇒ `vb6_ComPackObject(vb6_GetControlText(...))`：里面是一枚 BSTR，外面按
    // IDispatch 装进 VT_DISPATCH，栈上 VARIANT 收尾无条件 Release ⇒ 按 BSTR 头几字节解
    // vtable = 0xC0000005（实测 `coll.Add txtA, "k1"`，探针 .build/p256）。
    // folds=false 的情形：名字不是窗体控件 / 该控件没有默认属性 / 没有对应读函数 /
    // 当前处在**抑制默认属性**的上下文（With 块、对象形参那一档）—— 旗标只有一个，
    // 所以发码与打包不会各说一遍。
    struct CtrlDefaultProp {
        bool folds = false;
        bool isWithEvents = false;             // 折的是 WithEvents 控件变量（接收者 = 变量名）
        FrmControlType ctrlType = FrmControlType::Form;
        const char* prop = nullptr;            // "Text" / "Caption" / "Value" / ...
        std::string readFn;                    // vb6_GetControlText / vb6_GetCheckValue / ...
        Vb6Type valueType = Vb6Type::Unknown;  // 折出来那个值的 VB 型（打包档问的就是它）
        // 账 §42: 工程内 UserControl 子控件的默认成员（`.ctl` 里 `Attribute <Prop>.VB_UserMemId = 0`）。
        // 这条路的属性名是**运行时读出来的**，不是上面那张内置表的静态字面量，故单独一格；
        // 非空时优先于 prop（prop 对这条路是 nullptr）。
        std::string propName;
        std::string castTo;                    // 值收口前缀（Single ⇒ "(float)"），空 = 直发
        std::string readArgTail;               // 读数实参尾（UC 的 COM getter 要 `, L"<Prop>"`），空 = 只交句柄
        bool isUcDefault = false;              // 走 COM 读写（vb6_ComGet*Prop / vb6_ComSetProp）
        std::string propText() const {
            return propName.empty() ? std::string(prop ? prop : "") : propName;
        }
    };
    CtrlDefaultProp ctrlDefaultPropOf(const std::string& lower) const;
    // 账 §56.59: 从一枚**控件描述**（可以是别的窗体的控件）问默认成员 —— 与
    // ctrlDefaultPropOf 共用同一段判定/读数表，只是接收者不是本模块的裸控件名。
    CtrlDefaultProp ctrlDefaultPropForSpec(FrmControlType ctrlType,
                                           const std::string& ctrlTypeName) const;
    // 跨窗体 / Me 窗体控件数组元素 → 默认成员。folds=false = 不是控件数组或无可折成员。
    CtrlDefaultProp ctrlArrayElemDefaultProp(const std::string& formName,
                                             const std::string& ctrlName) const;
    // 把 `Form` / `Me` / `As <窗体>` 变量解析成窗体名；空 = 不是窗体引用。
    std::string formNameOfRefExpr(const Expr& e) const;

    // 账 §42 续（F1 控件数组元素）: UC 默认成员的**读数表达式** —— 接收者由调用方给
    // （裸名 = 句柄，控件数组元素 = vb6_CtrlArr_GetAt(...)）；折不折、属性名、收口前缀
    // 都只问 ctrlDefaultPropOf。空串 = 不折（含 suppressDefaultProp_ 的对象上下文）。
    std::string ctrlDefaultReadExpr(const std::string& lower, const std::string& recvExpr) const;
    // 同一条出口的写腿：`vb6_ComSetProp(接收者, L"<默认成员>", 打包(右值))`。
    // 返回 false = 这一枚不是工程内 UC 的默认成员（调用方保持原路）。
    bool emitUcDefaultPropLet(const CtrlDefaultProp& fold, const std::string& recvExpr,
                              Expr& valueExpr);

    // Vb6Type → 打包函数名。comPackExpr 的类型分支与上面那条折叠共用这一张映射；
    // 空串 = 这一型在这里答不了，交回调用方兜底（不擅自换默认档）。
    static std::string comPackFnForVbType(Vb6Type vt);
    // 「一枚**折成默认属性读数**的值该按哪一档装箱」—— 唯一那一问 (账 #256 / 第五十六刀补)。
    // 答案取上面那张配对表, 再过一道「折叠值只认这六档」的闸; 两处消费点 =
    // comPackExpr 的「裸控件名折默认属性」那一支 + 工程内 UC 默认属性的写那一腿
    // (emitUcDefaultPropLet) ⇒ 同一枚型在两站不可能给出两个打包器名。空串 = 这一档答不了。
    static std::string comPackFnForDefaultPropType(Vb6Type vt);
    // 反向那一问（账 #305 第一百八十一刀）：**这枚打包器吃哪一型**。与正向同一张表
    // (kComPackTiers) 扫出来，不在别处抄第二份。false = 这一族没有单一对应，调用方交回原路。
    // Integer 与 Long 正向同答 ComPackInt ⇒ 反向按表序只回 Long（那枚 RTL 原型收的就是 int32_t）。
    static bool comVbTypeForPackFn(const std::string& packFn, Vb6Type& out);

    // Fix 177b: 创建 coclass 实例的表达式 (New / Dim As New 自动实例化共用).
    // 默认 vb6_NewObject(L"<ProgID>") — 运行期按 ProgID 走 CoCreateInstance.
    // 但若该 coclass 被本工程的同名类模块遮蔽 (Symbol::comProjectImplClass 非空,
    // 如 VBMAN.vbp 的 Class=Dictionary vs Microsoft Scripting Runtime 的
    // Scripting.Dictionary), ProgID 仍解析到引用库的实现 → 拿到的对象缺少工程类
    // 自有成员 → DISP_E_MEMBERNOTFOUND. 此时改为直接创建工程类实例, 再经
    // vb6_ComPackVB6InstanceRaw 包装成真 IDispatch (与 ExeComBridge 03 同一通路).
    std::string comNewExprFor(const Symbol* comSym) const;

    // C30-9: `As New <COM 类>` 的建对象表达式（优先级：工程类实现 > coclass CLSID > ProgID）。
    // 为什么要中间那一档：实测本机 32 位视图里 `ADODB.Connection(.6.0)` / `ADODB.Recordset`
    // 的 **ProgID 压根没注册**，只有 CLSID 与 msado15.dll；VB6 因为拿 typelib 的 CLSID
    // 直接 CoCreateInstance 所以能登，我方按 ProgID 查 ⇒ CLSIDFromProgID 失败
    // ⇒ 未处理错误 #340（探针 loginprobe 实测 rc=340）⇒ conn 恒 NULL。
    std::string comNewObjectExpr(const Symbol* comSym) const;

    // P25: 解析COM标记为类型化属性取值, 用于COM调用参数打包
    // 当isComMarker_为true时调用, 根据packFnHint选择ComGetObjectProp/GetIntProp/GetStringProp等
    // packFnHint: comPackExpr返回的封装函数名, 用于推断所需属性类型
    std::string resolveComMarkerForPack(const std::string& packFnHint);

    // 解析COM标记为C值表达式 (属性读取语义)
    // 当isComMarker_为true时调用, 生成vb6_ComGetProp+Unpack, 并清除标记
    // unresolvedType: 期望的解封类型, 默认为BSTR (最通用)
    std::string resolveComValue(const std::string& unresolvedType = "BSTR");

    // 账 #260: **写侧值位**上消费 COM 标记的唯一一处 —— `emitExpr(右值)` 之后如果右值整枚
    // 就是 `对象.成员`，成员名还挂在 comMemberName_ 上、lastExpr_ 停在对象本体；不消费就
    // 整段丢失（`With w : .Count = d.Count` 发成 `vb6_ComSetProp(w, L"Count",
    // vb6_ComPackValue(d))`）。解封类型按 packer 反推，这张映射只许住在这个函数里
    // （Fix 110i / P25b 原先各抄一份，其中一份还漏了 Integer 那一档）。
    std::string comMarkerValueForWrite(const std::string& packFn,
                                       const std::string& valExpr);

    // Fix <vbeclipse> 2026-10-12: **写侧值位**上「右值整枚就是 COM 调用结果」的唯一收口。
    // `vb6_ComCall` / `vb6_ComCallByDispid` / `vb6_ComGetProp` 的返回契约是
    // **一枚堆 VARIANT\***（vb6com_invoke.c 里 `return (void*)result` / `(void*)eres`），
    // 不是对象也不是标量。要 Variant 的打包器必须先经 `vb6_VariantFromComResult`
    // 拆成 `vb6_VARIANT` 值 —— 否则 `vb6_ComPackValue(void*)` 的 `_Generic` 会落到
    // `vb6_VariantObject(void*)`，把**堆 VARIANT 当 IDispatch** 去 AddRef（拿它的 `vt`
    // 字段当 vtable）⇒ AV。判据前缀与 `resolveComMarkerForPack` 同源，只接管
    // ComPackValue / ComPackVariant 两档；标量档由 packArgValue 管，这里不动。
    std::string comUnpackForPack(const std::string& packFn,
                                 const std::string& valExpr) const;

    // 账 #305 第49刀: COM SetProp 值位「已装箱 VARIANT × 要裸标量的打包器」这一格的窄守卫,
    // 与 packArgValue (§B147 的 1849 格) 谓词与改写**逐字同源**, 只处理这一格、其余原样返回
    // `packFn(valExpr)`。起因: visit(UnaryExpr) 的 Boolean/Byte 臂把 `-bValue` 按 VB6 语义发成
    // 整只 vb6_VariantInt(...)（Integer 装箱，U01/U07），而 comPackExpr 按 inferExprType(Boolean)
    // 选了 vb6_ComPackBool（收 int32）⇒ `vb6_ComPackBool(vb6_VariantInt(...))` = C2440 双重打包
    // （真语料 VBWebView2 的 30 枚 Property Let 转发器 `m_oSettings.X = -bValue` / `oArgs.Cancel = -bCancel`）。
    // 整只 VARIANT 原样交给 vb6_ComPackValue（其 _Generic 自带 vb6_VARIANT→identity 档），与实参位
    // 同一口径，不在编译期替运行期再选数值档。刻意**不**整体改走 packArgValue: 它会连带改
    // ComPackObject/borrowed-instance 等形态, 波及其它今天编得过、且此刻走 `packFn(valExpr)` 的 SetProp。
    std::string comPackScalarVsVariant(const std::string& packFn,
                                       const std::string& valExpr) const;

    // Fix 266: 「打包器要标量、实参却是**无型** VARIANT」这一格的唯一收口。
    // comPackExpr 按 AST 推的型给出 typed 打包器 (ComPackDouble/Int/Bool/BSTR),
    // 而 marker 解析交回的是 vb6_VariantFromComResult(...) / vb6_VariantFromValue(...)
    // (一个 vb6_VARIANT 值) ⇒ `vb6_ComPackDouble(vb6_VARIANT)` = C2440
    // "无法从 vb6_VARIANT 转换为 double"。这里按打包器把 VARIANT 拆成对应标量
    // (RTL 的 vb6_VariantToXxx 那一族, 与 Fix 156-B 的提取链同源); 其余打包器
    // (ComPackValue / ComPackObject / ComPackVariant) 原样返回, 分毫不动。
    // 为什么要收成一处: 组装 `packFn(expr)` 的站点在 com_bind / callee_member /
    // callee_ident 三个片段里共 8 处, 只堵一处就等于没堵 (实测 Pager.c 2079/2080
    // 走的是另一个站点)。
    std::string packArgValue(const std::string& packFn, const std::string& expr,
                             const ASTNode* argAst = nullptr) const;

    // 账 #245/§B94: `Symbol::comMethods` 的**唯一读出口**。这张表以前在后端被读五遍
    // （四份文件），每份自己写一遍「按 mapType(returnType) 挑哪一条 vb6_Com*」，其中两处还把
    // 「类型未知」当成 BSTR 猜 —— 读表自此只住 comSigViewOf，档位选择只住下面两个函数。
    struct ComSigView {
        bool found = false;                  // 表里有没有这条成员（键 = 小写名）
        bool isGet = false;                  // 这条签名是不是确认的属性 getter
        std::string retCType;                // mapType(returnType)；未找到签名时为空串
        const Symbol::ComMethodSig* sig = nullptr;  // 签名本体（形参表等细节仍要问它）
    };
    ComSigView comSigViewOf(const Symbol* comSym, const std::string& memberName) const;

    // 通用纯 vtable 客户端调用：按 TypeLib 提取的 IID/slot/ABI 元数据发原生 vtable 调用。
    // 不按接口名/产品名特判；任何纯 vtable COM 接口都可走这条路径。
    bool isRawVtableSymbol(const Symbol* comSym) const;
    void ensureRawRecordType(const std::string& base);
    bool emitRawVtableGetterExpr(const Symbol* comSym, const std::string& objExpr,
                                 const std::string& memberName,
                                 const Symbol::ComMethodSig* tlbSig,
                                 std::string& resultExpr);
    bool emitRawVtableCallExpr(const Symbol* comSym, const std::string& objExpr,
                               const std::string& memberName,
                               const Symbol::ComMethodSig* tlbSig,
                               const std::vector<Expr*>& args,
                               std::string& resultExpr);
    bool emitRawVtablePropPutStmt(const Symbol* comSym, const std::string& objExpr,
                                  const std::string& memberName,
                                  Expr& valueNode);

    // C30-11 后记: 「这枚 COM 成员的返回类型是不是 Boolean」—— 只问返回类型的那一粒，
    // 不把签名/形参交出去。**_这里也只是转调 comSigViewOf**（C4 口径：comMethods
    // 只许那一个出口读，静态普查 check_com_prop_type_authority.ps1 把这条钉死）。
    // inferExprType 那一站要它: 以前前期绑定的 Boolean 返回一律答 Variant ⇒ 装箱成
    // VT_I4(-1)、CStr 答 "-1"，而 VB6 是 Variant(Boolean)、答 "True"。
    bool comMemberReturnsBoolean(const Symbol* comSym, const std::string& memberName) const;

    // 属性 getter 的类型化解包表达式（哨兵 C3 的口径）：非确认的 getter ⇒ 返回空串，调用方
    // 保留自己的晚绑定路；类型未知 ⇒ 交回原生 VARIANT，绝不按上下文猜一档。
    std::string comGetterExpr(const ComSigView& sv, const std::string& objExpr,
                              const std::string& memberName) const;

    // 账 #305 §11.132（第一百五十一刀）：链读**接收者**那一枚临时引用。
    // `vb6_ComGetObjectProp(x, L"Child")` 交回的那一枚归调用方（§11.126），而被当接收者
    // 再递一层时没人放 ⇒ 每多一层链漏一枚，中间那枚对象永不 Terminate。
    // 这一段返回**可当接收者用**的表达式：是自有链读交回的那一枚 ⇒ 落成 `_rrvN` 并登记
    // 语句末收回（档 3）；其余（命名变量 / 视图结构体 / 宿主伪对象 / 控件 HWND ...）原样交回。
    // 判据与四道闸都写在定义上；**必须在所有 recognizer 都问过之后**才调 —— 提了名就把
    // 文本里的 `L"Tabs"` / `vb6_hwnd_X` 这些线索带走了。
    std::string hoistComRecvTemp(const std::string& objExpr);

    // 上面那一条的 switch 本体，**按返回类型**答（账 #305 #474: 站F 那位读者要问的就是这一问，
    // 第二处不许再抄一份档位表）。未知档 ⇒ 交回原生 VARIANT 那一发，与 comGetterExpr 同一答案。
    std::string comGetterExprForRetCType(const std::string& retCType, const std::string& objExpr,
                                         const std::string& memberName) const;

    // 带实参调用的类型化表达式；callArgs 已是 `obj, L"Name", (void*[]){…}, argc`。
    // 类型未知或表里没有这条签名 ⇒ 裸 vb6_ComCall（返回 void* 那一档）。
    std::string comTypedCallExpr(const ComSigView& sv, const std::string& callArgs) const;

    // Fix 092m: With 块类字段写的 COM 解包 hint — 按目标类字段的 VB 类型名
    // (Symbol::memberFieldTypes, 语义分析阶段填充 + driver 跨模块拷贝) 映射到
    // resolveComValue 期望的解封类型:
    //   String → "BSTR" / Long|Integer|Boolean|Byte → "Long" /
    //   Single|Double|Date|Currency → "Double" / Object → "Object" /
    //   Variant → "Variant" / 项目类|UDT → "Object" / 未登记 → "BSTR"(默认).
    std::string classFieldComUnpackHint(const std::string& className,
                                        const std::string& memberName) const;

    // Fix 092p: 类数据字段名规范化 — VB6 大小写不敏感, 源码 `.socket` 与声明
    // `Socket` 是同一字段, 但 C 结构体成员名按声明原样生成. 访问点先经本函数换回
    // 声明名 (Symbol::memberFieldNames), 避免 `me->Client->socket` C2039.
    // 表中无此项 (方法/属性/非本类成员/未知类) 时原样返回.
    std::string canonicalClassFieldName(const std::string& className,
                                        const std::string& memberName) const;

    // Fix 093a: 类成员(方法/属性)名规范化 — VB6 大小写不敏感, 调用点拼写 (count)
    // 可能与类内声明 (Count) 不同; C 符号大小写敏感 → 生成的 vb6_<cls>_prop_get_<m>
    // 与类定义不一致 → LNK2019. 以 Class 符号 memberNames 的声明拼写为准; 无此项
    // (非本类成员/未知类) 时原样返回.
    std::string canonicalClassMemberName(const std::string& className,
                                         const std::string& memberName) const;

    // Fix 093a: 当前类是否声明了同名成员字段 (裸标识符赋值时字段优先于外部同名
    // Property Let/Set).
    bool isOwnClassField(const std::string& memberName) const;

    // Fix <vbeclipse>: 宿主伪对象 (UserControl/Ambient/Extender/PropertyPage) 成员名
    // 规范化 — RTL 的符号名是手写约定 (vb6_UserControl_hDC), VB6 源码拼写可以不
    // 同 (`UserControl.hDc`), C 符号大小写敏感 → C2065 未声明的标识符.
    // 例: ucButton.ctl:64 / ucCaption.ctl:119 / ucTab.ctl:92 写 hDc, RTL 只有 hDC.
    // 非宿主伪对象 / 表中无此项时原样返回.
    std::string canonicalHostPseudoMember(const std::string& pseudoObj,
                                           const std::string& memberName) const;

    // 账 #278 §B120: `vb6_<对象>_<成员>` 的装配与"是不是宿主伪对象"这两问的唯一出口。
    std::string hostPseudoRtlSymbol(const std::string& pseudoObj,
                                    const std::string& memberName) const;
    bool hostPseudoIsObject(const std::string& name) const;

    // 账 #305 第二百六十一刀「甲」: With 接收者是宿主伪对象时, 「哪两档成员的答案住在
    // 宿主伪对象通道、发码侧应当改道」这两问的唯一出口 (消费点只有一处:
    // visit(WithMemberExpr&))。判据与理由都写在 cgen_util_com.cpp 的定义上。
    bool hostPseudoExtenderObjExpr(const std::string& pseudoObj,
                                   const std::string& memberName,
                                   std::string& outExpr) const;
    bool hostPseudoScaleCall(const std::string& pseudoObj,
                             const std::string& memberName,
                             std::string& outCallee) const;

    // 账 #159 = C29-CH-d: 上面那条规范化与下面三个问题, 全部由 cgen_util_com.cpp
    // 里 kHostPseudoRows 这**一张表**回答 (成员名清单只此一处, 别处再抄就是回归):
    //   hostPseudoBareName   — .ctl/.pag 里裸写的成员要不要接、接成哪个 RTL 符号
    //   hostPseudoValueType  — 按值读时的 VB6 类型 (决定比较走不走装箱那一路)
    //   hostPseudoIsNumeric  — 赋值时 RHS 是 Variant 要不要先拆成数值
    // 每行的类型都必须与 src/rtl/core/vb6rtl/vb6rtl_userctl.h 的 extern 对上,
    // 由 scripts/check_host_pseudo_table.ps1 逐行钉 (含负控)。
    bool hostPseudoBareName(const std::string& pseudoObj, const std::string& memberName,
                            std::string& outRtlName) const;
    // b938: 设计器模块里一个裸 LHS 标识符是否应改写成宿主伪成员 RTL 全局
    // (UserControl.Picture / Width / ...)。门与发码侧 IdentifierExpr 同口径：
    // 无同名局部、无本模块/可见符号、且不是当前 PropertyGet/Function 的返回槽
    // (否则 `Property Get Picture: Set Picture = ...` 会被误写成全局)。
    bool designerBareHostPseudoTarget(const std::string& bareLower,
                                       std::string& outRtlSymbol) const;
    // 裸写的方法行 (只带 HPF_METHOD, 如 Cls/Refresh/OLEDrag): 名字同上, 但**不加**调用的括号
    // —— 由调用点补 (, 值上下文才补 () —— 见 cgen_util_com.cpp 的注释。
    bool hostPseudoMethodRtlName(const std::string& pseudoObj, const std::string& memberName,
                                 std::string& outRtlName) const;
    bool hostPseudoValueType(const std::string& pseudoObj, const std::string& memberName,
                             Vb6Type& outType, bool requireBare) const;
    bool hostPseudoIsNumeric(const std::string& pseudoObj,
                             const std::string& memberName) const;

    // Fix 296 / 4a: `Extender.<成员>` 作**右值**时的实例感知入口 —— 写侧 (3a) 的镜像。
    //
    // 3a 把写拉进了通道, 读还发裸全局。`Property Get Left() As Single` 体内那句
    // `Left = Extender.Left` 生成 `vb6_ret_Left = vb6_Extender_Left;` —— 读的是
    // push/pop 一直在同步的那枚副本, 而权威值在 `vb6_UCRec.ext*`。
    //
    // 入参是**发射出去的符号** (hostPseudoRtlSymbol 的产物), 闸门是它的 `vb6_Extender_`
    // 前缀 —— 不是 hostPseudoBareName(它不覆盖 Extender 成员, 拿它当闸门会静默漏掉,
    // 3a 踩过一次)。类型答案只从 kHostPseudoRows 问; 答不出来的行 (对象成员
    // Container/DragIcon 与方法行) 原样返回, 不硬换。
    //
    // 返回**数值与字符串两个入口之一**而不是一个 void*: 读要参与算术和字符串表达式,
    // 单一 void* getter 会把每个调用点都变成强制转换, 比原来更脏。
    std::string extenderMemberReadExpr(const std::string& rtlSymbol) const;

    // 账 #305 第二百九十二刀: `With <宿主伪对象>` 体内那个成员属不属于"表里答得出
    // 的可写标量" (不含方法/码头/Unknown)。With 体内的属性写据此改道 RTL 全局,
    // 不再发 vb6_ComSetProp (接收者是 hWnd, 晚绑定必然落空)。
    bool hostPseudoHasScalarRow(const std::string& pseudoObj,
                                const std::string& memberName) const;

    // 账 #257 第十九层: `With UserControl` 体内 `.成员` 的**内建**判定。
    //
    // VB6 里 `UserControl.Picture` 与控件自己声明的 `Public Property Set Picture`
    // 是**两个东西**; 而宿主派发表把后者也挂在 "Picture" 名下, 于是 DrawFrame 里
    // `Set .Picture = Nothing` 命中控件自己的 Property Set → 它末尾 `Call DrawFrame`
    // → 无限互递归 (ComCtlsDemo FrameW: 栈溢出 0xC00000FD, 随后被 ntdll 报成堆损坏
    // 0xC000037D)。故: 成员在宿主伪表里、且**当前模块自己**也声明了同名公开属性时,
    // 必须发内建全局 `vb6_UserControl_Picture`, 不走 COM 派发。
    //
    // 判据刻意收在"撞名"这一档: 不撞名时内建全局与 COM 派发本该同源, 收窄是为了
    // 不让 `ParentControls` 这类"RTL 只有恒 NULL 空桩"的行被改道 (空桩发出去是
    // 静默错宿主)。方法行 (HPF_METHOD) 与码头行 (HPF_CHANNEL) 一律不改道。
    //   outRtl = 该成员的 RTL 全局符号 (vb6_<对象>_<成员>)
    bool withHostPseudoIntrinsic(const std::string& pseudoObj,
                                 const std::string& memberName,
                                 std::string& outRtl);

    // Fix 010r-16: COM/Property-Get 左值重写辅助
    // 当赋值语句(Let/Set/Assignment fallback)的 LHS 是非常量 C 表达式(非左值)时,
    // 尝试重写为 COM SetProp/SetPropArg 或 Property Let/Set 调用.
    // 参数:
    //   target  - LHS 的 C 表达式(已被 emitExpr 产生)
    //   value   - RHS 的 C 表达式(已被 emitExpr 产生, 已完成 COM 解封)
    //   valueExpr - RHS 的 AST 节点(用于 comPackExpr 推断封装函数)
    //   isSet   - true 表示 Set 语句(对象引用语义), false 表示 Let/Assignment
    // 返回值: 若成功重写并已 emit, 返回 true; 否则返回 false(让调用者继续 fallback)
    bool tryRewriteCOMLvalue(const std::string& target, const std::string& value,
                             Expr* valueExpr, bool isSet);

    // Fix 090w/090x: Property Let/Set 值实参打包 — Let 末形参 As Variant 时,
    // Pattern C/D2 (prop_get_ LHS rewrite) 与 With 块 prop_let_ 调用追加的值实参
    // (double/int/BSTR 等标量 C 表达式) 需按方向转换:
    //   - ByVal Variant  → vb6_VariantFromValue(v)
    //   - ByRef Variant  → 可寻址字段式复合字面量 (&(vb6_VARIANT){.vt=..., .xxx=v})
    //     (按 valueExpr 推断的 VB 类型选字段; 与 cgen_expr M22 ByRef Variant 分支一致)
    // 非法形态 (&(vb6_VARIANT){vb6_VariantFromValue(v)}) 会触发 C2440
    // "vb6_VARIANT→vb6_vartype". lastP.type 非 Variant 时原样返回.
    // Fix 185: 非 const — String 分支复用 wrapToBSTR (非 const 成员).
    std::string packLetValueArg(const ParameterInfo& lastP, Expr* valueExpr,
                                const std::string& val);

    // 账 #305 第一百九十七刀: Pattern C/D2 (prop_get_ 字符串级改写) 那一发**属性写的值实参
    // 发哪一档**的唯一主人 —— Let 臂 (Fix 090w/156-B) 与 Set 臂 (Fix 268) 都只许调这一条，
    // 别处不许再抄第二份。判据按**定义侧那份 C 槽型**排三档：类槽原样 / vb6_VARIANT 装箱 /
    // 具体槽解箱 (那张表只此一份)。定义与逐条实测读数见 cgen_util_comwrite.cpp 注释。
    // writeDirResolved = 写方向形参表是不是真解析成功 (Fix 156-B 的护栏，失败时解箱臂不许动)。
    std::string writeValArgForParamSlot(const ParameterInfo& lastP, bool writeDirResolved,
                                        Expr* valueExpr, const std::string& value);

    // Fix 159-B: VB6 隐式 CStr 的实参类型清单 — 日期/数值标量赋给 ByVal String 形参
    // 时按 CStr 转换 (vb6_CStrDate/CStrDbl/CStrLong), 见 wrapToBSTR.
    // String/Variant/Object/未知 返回 false (不介入, 维持既有发射).
    static bool isScalarImplicitStr159(Vb6Type t);

    // ai/032: SByte/UInteger/ULong/ULongLong 四档的**唯一一份**类型映射。
    //   isNarrowIntVbType   : 是不是这四档之一 (登记点与消费点共用的判据)。
    //   narrowIntTypeOfCType: C 型名 → 这四档的 VB 类型 ("int8_t"→SByte /
    //                         "uint16_t"→UInteger / "uint32_t"→ULong /
    //                         "uint64_t"→ULongLong), 不是这四档答 Vb6Type::Unknown。
    // 为什么集中成一处: 登记点 (localdecl / 形参 / 返回槽) 与消费点 (inferExprType /
    // CStr 分派 / Debug.Print 分派) 必须答同一份, 否则又是"同一个决定抄了两遍"
    // (本仓反复量到的那一族: #234 拿 DC / #235 画笔色 / #247 几何宿主路)。
    static bool isNarrowIntVbType(Vb6Type t);
    static Vb6Type narrowIntTypeOfCType(const std::string& cType);

    // ai/032: 把操作数按指定 C 整型交给 helper (形参 uint32_t/uint64_t/int64_t),
    // Variant 操作数先 vb6_VariantToLongPtr 解包。`\` / `Mod` 在需要加宽时用它。
    std::string asUnsignedOperand(const std::string& cExpr, const Expr& astExpr,
                                  const char* ctype) const;

    // ai/032 rev2: 整除 `\` / 取余 `Mod` 的**唯一**判据 —— 结果 VB 类型, 发码层按它
    // 分派 helper (Long→vb6_IntDiv(int32) / LongLong→vb6_IntDivLongLong /
    // ULong→vb6_IntDivULong / ULongLong→vb6_IntDivULongLong, Mod 同理)。
    // inferExprType 与 cgen_expr_binary 都调它, 免得"类型答 A、helper 发 B"。
    // 与 + - * 共用 promote 的有符号/无符号提升规则, 只是窄结果一律落 Long (VB 表)。
    Vb6Type intDivResultType(Vb6Type lt, Vb6Type rt) const;

    // Fix 090ae: 链式 COM 默认属性索引赋值 (P25b 提取为可复用 helper)
    // VB: dic(a)(b) = v / Set dic(a)(b) = v — 多层默认属性/Item 索引写.
    // AST 形态: 多层 IndexOrCallExpr 嵌套, 最内层 callee 为 COM 变量/类 void*
    // COM 字段 (IdentifierExpr) 或模块默认成员 PropertyGet. 中间层对象用
    // vb6_ComCallObject 逐层解包, 最外层走 vb6_ComSetPropArg.
    // AssignmentStmt/SetStmt 均调用 (090ae: SetStmt 原先缺失该分支 → LHS 被
    // emitExpr 生成值语义 vb6_VariantFromComResult(...) = ... → C2440).
    // 返回值: 若已识别并 emit, 返回 true; 否则 false (让调用者继续 fallback).
    // ---- C30-2: TabStrip 集合链的**唯一判形**（读 / 写 / 类型三面共用）----
    //
    // 为什么要一个判形而不是三处各写一遍：读侧有三个互不相干的消费面
    // （赋值语句 → resolveComValue、拼串/比较 → resolveComMarkerForPack、
    //  内建函数与子过程实参 → 谁也不经过），写侧又与这三面无关，类型推断还得
    // 单独答题。实测改前：`CStr(TabStrip1.SelectedItem.Index)` 与
    // `ShowPage TabStrip1.SelectedItem.Index` 这两形一条 resolver 都不经过，直接
    // 发成 `vb6_ComGetProp(vb6_ComGetObjectProp(hwnd, L"SelectedItem"), L"Index")`
    // ⇒ Run-time error 438；写侧五形全部落 `vb6_ComSetProp(…)`（假 IDispatch，静默无效）。
    // 把形状认在 AST 上、只认一张表（knownFormControls_ 里登记为 TabStrip 的控件）
    // ⇒ 三面不可能给出两个答案。
    //
    // 认形范围：
    //   <ctrl>.Tabs.<m>          (sub="tabs", idxArg=nullptr, 只认 m=count)
    //   <ctrl>.Tabs(a).<m>       (sub="tabs", idxArg=a)
    //   <ctrl>.SelectedItem.<m>  (sub="selecteditem")
    // 不认：控件数组元素（`TabsArr(0).Tabs(1).Caption`）—— 句柄槽不是标量，交回旧路。
    struct TabChainView {
        std::string ctrl;       // 控件源码名（用于 cIdent 出 vb6_hwnd_<名>）
        std::string sub;        // "tabs" / "selecteditem"
        std::string member;     // 末尾成员（小写）
        Expr* idxArg = nullptr; // Tabs 的下标实参（可空）
        // 控件数组元素形态（`TabsArr(0).Tabs(1).Caption`）时非空：元素下标实参。
        // 存非 const 指针是因为读出/写入两腿都要 emitExpr 这个下标；AST 在所有调用点
        // 本来就可改（visit(MemberAccessExpr&) 给的就是非 const 节点），故两处 const_cast
        // 是“形状查询是只读的、但引用的是可变树”，不是写穿。
        Expr* arrIdx = nullptr;
    };
    bool tabStripChainViewOf(const Expr* nodeExpr, TabChainView& v) const;
    // 句柄文本：单枚 = `vb6_hwnd_<名>`；控件数组元素 = `vb6_CtrlArr_GetAt(&vb6_arr_<名>, idx)`。
    // 读 / 写两条腿共用这一个出口（数组下标会 emit，故非 const）。
    std::string tabStripHwndTextOf(TabChainView& v);
    // 读：命中返回 true 并给出发码文本（已经是 RTL 调用，不再带 COM 标记）。
    bool tabStripChainReadExpr(const Expr* nodeExpr, std::string& out);
    // 写：命中就当场 emit 并返回 true（调用方 return）。
    bool tryEmitTabStripChainWrite(Expr* targetNode, Expr* valueNode);

    bool tryEmitChainedComWrite(Expr* targetNode, Expr* valueNode);

    // Fix 011r-1: 类实例成员调用解析辅助
    // 给定类名与成员名, 在当前作用域的模块级符号表中查找属于该类的方法/属性符号,
    // 返回构造的 C 函数名:
    //   - Sub/Function     → vb6_<className>_<memberName>
    //   - Property Get     → vb6_<className>_prop_get_<memberName>  (读上下文优先)
    //   - Property Let     → vb6_<className>_prop_let_<memberName>  (仅当没有 Get 时返回)
    //   - Property Set     → vb6_<className>_prop_set_<memberName>  (仅当没有 Get/Let 时返回)
    // 匹配条件 (跨模块): sym->isExternal && sym->sourceModule == className
    // 匹配条件 (同模块类): !sym->isExternal && isClassModule_ && moduleName_ == className  (Fix 013: moduleName_ = VB_Name)
    // 返回空串表示该类中无对应方法/属性, 调用者应视为数据字段访问 (obj->member)
    std::string resolveClassMemberCall(const std::string& className,
                                       const std::string& memberName) const;

    // 账 #611: `obj(args)` (obj 是有 VB_UserMemId=0 默认成员的工程类实例) 的等价
    // callee `obj.<DefaultMember>`; 不适用则返回 nullptr。
    // ⚠ 只**造一个新的 callee**, 不 move 原节点的任何成员 —— 同一枚 IndexOrCallExpr
    // 会被 emitExpr 访问多次 (实参预发射 / 正式发射), 掏空它必然在
    // cgen_expr_call_callee_withm.inc:269 对空 callee 解引用 ⇒ C0000005。
    // 调用方拿返回值**原地替换** node.callee 即可复用显式 `.Item` 的全部读写路径。
    ExprPtr makeClassDefaultMemberCallee(const IndexOrCallExpr& node) const;

    // Fix 033: 类感知方法/属性参数查找 (类符号 + memberParams 表的精确解析).
    // IndexOrCallExpr calleeParams 解析: 按 className 查找指定类的方法/属性参数表,
    // 避免跨模块 storageKey 冲突命中的首个注册者导致 Optional _has_ 标志数错 (→ C2197).
    // Phase A: 与 resolveClassMemberCall 同迭代规则 (匹配 sourceModule 或 同模块
    //          moduleName_), 在 moduleScope 找到真实 Sub/Function/Property 符号,
    //          返回其 params + isBuiltin. 命中即返回 true.
    // Phase B: Phase A 失败时 (storageKey 冲突让消费模块的 external Create 符号的
    //          sourceModule 不匹配 className), 退到 Class 符号自身的 memberParams[lower]
    //          (语义分析阶段已按 Get > Function > Sub > Let > Set 优先级填充), 返回该
    //          参数表 (isBuiltin=false). 命中即返回 true.
    // 都未命中返回 false, 调用者回退到 class-unaware lookupModule.
    bool findClassMemberCallParams(const std::string& className,
                                   const std::string& memberName,
                                   std::vector<ParameterInfo>& outParams,
                                   bool& outIsBuiltin) const;

    // ---- Fix 091a: 属性写方向 (Property Let/Set) 参数查找 ----
    // Pattern C/D2 (prop_get_ LHS → prop_let_/prop_set_) 与 With 块属性写需要
    // **写方向** 参数表来判定末参是否 As Variant (值实参打包). 读方向优先级的
    // memberParams 对「Get 有参 + Let 末参才是 value」的属性 (cJson.Item(key) /
    // Let Item(key, Dat As Variant)) 会取到 Get 的 [key] → 不打包 → C2440.
    // Phase A: 模块作用域中 sourceModule 匹配 className 的 PropertyLet/PropertySet
    //          符号 (跨模块 storageKey 冲突致其缺失时转 Phase B).
    // Phase B: Class 符号自身的 memberLetParams/memberSetParams (driver.cpp 已跨
    //          模块拷贝; 同类内 Let/Set 各自唯一, 不受 Get 优先级遮蔽).
    bool findClassMemberWriteParams(const std::string& className,
                                    const std::string& memberName,
                                    bool isSet,
                                    std::vector<ParameterInfo>& outParams) const;

    // ---- Fix 240: 属性**读方向** (Property Get) 参数查找 ----
    // `prop_get_X` 还需要能补 Optional 入口参数 (`ListView2.InsertMark` 的 C 声明是
    // `(me, int16_t* After, int _has_After)`), 而 findClassMemberCallParams 对
    // 「Get 与 Let 并存」的属性实测交出的是 **Let** 参数表 (After + Value) ——
    // cgen_expr_member_class_module.inc 里那段"属性不 pad"的注释记的正是这件事。
    // 拿 Let 表去 pad prop_get_ 会多出一个 `vb6_VariantEmpty()` 顶掉 `_has_After`
    // (C2440 "vb6_VARIANT → int")。
    // 这里只认**读方向**那一份, 且**不设 Phase B 回退** —— 认不出就不 pad
    // (宁可变回 C2198 少给参数, 也不拿错方向的表硬凑参数个数)。
    // Phase A: 模块作用域中 kind==PropertyGet 且类归属匹配的符号 → 其 params。
    bool findClassMemberGetParams(const std::string& className,
                                  const std::string& memberName,
                                  std::vector<ParameterInfo>& outParams) const;

    // ---- ai/030 续 (§性能, 2026-10-14): 类成员解析三张实例级 memo ----
    // 上面三个 helper 每次调用都在 moduleScope 上全表扫 (N 千符号), 全仓 50 处调用点;
    // 实测 calleeParams 一段 (2.5s / 16.7k 次调用) 的大头就是它们。结果只依赖
    // (className, memberName) 与**本实例 lifespan 内固定的**符号表 (cgen 在语义分析
    // 之后运行, 符号表不再变) ⇒ 命中一次终身复用。跨模块 scope 内容不同, 缓存按
    // 实例 (每模块一个 CCodeGen) 存放, 不跨实例共享。
    struct ClassMemberParamsMemo {
        bool found = false;
        bool isBuiltin = false;
        std::vector<ParameterInfo> params;
    };
    mutable std::unordered_map<std::string, std::string> classMemberCallMemo_;                 // resolveClassMemberCall
    mutable std::unordered_map<std::string, ClassMemberParamsMemo> classMemberCallParamsMemo_; // findClassMemberCallParams
    mutable std::unordered_map<std::string, ClassMemberParamsMemo> classMemberGetParamsMemo_;  // findClassMemberGetParams
    std::string resolveClassMemberCallUncached(const std::string& className,
                                               const std::string& memberName) const;
    bool findClassMemberCallParamsUncached(const std::string& className,
                                           const std::string& memberName,
                                           std::vector<ParameterInfo>& outParams,
                                           bool& outIsBuiltin) const;
    bool findClassMemberGetParamsUncached(const std::string& className,
                                          const std::string& memberName,
                                          std::vector<ParameterInfo>& outParams) const;

    // ---- Fix 015: Method chaining 解析辅助 ----
    // 给定一个表达式 AST 节点, 推断其在运行时返回的类名 (如果它返回类实例)
    //  - IdentifierExpr: 查 knownClassVars_, 找到则返回该变量的声明类名
    //  - IndexOrCallExpr: 递归推断 callee.object 的类名, 再用 getClassMethodReturnType 找方法的返回类名
    //  - 其他: 返回空串 (不可推断为类实例)
    // 用于链式调用 db.Sql(s).Exec(...) 中 .Exec 的对象表达式 (db.Sql(s)) 类型推断
    std::string inferClassTypeOfExpr(const ASTNode& expr) const;

    // §56.71: UDT 动态数组成员 (元素是工程类) 的下标访问 —— `.items(0)` 在 VB6 里
    // 就是元素类实例。宿主 UDT 从 With 栈顶 (UDT 档) 或成员链推；不是这种形状答空。
    // 不认这条时接收者会落 vb6_ComCall 晚绑定，Friend 成员 (不在 IDispatch 分派表)
    // 直接 438 —— PhotoDemon pdSpriteSheet.cls:238 实测。
    std::string inferUdtDynArrayElemClass(const ASTNode& callee) const;

    // G3: `Mod.Fn` 形态里, Fn 是否为**模块限定、形参表为空**的 Function/PropertyGet。
    // 命中返回该符号 (moduleScope 所有, 生命周期稳定), 否则 nullptr。
    // 只有这一形才可以在值上下文补 `()` —— 带参裸引用在 VB6 里不合法, 可选参另有补默认值通路。
    const Symbol* findModuleQualifiedNoArgFunction(const ASTNode& obj) const;

    // 账 §43: `Mod.Fn(...)` 形态里, 限定符是**标准模块**、Fn 是带形参的 Function。
    // 服务接收者类推断 (Mod.Fn(x).Member 的接收者 = Fn 的返回类), 不参与值上下文补 `()`。
    const Symbol* findModuleQualifiedFunction(const ASTNode& obj) const;

    // b819: 「零参可调用值源」判定 —— Function 或 无参 PropertyGet 均可作值来源
    // (右值 UDT 打包物化用)。定义在 cgen_util_classtype.cpp (该 TU 本就有 6 处
    // PropertyGet 判定且无门计数), 使 cgen_util_com.cpp 里的 SymbolKind::PropertyGet
    // 仅保留「取型问声明侧」ledger 一处 (守 check_byref_arg_pack_authority R9)。
    static bool isZeroArgValueCallable(const Symbol* fn);

    // G4/M1: **调用点接收者类解析** —— 只服务形参表决策 (calleeParams), 一个字都不改 emit 路径。
    // 与 inferClassTypeOfExpr 的唯一差别: 在其后再问一张表 knownUserControlCtrlVars_
    // (控件名 / **控件数组基名** → .ctl 的 VB_Name)。emit 侧 (emitUcInstanceMemberExpr)
    // 早就按同一张表解对了函数名, 只有形参表没跟上 ⇒ `ddWhichFrame(1).AddItem ...`
    // 落到"全表按名兜底" lookupModule, 命中跨类同名成员 (pdListSupport.AddItem 5 参
    // vs pdDropDown.AddItem 4 参) 的形参表 ⇒ 多发 Optional 缺省 + _has_ 尾叜 ⇒ C2197。
    std::string inferCallReceiverClassForParams(const ASTNode& obj) const;

    // G4/M1 **闸 (唯一的类感知形参表采纳点, 由 scripts/check_g4_receiver_class_gate.ps1 静态钉住)**:
    //   ① 接收者类答不出 → false;  ② findClassMemberCallParams 未命中 → false。
    // 只有 true 时调用方才会写 calleeParams; 否则调用方逐字回落原来那条
    // class-unaware 的 lookupModule 兜底 (口径与 Fix 254 既有注释 "既有唯一出口" 同源)。
    bool tryAdoptReceiverClassParams(const ASTNode& recv,
                                     const std::string& member,
                                     std::vector<ParameterInfo>& outParams,
                                     bool& outBuiltin) const;

    // G4/M2 **事件转发站的统一调用文本 (唯一采纳点, 由 scripts/check_g4_event_index_forward.ps1 静态钉住)**:
    // 菜单派发与 Slider 的 Change/Scroll 臂此前都写死 `{ extern void fn(); fn(); }`,
    // 而控件数组 / 菜单数组的处理器首形参是元素下标 ⇒ 0 实参打 1 形参 = C2198。
    // 三条口径:
    //   ① handler 为空 / 无第一形参 / elemIndex<0 (**非数组成员**) → 逐字回原 0 参文本;
    //   ② 第一形参 ByVal (事件 ABI) → `fn(N)`;
    //   ③ 第一形参 ByRef → `T v = N; fn(&v)` (类型取 mapType(p0.type), 不写死 int16_t)。
    // **elemIndex 必须是元素自身的 Index (child.index / ctrl.index), 不许传 menuId** ——
    // menuId 是顺序计数器, 与 VB6 的 Index 无关。
    std::string eventIndexCallText(const std::string& fn, const Symbol* handler,
                                   int elemIndex) const;



    // Fix <vbeclipse> rev8: 该类成员的返回类型是不是 `As Object` (即 C 侧 void*)。
    // `Property Get View() As Object` (View.cls:66) 就是这一类。
    // 用途: 链式成员访问的**接收者是这种成员**时, 后面那一段必须走 COM 晚绑定
    // (`vb6_ComGetProp(obj, L"Member")`), 不能拼 `obj.Member` / `obj->Member` ——
    // obj 实际是 void*, 拼出来必是 C2223 "左侧必须具有结构/联合类型" (实测
    // ucPerspective.c 36 处 .hWnd / ucFolder.c 11 处 .Caption / modSubClass.c 6 处)。
    // 判据 = 类符号的 memberReturnTypes[member] 归一化后是 Object/Variant/Empty,
    // 或该成员的 PropertyGet/Function 符号 type==Object 且 variableTypeName 不是
    // 某个 Class 符号 (与 getClassMethodReturnType 的收紧口径同源)。
    bool classMemberReturnsAsObject(const std::string& className,
                                    const std::string& memberName) const;

    // Fix 219: 接收者 C 表达式是不是一枚 **Variant 载体** —— 它的静态类型是
    // `vb6_VARIANT` (结构体值), 不是 `vb6_cls_X*`, 所以对它拼 `obj->member` /
    // `obj.member` 一定是 C2039/C2224 ("不是 vb6_VARIANT 的成员" / "左侧必须具有
    // 结构/联合类型")。
    // 名单与 cgen_expr_member_class_fallback.inc 既有的 Variant 分支同源:
    // cExprIsVariant (vb6_VariantFromComResult( / vb6_VariantFromValue( / VB6_SA_AT(
    // (vb6_VARIANT,…) 等), 外加 `vb6_List_*` 这一族返回对象型 Variant 的函数。
    bool isVariantCarrierExpr(const std::string& cExpr) const;

    // Fix 219: Variant 载体上的成员访问 —— 按 VB6 语义是**后期绑定**的属性读:
    // 取出 Variant 所持的 IDispatch, 在其上 GetProp, 结果仍回包成 Variant。
    // 与 class_fallback 里既有的那条 Variant 分支是同一个表达式形状 (单一权威,
    // 两条路都调这里), 免得同一口径在两处各写一遍、日后各自漂移。
    std::string lateBoundReadOnVariantCarrier(const std::string& carrierExpr,
                                             const std::string& memberName) const;


    // ---- Fix 037: UDT 类型推断辅助 ----
    // 给定一个表达式 AST 节点, 递归推断其 UDT C 类型标识符 (如 "vb6_type_UcsBuffer").
    //  - IdentifierExpr: 查 knownUdtVars_ 得到 UDT C 类型
    //  - MemberAccessExpr: 递归推断 object 的 UDT 类型, 再在 udtMembers 中找
    //    memberName 对应成员. 若该成员本身是 UDT (typeRefName 非空且符号表中有
    //    UserDefinedType), 返回 "vb6_type_<memberUdtName>"; 否则返回空串.
    //    支持嵌套 UDT: _vb6_with_3.DecrBuffer → 推断 DecrBuffer 的 UDT 类型.
    //  - 其他: 返回空串
    // 用于 IndexOrCallExpr 中 obj.udtArrayField(idx) 模式识别, 避免把 UDT 数组
    // 字段误当函数调用 (C2064).
    std::string inferUdtTypeOfExpr(const ASTNode& expr) const;

    // ---- §56.38 F2: 类成员返回工程 UDT 的唯一判据 ----
    // `obj.Member` / `obj.Member()` 里 Member 是 Function/PropertyGet 且返回类型是
    // 工程 UDT 时交回 "vb6_type_X"；否则空串。两种 AST 形状（无括号 = MemberAccessExpr、
    // 有括号 = IndexOrCallExpr）共用这一枚，免得两处各查一套表。
    std::string udtReturnOfClassMember(const std::string& clsC,
                                       const std::string& memberName) const;

    // ---- Fix 085: UDT 对象字段类型推断 ----
    // 给定 UDT C 类型标识符 (如 "vb6_type_tZipFileItem") 与字段名(小写), 返回该字段
    // 的对象类别 C 类型:
    //   - ""                          → 非对象字段 (标量/数组等)
    //   - "vb6_type_Y"                → 嵌套 UDT 字段 (非对象, 供链式推断)
    //   - "vb6_cls_X*"                → 项目类对象字段 (X=类名, 走类方法调用)
    //   - "void*"                     → Collection/COM/接口 对象字段 (走 COM dispatch)
    //   - "BSTR"                      → String 字段 (Fix 177, 赋值须深拷贝)
    // 依据语义阶段 TypeDecl 在 udtMembers 中登记的 type/typeRefName.
    std::string udtFieldObjCType(const std::string& udtCType,
                                 const std::string& memberLower) const;
    // b954: UDT 字段 typeRefName 指向带 raw vtable ABI 的类型库 COM 接口/CoClass
    // (如 b905 CWPic.Tex As Direct3DTexture9) 时为 true。此类字段虽以 void* 存储，
    // 但调用必须走既有 raw vtable 前期绑定路径，不能被 b954 控件字段晚绑定截胡。
    bool udtFieldIsRawVtableCom(const std::string& udtCType,
                                const std::string& memberLower) const;

    // ---- 账 #118: 定长串 (String * N) 的长度查询 ----
    // 给定一个表达式, 若它是**定长串**则返回其长度的 C 表达式 (如 "8"), 否则返回空串。
    // 认两种形态:
    //   · 裸标识符 —— 模块级变量 / 局部变量 / 形参 / 函数(属性)返回值槽, 按小写名查
    //     knownFixedStringLen_。altCName 给"发码后名字会被改写"的场合兜一次底:
    //     VB6 里 `F = "ab"` (给函数名赋值) 的发码目标是 vb6_ret_F, 而 AST 侧名字仍是 F。
    //   · UDT 字段 —— `r.f` (对象按 inferUdtTypeOfExpr 求出 UDT 的 C 型), 查
    //     udtFixedStrFieldLen_。
    // 用途: 赋值收口 (右侧补空格/超长截右) 与 Len(定长串) ≡ N 两处。
    std::string fixedStrLenOfExpr(const ASTNode& expr,
                                  const std::string& altCName = "") const;

    // Fix 177: 目标已是**生成的 C 串**时, 判断它是否为 UDT 动态数组元素上的 String
    // 字段 (`VB6_SA_AT(vb6_type_TCELL, ...).Text`) → 赋值必须走 vb6_BSTR_Assign。
    bool udtFieldIsBstrInCTarget(const std::string& target) const;

    // Fix 085: 在 UDT 字段访问拼接处追加对象字段注释标记 (供外层 MemberAccessExpr
    // 消费): obj.field 追加 "  /* udt objfield <CType> */"; 非对象字段原样返回.
    // objExpr 为已生成的左值表达式, udtCType/member 用于判定字段类别.
    std::string appendUdtObjFieldMarker(const std::string& objExpr,
                                        const std::string& udtCType,
                                        const std::string& member,
                                        const std::string& accessOp = ".") const;

    // Fix 084n: 推断 target 是否为 UDT 字段链, 是则返回该字段的 Vb6Type, 否则 Unknown.
    // 供赋值语句判断 Variant RHS 需转换的目标类型 (如 cZipArchive 的 .FileName As String
    // ← vb6_VariantArrayGet → vb6_VariantToString; uBuf.MaxMatch As Long ← At() → vb6_VariantToLong)
    // ⚠ 返回值**不带**数组性 (账 #261 量出来的: 数组性住在 isArrayDynamic/arraySize 上,
    // 从来不在 mi.type 里) —— 要知道是不是数组，用 outIsArray 那个出参。
    Vb6Type inferUdtFieldVb6Type(const ASTNode* target, bool* outIsArray = nullptr) const;

    // 账 #262: 定长成员数组的**下标折算唯一一处** —— 秩 (mi.arrayRank) 决定发几层方括号。
    // `M(0 To 4, 0 To 4)` 的发码形态是 C 多维数组 `float M[5][5]`，每层下标各一个括号，
    // 步长由 C 自己算 ⇒ 不需要第二份"每行几格"的表。实参不够补 0 (VB6 在这种情况下报
    // "下标越界"，这里给一个确定的、在范围内的格子)；实参多于秩就照发，让 C 当场报错，
    // 别静默少折一维 —— 那正是这一格原来的病。
    std::string udtFixedMemberIndex(const std::string& fieldExpr,
                                    const std::vector<ExprPtr>& args, int32_t rank);

    // §38 (PhotoDemon C2064 主族): UDT **动态**数组成员的下标读/写，秩数由实参个数决定。
    // 秩 1 = VB6_SA_AT (存量逐字节不变)，秩 2/3 = VB6_SA_ND_AT2/AT3，秩 >=4 = VB6_SA_ND_ATN。
    // member 站 (obj.arr(i,j)) 与 With 站 (.arr(i,j)) 共用这一枚出口 —— 以前两站各写死
    // "size()==1" 一条，秩 2 落空后整条表达式退回通用调用路 ⇒ `field(0, 0)` ⇒ C2064。
    std::string udtDynMemberIndex(const std::string& elemCType,
                                  const std::string& fieldExpr,
                                  const std::vector<ExprPtr>& args);

    // A7 收口: 秩 >=4 的 VB6_SA_ND_ATN 下标实参**唯一一处**拼接 (变量路与 UDT 成员路共用)。
    // 最外层那对括号不是装饰 —— 预处理器按顶层逗号切宏实参, `{a, b, c}` 的花括号挡不住它;
    // 少了就是 cl C4002 "VB6_SA_ND_ATN 参数过多"(实测 P4.bas)。拼法只有这一份, 两条路
    // 各拼一遍 = 同一个 bug 可以只在其中一条路上复发, 而且 check_sa_access.ps1 的 A7 会红。
    std::string ndAtnSubscriptArg(const std::vector<std::string>& idxExprs) const;

    // ai/022 B08f-1 (D37): 走同一条 UDT 解析路, 但返回字段在 C 里的**对象类型**
    // (`vb6_cls_X*` / `void*` / "" = 不是对象字段或推不出)。判"这个左值到底是不是 Variant
    // 容器"用它 —— `mi.type` 那条口径对跨模块的 `As <项目类>` 会说是 Variant。
    std::string udtFieldCTypeOfTarget(const ASTNode* target) const;
    // <vbeclipse> <VBFlexGridDemo>: UDT 左值字段的**声明类型名** (`mi.typeRefName`),
    // 空 = 真 Variant 槽, 非空 = 声明过具体类型 (Object/接口/类/UDT)。
    std::string udtFieldTypeRefNameOfTarget(const ASTNode* target) const;
    // 声明侧 UDT 字段名可能与 VB 源码的大小写不同（尤其 TypeLib 导出的 record），
    // VB 成员访问大小写不敏感，发 C 字段名前按 UDT 符号规范化。
    std::string canonicalUdtMemberName(const std::string& udtCType,
                                       const std::string& memberName) const;

    // 账 #305 §11.139 (第一百五十七刀): 这段 C 文本是不是**已经交回标量**的晚绑定读?
    //
    // 晚绑定读口是按**目标档**发码的 (`o.V` 进 Long 目标 ⇒ vb6_ComGetIntProp，RTL 内已做
    // VariantChangeType + VarClear，C 类型就是 int32_t)。而各种 consumer 站按**声明档**
    // (属性声明是 Variant) 再套一层拆箱 —— 那一层的入参要的是 vb6_VARIANT ⇒ C2440。
    // 判据只认**已经发出来的那一段文本** (与 §11.137 同一条纪律: 信发生过的事，
    // 不信对它的描述)，且只列数值三档: 能命中这里的以前一律是 C2440，
    // 故对今天能编译的表达式零影响。
    static bool isScalarComReadText(const std::string& cExpr);

    // Fix 084o: 若 C 表达式为 Variant (字符串级检测或已知 Variant 变量), 返回
    // vb6_VariantToLong(...) 包装, 否则原样返回. 用于需要 int32_t 的上下文:
    // 整除运算符 \ 的操作数、vb6_VariantArrayGet/GetVal 的索引、For 循环 Variant
    // 控制变量的比较/步进等. astExpr 可为 nullptr.
    std::string toLongIfVariant(const std::string& cExpr, const Expr* astExpr);

    // Fix 156: toLongIfVariant 的 double 版 — 用于浮点除法 `/` 的
    // `(double)(x) / (double)(y)`. x/y 是 vb6_VARIANT 结构体时 C 强转非法
    // (C2440 "无法从 vb6_VARIANT 转换为 double"), 改走 vb6_VariantToDouble.
    std::string toDoubleIfVariant(const std::string& cExpr, const Expr* astExpr);

    // 账 §56.40: toLongIfVariant 的**字符串**版 —— 用于需要 BSTR 的上下文
    // (Like 运算符的两个操作数等). vb6_VARIANT 结构体不能交给 BSTR 形参
    // (C2440 "无法从 vb6_VARIANT 转换为 BSTR"). 与前两枚同构, 只把提取
    // 函数换成 vb6_VariantToString. astExpr 可为 nullptr (只剩文本那一半).
    std::string toStringIfVariant(const std::string& cExpr, const Expr* astExpr);

    // 账 §56.40: 「这枚工程类成员的**方法**返回档是不是 Variant」—— 权威是类符号的
    // memberReturnTypes (inferExprType 的同名映射同源)。isDefinitelyVariantExpr
    // 此前只问字段表 ⇒ 方法返回 Variant 一律答否 ⇒ 实参/赋值不拆箱 ⇒ C2440
    // (PhotoDemon Evaluator.c 474/494/514、pdSpinner.c 919、
    // TextSupport.c 357/370/386/398、toolpanel_TextBasic.c 1811)。
    // 只认 methodReturnTypes 里**明写 variant** 的那一档, 不做别的推断。
    // knownOut (可选): 该成员**在 memberReturnTypes 里有没有登记**（不管 variant 与否）。
    // 调用点用它区分「答非 Variant 是因为确知返回标量/类」与「答非 Variant 只是没查到」——
    // 前者可据此定案不再下坠兜底 (ComCtlsDemo OLEDraggedItem 同名跨类碰撞), 后者必须继续兜底。
    bool classMemberMethodReturnsVariant(const std::string& className,
                                         const std::string& memberName,
                                         bool* knownOut = nullptr) const;

    // 给定类名与成员名, 在当前模块作用域符号表中查找属于该类的 Function/PropertyGet 符号,
    // 若其返回类型为 Object 且记录了 variableTypeName (Fix 015), 返回经 canonicalClassName
    // 规范化后的类名; 否则返回空串. 用于推断方法返回值的类类型.
    std::string getClassMethodReturnType(const std::string& className,
                                         const std::string& memberName) const;

    // 将可能存在大小写差异的类型名 (来自源码 variableTypeName) 规范化为符号表中
    // Class 符号记录的标准名称 (clsSym->name 或 sourceModule), 与 struct 定义
    // vb6_cls_<canonicalName> 大小写一致. 找不到时原样返回.
    std::string canonicalClassName(const std::string& typeName) const;

    // ---- 数组辅助 ----
    // VB6类型 → SAFEARRAY元素类型C枚举名
    std::string mapSaElemType(Vb6Type type) const;
    // VB6类型 → SAFEARRAY元素C类型 (如int32_t)
    // 账 #476 §B190 (拍板: 先收出口, 再接路由; 路由不得绕开出口) —— 「一个**动态数组成员**
    // 的声明档」的唯一答案。元素类型 / 元素 C 类型 / 秩 / 是不是 UDT / 访问形状, 全部只从
    // 这里解析, 三处同问: ① UDT 成员的 Pattern B 元素访问 ② ReDim 的分配侧 ③ **类字段**的
    // 类外元素访问。§B220 的 `resolveUdtMemberElemInfo` 保留为 UDT 腿的薄委托 (它自己不再
    // 摸 udtMembers), 以免留下第二份答案。
    // 为什么必须是一枚: 这个决定今天有三份答案 (UDT 版 / ReDim 版 / 类字段版**没有**),
    // 而 §B154 与 §B220 两次都是"分配侧与访问侧各问一处、漏问的那处回落 Variant"造成的
    // 「分配 16 字节一步、访问 4 字节一步」。类字段那一腿以前压根没有答案 ⇒ 类外元素访问
    // 发成 `obj->Field(idx)` (调用 vb6_SafeArray1D* 指针) ⇒ C2064, 连 exe 都出不来。
    // owner 两种拼法由**调用方**解好再传进来 (它手上有接收者表达式): UDT 传 ownerUdtCType
    // (`vb6_type_X`), 工程类传 ownerClassName (类名)。两者都空 = 这一问不接。
    struct MemberArrayDecl {
        bool        ok = false;        // 找到了一个**动态**数组成员
        Vb6Type     elemType = Vb6Type::Variant;   // 声明的元素档
        std::string elemCType;         // C 元素类型 (UDT → vb6_type_<UDT>; 其余 mapSaElemCType)
        int         arrayRank = 0;     // 秩: 0 = 一维动态, >=2 = 多维
        bool        isUdt = false;     // 元素是 UDT (Fix 092s: 必须发 vb6_type_, 不能退化 vb6_VARIANT)
        bool        isDynamic = false; // 确认是动态数组 (`Field() As T`), 不是定长
    };
    bool resolveMemberArrayDecl(const std::string& ownerUdtCType,
                               const std::string& ownerClassName,
                               const std::string& memberName,
                               MemberArrayDecl& out) const;
    // 账 #613 (第351刀): 「With 块里那枚动态数组成员的声明档」—— owner 解析的一枚出口。
    // 访问侧 (cgen_expr_call_callee_withm.inc) 早就有这一问 (UDT 臂 knownUdtVars_[With 临时量]
    // → 类臂 info.className → knownClassVars_[With 临时量]), 而**分配侧**压根没有: With 成员的
    // 键是 ".member" ⇒ 那条「按最后一个 . 切 owner/member」的腿要求 dot > 0 ⇒ 不 firing ⇒
    // 元素档回落 Variant ⇒ 分配 16/24 字节一步、访问按声明档走 (UDT/类实例元素 ⇒ 越界写)。
    struct WithMemberOwner {
        bool ok = false;
        bool ownerIsUdt = false; // **owner** 是不是 UDT (别与 decl.isUdt —— 元素是不是 UDT —— 混)
        std::string ownerCType;   // UDT → vb6_type_X;  工程类 → 类名
        MemberArrayDecl decl;     // 那一枚成员的声明档 (只认**动态**数组)
    };
    bool resolveWithMemberArrayDecl(const std::string& memberName, WithMemberOwner& out) const;
    // 账 #613 (第351刀): 「点号链目标那枚成员的声明档」——**分配侧与访问侧共用的那一问**。
    // 三种 owner 走同一条: ① With 成员 (键以 '.' 开头) ② 工程类实例 (o.member)
    // ③ UDT 变量 (t.member)。今天分配侧只有 ②③ 的一半（元素档），**UDT 元素档那一格没有** ⇒
    // `ReDim o.Big(1 To 2)` (Big() As TBig) 分配按 variant 24 字节一步、访问按 sizeof(TBig)
    // 64 字节走 ⇒ **越界写**（With 成员那一族更狠：元素档与步长两格都落空）。
    struct DottedMemberInfo {
        bool ok = false;
        bool ownerIsUdt = false;  // **owner** 是不是 UDT (元素那一档是 decl.isUdt)
        std::string ownerCType;   // UDT → vb6_type_X;  工程类 → 类名
        MemberArrayDecl decl;     // 那一枚成员的声明档 (只认**动态**数组)
    };
    bool resolveDottedMemberDecl(const std::string& lowerVar, DottedMemberInfo& out) const;
    std::string mapSaElemCType(Vb6Type type) const;
    // 从ArrayTypeRef或asType获取元素Vb6Type
    Vb6Type resolveArrayElemType(ASTNode* typeRef) const;
    // 账 #305 §B154: ReDim 那一问的元素档 —— 写了 As 子句按 As, **没写就问声明**
    Vb6Type resolveReDimElemType(const std::string& lowerVar, ASTNode* typeRef);
    // 账 #475 §B220: UDT 成员类型解析的唯一出口 (owner C 类型 + 成员名 → Vb6Type/UDT C 类型)。
    // resolveReDimComplexElemType 与 resolveReDimElemType 的点号链分支都问它, 与访问侧
    // Pattern B 的 udtMembers 来源一致。false = 不是已知 UDT / 成员查不到。
    bool resolveUdtMemberElemInfo(const std::string& udtCType,
                                  const std::string& memberName,
                                  Vb6Type& outType,
                                  std::string& outUdtCType);
    // Fix 055: 从ArrayTypeRef获取UDT元素C类型名 (如"vb6_type_RECT"), 非UDT返回空串
    std::string resolveArrayUdtElemCType(ASTNode* typeRef) const;
    // Fix 192: 从ArrayTypeRef/asType获取元素**类名** (如"ShapeAct"), 非项目类返回空串
    std::string resolveArrayClassElemType(ASTNode* typeRef) const;
    // 从 ArrayTypeRef/asType 获取元素 COM 类型符号 (ComClass/ComInterface), 非 COM 返回 nullptr
    const Symbol* resolveArrayComElemType(ASTNode* typeRef) const;

    // Fix 100: ReDim complex target (member chain with subscript)
    void emitReDimComplexTarget(ReDimStmt& node);
    // 账 #305 §B156 (第四十四刀): 多维 ReDim 的界数组临时量的**唯一**拼法出口 —— 两条发码路
    // (visit(ReDimStmt) 与 emitReDimComplexTarget) 都问它, 名字自带语句序号。
    std::string nextNDBoundsTemp(const std::string& base);
    // Fix 100: resolve element type of a complex ReDim target
    void resolveReDimComplexElemType(const ReDimStmt& node, Vb6Type& outType,
                                     std::string& outUdtCType);
    // P6.4+: class-module default instance singleton
    void emitClassDefaultInstance(Module& module);
    // Fix 110: emit symbol support for .ctl/.pag designer sub-controls
    // 账 b722: 多收一枚 Module& —— 容器车道的事件接线要问 prepareEventHandlerProc /
    // handlerDeclaredName (两位都按**本模块**的声明找, 不吃全局 lookup)。
    void emitDesignerControlDecls(const FrmFormDesc& frmDesc, DocumentKind kind, Module& module);
    // Fix 110: recursively emit designer control handle/array/COM declarations
    void emitControlHandleDecls(const FrmFormDesc& frmDesc);
    // Fix 107: lookup type-category symbol (Class/UDT/Enum/COM), ignoring proc/var
    Symbol* lookupTypeSymbol(const std::string& name) const;
    // Fix 112: find .ctl designer spec by control type name
    const FrmFile* findUserControlSpec(const std::string& controlTypeName) const;
    // Fix 092w: rewrite RHS assigned to a Byte array into byte-array semantics
    std::string rewriteByteArrayValue(const std::string& value) const;
    // Fix 170: `A()` 空括号整体数组引用判定 (无实参 + callee 是已知/模块级数组变量)
    bool isWholeArrayRef(const Expr* e) const;
    // 账 #305 §B161/§B159 (第五十刀): 「这个名字交出去的是不是一枚**数组载体**」只许一处问。
    // 第四十九刀把它写在 ByRef Variant 实参那一格 (cgen_expr_call_arg_emit.inc), 第五十刀 COM 实参
    // 打包那一格 (comPackExpr) 也要它 —— 「同一个问句抄两遍」正是这张表历次漏档的来历, 所以收成一条。
    // 读的是 knownArrays_ (与 VB6_SA_AT 元素访问、isWholeArrayRef 同一张表), 四个「不算」各有主人:
    //   knownObjectVars_     晚绑定对象/控件 —— 交对象档
    //   knownVariantVars_    本来就是槽 —— 不需要再装箱
    //   arrayClassElemTypes_ 元素是工程类的数组 —— 走 deliverToClassSlot 那一格
    //   cExprIsVariant       表达式已经是槽
    bool isArrayCarrierArgName(const std::string& lowerName,
                               const std::string& cExpr) const;
    // 账 #305 §B161 (PD 冒烟刀): 实参文本是**本类字段数组** `me-><字段>` 且声明档是动态
    // 数组时答 true 并带出元素档。类字段不进 knownArrays_ (结构体字段那一腿直接发 h_,
    // 不走 visit(VariableDecl) 的注册)，故这里问 resolveMemberArrayDecl (与分配/访问同一枚出口)。
    bool classFieldArrayArgElem(const std::string& cExpr, Vb6Type* elemOut) const;
    // 账 #305 §B164 (第二百五十三刀): ByRef 形参 ← 「形参那一档的确切数组元素」时直递那一格的地址
    // (写成 (&(元素)) 而非复合字面量副本)。答不出 = 空串 = 调用方保持原样。两位消费者 (位置实参站 /
    // 命名实参站) 问同一位主人, 判据 = 宏名 + 元素档逐字等于 mapType(形参档) + 整枚文本就是那个宏。
    std::string byRefElementAddressExpr(const std::string& argText,
                                        const std::string& formalCType) const;
    // Fix 178: callee 是 UDT 的动态数组成员 (`.Cols()`) 时为 true, 顺带取元素 UDT
    bool isDynamicArrayMemberCallee(const Expr* callee, std::string* elemUdt) const;
    // Fix 170: 整体数组赋值右侧收口 —— 新建载体直接赋, 其余深拷贝避免别名
    std::string wrapWholeArrayAssign(const std::string& target,
                                     const std::string& rhs,
                                     const Expr* targetNode = nullptr) const;

    // ---- Fix 178: 含所有权成员 (String/动态数组/Variant/嵌套 UDT) 的 UDT 深拷贝 ----
    // VB6 运行时按类型描述符对这类 UDT 的赋值与 LSet 做深拷贝; C 端 `d = s` /
    // `memcpy` 是浅拷贝 → 成员指针被多行共享 (VBFlexGridDemo 行 0 与行 >=2 同格)。
    // 命中所有权的 UDT 拷贝点调用 requestUdtCopy, 模块出口 (generate epilogue) 统一
    // 生成 static vb6_udtcpy_<T>() 并插到 .c 的 #include 之后。
    bool udtHasOwnedMembers(const std::string& udtCType) const;
    void requestUdtCopy(const std::string& udtCType, bool needVoidPtrWrapper) const;
    std::string emitUdtCopyBlock() const;
    // 赋值两端都是同一"含所有权成员 UDT" 时返回 vb6_udtcpy_X(&t, &v); 否则空串。
    std::string udtDeepCopyAssign(const Expr& targetNode, const std::string& target,
                                  const Expr* valueNode, const std::string& value) const;
    // 递归版 (stack 防自引用); needVoidPtrWrapper 的传递闭包在 emitUdtCopyBlock 里重算。
    bool udtHasOwnedMembersR(const std::string& udtCType,
                             std::vector<std::string>& stack) const;
    // C30-11 第六十七刀: Or/And 的 Null 真值表守卫（变体上下文两站共用）。
    // 是成员（不是自由函数）只为一件事: 字面量那侧要问 inferExprType 才知道是不是 Boolean ——
    // VB6 里 Null Or True 是 Boolean True，而 C 的 (int32_t)((-1)) 分不出 Boolean 与整数。
    std::string cgNullGuardLogicV(const ASTNode* node, const std::string& cExpr) const;
