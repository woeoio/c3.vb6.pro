// cgen_expr_call_arg_variant.inc - visit(IndexOrCallExpr&) 函数体片段：位置实参发射（二）—— ByVal Variant 包装与 Variant 提取（位于实参 for 循环内）
// 由 src/backend/expr/cgen_expr_call.cpp 拆出（2026-09-17），在函数体内被 #include，非独立编译单元。
// 内容 = 原文件第 2137~2453 行，逐行未改。

        // Fix 160w: Declare 形参 As Any (type==Unknown) 且调用处 ByVal 覆盖
        // (如 OleCreatePropertyFrame ..., ByVal Pages.pElems, ...) — 声明里 As Any
        // 没有 ByVal 关键字, 故 calleeParams[i].isByVal==false, 上方 ByVal Variant
        // 分支与 Fix 029 都不匹配 → 实参 (vb6_VariantFromComResult(...) 等 COM
        // 属性读取的 vb6_VARIANT 值) 会裸传 → C2172 "实参不是函数" (参 8).
        // VB6 语义: As Any ByVal 即按值传整型载荷; Variant 的整型载荷
        // (LongPtr/Long 指针值, 如 pElems 存 IFontDisp** 数组头) 用
        // vb6_VariantToLongPtr 提取再压回 void* 实参.
        // b818: 旧 160w 只用文本 isVariantSlot(argVal,nullptr), 认不出「本函数 Variant 形参/
        // 局部的解引用」(如 ListView_RedrawItems 里 ByVal iLast, iLast 无 As → Variant,
        // argVal=(*iLast)) → As Any + ByVal Variant 实参漏装箱 → 裸传 vb6_VARIANT 给 LPARAM
        // → C2172。修法: 把真实 AST 交给**槽问句** isVariantSlot —— 其 AST 那半 (内部经权威
        // variantOperandAST→isDefinitelyVariantExpr 链路) 自会认下 Variant 形参; 不在本文件另
        // 开按类型分派站点 (守 R10c: cgen_expr_call_arg_variant.inc 类型问句总数恒 1)。
        if (!isByRef && i < calleeParams.size()
            && calleeParams[i].type == Vb6Type::Unknown
            && argHasByValOverride
            && isVariantSlot(argVal, (i < node.positional.size() && node.positional[i]) ? node.positional[i].get() : nullptr)) {
            argVal = "(void*)(intptr_t)vb6_VariantToLongPtr(" + argVal + ")";
        }

        // 处理 callee 声明 "ByVal x As Variant" 而实参是标量/BSTR/SafeArray/class ptr 等情形.
        // _Generic 在编译期按实类型选择 ctor: 标量->VariantLong/Int/Double, BSTR->String,
        // SafeArray1D*->Array, void*/class ptr->Object, vb6_VARIANT->Identity(no-op).
        // 仅对 ByVal Variant 生效 (ByRef Variant 走上面复合字面量路径, 取地址需左值).
        // <vbeclipse>: 但 "p.type == Variant" 里有第二种槽 —— 工程类形参 (`ByVal h As
        // DemoShape`): 类名只留在 typeRefName, C 侧形参是 vb6_cls_X*, 装箱喂进去就是
        // C2440。这一种先按**槽**交付, 不参与下面的装箱。判据与 dll 入口 extern 共用
        // cParamClassPtrType 一处, 原型和调用点不再各说一套。
        if (!isByRef && i < calleeParams.size() && calleeParams[i].isByVal) {
            const std::string cp091t = cParamClassPtrType(calleeParams[i]);
            if (!cp091t.empty()) argVal = deliverToClassSlot(cp091t, argVal);
        }
        if (!isByRef && i < calleeParams.size() && calleeParams[i].isByVal
            && calleeParams[i].type == Vb6Type::Variant
            && cParamClassPtrType(calleeParams[i]).empty()
            // <vbeclipse> <VBFlexGridDemo> 同 arg_emit / Fix 086: 判据是 mapTypeRef
            // 出的 C 类型 (不是"名字是否非空")。"As Variant" 会得 vb6_VARIANT, 装箱
            // 照旧; "As IOleControl"/接口 等得 void*/vb6_ComIface_X*, 不装。
            && (calleeParams[i].typeRefName.empty()
                || cTypeForDeclaredTypeName(calleeParams[i].typeRefName) == "vb6_VARIANT")) {
            // Fix 084d: 实参若是类对象表达式 (如 me->Database, 类方法返回类对象),
            // 保持对象指针直传, 不要套 vb6_VariantFromValue — 符号表可能把类类型
            // 参数误记为 Variant, 若包装成 vb6_VARIANT 传给 vb6_cls_cXxx* 参数
            // 会触发 C2440 (如 cHttpServer.c LoadFromDatabase(..., me->Database)).
            bool argIsClassObj = false;
            if (i < node.positional.size()) {
                std::string acName091s = inferClassTypeOfExpr(*node.positional[i]);
                if (!acName091s.empty()) {
                    // Fix 091s: 只有"项目类"(SymbolKind::Class) 实参才跳过打包
                    // (084d 的类指针直传语义). Object/COM 类实参 (void*) 传给
                    // ByVal Variant 形参时仍需 vb6_VariantFromValue 包装 —
                    // Demo 857/859: Debug.Print ToolsJsonVba.ConvertToJson(Json)
                    // (Json As Object; ConvertToJson 第 1 参 ByVal JsonValue As
                    // Variant) 原样传 void* → C2440 (void* → vb6_VARIANT).
                    auto* acSym091s = symTab_.lookup(acName091s);
                    argIsClassObj = (acSym091s && acSym091s->kind == SymbolKind::Class);
                }
            }
            if (!argIsClassObj) {
                // Fix 198: 布尔实参按 VT_BOOL 装箱 (int16_t 走 _Generic 会得 VT_I2).
                argVal = boxToVariant(node.positional[i].get(), argVal);
            } else if (i < node.positional.size()
                       && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                // Fix 091s2: 实参是 Object/COM 变量 (void*) 而形参是 ByVal Variant
                // → 仍需打包 (inferClassTypeOfExpr 对 Object 变量可能返回内建
                // "Object" 类名而误判为项目类实参). Demo 857/859:
                // ToolsJsonVba.ConvertToJson(Json) (Json As Object).
                std::string on091s2 = Symbol::toLower(
                    static_cast<IdentifierExpr&>(*node.positional[i]).name);
                if (knownObjectVars_.count(on091s2) || knownTypedComVars_.count(on091s2)) {
                    // 同 arg_emit 那一处: 装箱只走 boxToVariant 这一权威 (见该处注释)
                    argVal = boxToVariant(node.positional[i].get(), argVal);
                }
            }
        }
        // Fix 029: 反向强制 — ByVal 具体类型参数 + 实参确定为 Variant: 自动调用提取函数.
        // 与 Fix 024 P2 互补: P2 处理 V(callee)=Variant,V(arg)=scalar; 此处处理
        // V(callee)=concrete,V(arg)=Variant. 覆盖 C2440 子类 to_int32/to_BSTR/to_SafeArray.
        // 严格判断: 用 isDefinitelyVariantExpr 避免 inferExprType 默认回退到 Variant
        // 造成对内置函数 (LenB 等) / UDT 字段访问 (uAddr.sin_addr) 的错误包装.
        if (!isByRef && i < calleeParams.size() && calleeParams[i].isByVal
            && calleeParams[i].type != Vb6Type::Variant) {
            // 处理 Array 标志位 (例如 Variant() 参数对应 Vb6Type::Variant|Array)
            bool paramIsArray = (static_cast<uint16_t>(calleeParams[i].type)
                                  & static_cast<uint16_t>(Vb6Type::Array)) != 0;
            Vb6Type paramBase = static_cast<Vb6Type>(
                static_cast<uint16_t>(calleeParams[i].type)
                & ~static_cast<uint16_t>(Vb6Type::Array));
            // 账 #305 第二百四十九刀: 形参按**值**要这一发 (非 Object 档), 而它走的是交回对象的
            // 出口 —— 对象出口交回 IDispatch 指针 (那枚 VARIANT 结构体在它内部已释放), 对非对象档
            // 又压根交回 NULL (实测 VariantChangeType(VT_I4 → VT_DISPATCH) = 0x80020005,
            // 见 cgen_util_com.cpp 那位主人的注释) ⇒ `IFont.hFont` 这类句柄档属性读恒 0。
            // 先换成同元的通用出口, 下面按档提取照旧。Object 形参那一头刻意不动 (在册)。
            if (paramBase != Vb6Type::Object) {
                std::string twin249 = comValueTwinForObjectReadExpr(argVal);
                if (!twin249.empty()) argVal = twin249;
            }
            // P2 (A6): 主问句是「实参的 C 值是不是整只槽」(下面按 paramBase 的提取函数
            // 全部收 vb6_VARIANT)。数组本体 (isArrOut) 不是槽, 单列为 argIsVariantArr
            // 供 092g/091k 的载体护栏那一支用。
            bool argIsVariantArr = false;
            bool argIsVariant = isVariantSlot(argVal, node.positional[i].get());
            if (!argIsVariant) {
                argIsVariant = isDefinitelyVariantExpr(*node.positional[i], &argIsVariantArr);
            }
            // 账 #305 §B220 (第七十二刀): With 体内成员的整只槽 —— isVariantSlot 的两半都不认
            // 这一形 (文本前缀认不出 `_vb6_with_N->F`; AST 那半句问的 isDefinitelyVariantExpr
            // 是**全局**判据, 不能教它认 With 成员: UBound 的数组槽也吃它, `.Values` 这类
            // SafeArray 字段会被判成变体槽 ⇒ vb6_VariantToSafeArray1DStrict(vb6_SafeArray1D*)
            // = C2440, Charts 2020 两台实测)。所以只有 Len 族这一格认: 直接问 nullFamilyVExitCName
            // (它自带「WithMemberExpr 只认 UDT/类字段且档位= Variant」那一条), 问到了就是
            // 变体槽 —— 不改道的话这里会把整只 VARIANT 递给 vb6_Len(BSTR) = 同一个 C2440。
            const std::string vexit72 = (i == 0) ? nullFamilyVExitCName(node) : std::string();
            if (!vexit72.empty()) argIsVariant = true;
            // Fix 113i: 形参是**具体类型** (String/数值) 而实参是**裸 COM 结果**
            // (vb6_ComCall / vb6_ComCallByDispid / vb6_ComGetProp 返回 void*,
            // 承载一个 COM VARIANT*) — 语义即 Variant, 必须判为 Variant 才能触发
            // 下方按 paramBase 的提取 (VariantToString / VariantToLong ...).
            // 否则 void* 被裸传给 BSTR 形参, GDI+ 把垃圾指针当字符串 → 全落空,
            // 渲染成一排"豆腐块"空框.
            //   Charts 2020 ucChartBar.DrawVertical X 轴月份标签:
            //     DrawText hGraphics, cAxisItem.Item(i), ... (第 2 参 ByVal As String)
            //     → 原生成 vb6_ucChartBar_DrawText((void*)me, hGraphics,
            //        vb6_ComCall(me->cAxisItem, L"Item", ..., 1), ...) 乱码.
            // 与 Fix 113c(运行时/内置函数参数分支) 同一检测; Fix 113 把
            // vb6_ComCall( 从 cExprIsVariant 前缀表回退后, 需要在两条实参发射
            // 路径上都补回该判断 —— 本条补的是"已知形参类型"这条路径.
            if (!argIsVariant && !argIsVariantArr) {
                // 账 #305 第二百四十九刀: 名单里撤掉那一枚交回对象指针的出口 —— 上面已经把它
                // 换成通用出口那枚孪生; 在这一问上手抄第二份名单正是第二百四十六刀的形状。
                bool argIsComRes113i =
                    (argVal.compare(0, 12, "vb6_ComCall(") == 0)
                    || (argVal.compare(0, 20, "vb6_ComCallByDispid(") == 0)
                    || (argVal.compare(0, 15, "vb6_ComGetProp(") == 0);
                if (argIsComRes113i) argIsVariant = true;
            }
            // §11.246 (第二百六十四刀): 数组槽形参收到**标量**实参（字面量 / 非数组变量）。
            // 真机 Join("abc",",") / Join(5,",") 是运行期 13；裸值传进 SafeArray1D* 形参
            // 就是把 BSTR/整数当指针解引用（VB3043 原来拦的就是这一形，但它把合法语句也拦死）。
            // 包成 Variant 再提取 ⇒ NULL ⇒ 13。UBound/LBound 用严格提取（真机 U1..U4 = 13）。
            if (paramIsArray && !argIsVariant && !argIsVariantArr
                && !isSafeArrayCarrier(argVal) && i < node.positional.size()) {
                bool scalarArg246 = false;
                Expr* a246 = node.positional[i].get();
                if (a246->kind == ASTNodeKind::LiteralExpr) {
                    scalarArg246 = true;
                } else if (a246->kind == ASTNodeKind::IdentifierExpr) {
                    Symbol* s246 = symTab_.lookup(static_cast<IdentifierExpr&>(*a246).name);
                    if (s246 && !s246->isArray) scalarArg246 = true;
                }
                if (scalarArg246) {
                    const char* extract246 =
                        (callee == "vb6_UBound" || callee == "vb6_LBound")
                            ? "vb6_VariantToSafeArray1DStrict"
                            // §11.251 (第二百六十九刀): Join 对标量/字面量实参的口径也是 13
                            //   （真机 b269 J03 `Join("abc",",")` / J19 `Join(vbNull,",")`），
                            //   但不能用上面那枚宽松提取（它交 NULL，vb6_Join 现在把 NULL 当
                            //   「未分配动态数组」答 "" —— b274 K2/K3 那一档）。
                            : (callee == "vb6_Join" ? "vb6_VariantToSafeArray1DJoin"
                                                    : "vb6_VariantToSafeArray1D");
                    argVal = std::string(extract246) + "(vb6_VariantFromValue(" + argVal + "))";
                }
            }
            if (argIsVariant || argIsVariantArr) {
                // Fix 090c1: 实参顶层是 COM 结果 (void* 承载 Variant) 且判为
                // Variant — 提取前先 vb6_VariantFromComResult (同 090c0).
                // cLogs MakeLogContent: Join(CacheDatas(i), Span) 的 CacheDatas(i)
                // = vb6_ComCall(...) → 原生成 VariantToSafeArray1D(ComCall) C2440.
                // 账 #305 第二百四十九刀: 同一份撤除 —— 走到这里对象出口那枚已被换成孪生的
                // 通用出口, 再把它列进「裸 VARIANT 结果」就是把同一个问题回答两遍。
                bool isComResultVal2 =
                    (argVal.find("vb6_ComCall(") == 0)
                    || (argVal.find("vb6_ComCallByDispid(") == 0)
                    || (argVal.find("vb6_ComGetProp(") == 0);
                if (isComResultVal2) {
                    argVal = "vb6_VariantFromComResult(" + argVal + ")";
                }
                // Fix 091k: 实参是当前过程的 ParamArray 参数时, C 侧已是 SAFEARRAY*
                // (cgen 参数映射), 不能再按 Variant 数组提取 SafeArray1D* — 否则
                // UBound(ParamArray) 生成 vb6_PA_UBound(vb6_VariantToSafeArray1D(OutVars))
                // C2440 (cToolsArray DeArray).
                bool argIsPA091k = false;
                if (i < node.positional.size()
                    && node.positional[i]->kind == ASTNodeKind::IdentifierExpr && currentProc_) {
                    std::string paLower091k = Symbol::toLower(
                        static_cast<IdentifierExpr&>(*node.positional[i]).name);
                    for (auto& p091k : currentProc_->P().params) {
                        if (Symbol::toLower(p091k.name) == paLower091k) {
                            argIsPA091k = p091k.isParamArray;
                            break;
                        }
                    }
                }
                // Fix 092g: 实参是字面量数组 (Array(...) → 匿名 _arr_N) — C 侧
                // 本身已是 vb6_SafeArray1D* (由 vb6_ArraySetBSTR 逐个填充),
                // 不能再按 Variant 数组提取 (提取函数形参是 vb6_VARIANT) → C2440:
                //   cPLI 56: Cmd = Join(Array(a, b, c), " ")
                //     → vb6_Join(vb6_VariantToSafeArray1D(_arr_0), ...).
                // <vbeclipse>: 同一条边界扩到"内置函数调用已经返回载体"那一形
                // (Split/Filter/ArrayCreate...), 判定收进 cExprIsSafeArrayCarrier:
                //   Join(Split(s, ","), "|") → C2440 (实测三条全中, 含 UBound(Split(...)))
                bool argIsCarrier092g = isSafeArrayCarrier(argVal);
                // 账 §56.59（C2440 桶 D）: 数组本体（isArrOut，如 UDT 的变体数组字段
                // `obj.arr` / `Me.m_Items(i).arr`）的 C 值本来就是 `vb6_SafeArray1D*`，
                // 再套 `vb6_VariantToSafeArray1DStrict(...)`（形参 vb6_VARIANT）即 C2440
                // （PhotoDemon pdSpriteSheet.c 371）。载体判据只认文本前缀，接不住这一形。
                if (paramIsArray && !argIsPA091k && !argIsCarrier092g && !argIsVariantArr
                    && (paramBase == Vb6Type::Variant || paramBase == Vb6Type::Byte
                    || paramBase == Vb6Type::String || paramBase == Vb6Type::Long)) {
                    // 数组参数: 从 Variant 提取 SafeArray1D*
                    // 账 #305 §B172 (第七十刀): UBound/LBound 的变体实参站换**严格**提取 ——
                    //   真 VB6 IDE 读数: UBound(Null) / UBound(Empty) / UBound(装 5 的 Variant)
                    //   三格全是 13 Type mismatch; 宽松版只交回 NULL, 到 vb6_UBound 里报成 9。
                    //   只认这两枚 callee: 同一站还给 Join / ReDim 等用, 那些格读数不同
                    //   (Join(Null) = 94, ai/039 §11.35), 不能跟着一起换。
                    //   真数组但未分配不走这一站 (首参是载体不是槽), 仍旧 9 (口径未动)。
                    if (callee == "vb6_UBound" || callee == "vb6_LBound") {
                        argVal = "vb6_VariantToSafeArray1DStrict(" + argVal + ")";
                    } else if (callee == "vb6_Join") {
                        // §11.251 (第二百六十九刀): Join 的变体实参站自成一枚 —— 非数组 ⇒ 13
                        //   (真机 b269 J01..J04/J19)，而真数组未分配 ⇒ NULL 交给 vb6_Join 答 ""
                        //   (b274 K2/K3)。宽松版把两者都交 NULL，RTL 里就分不出来了。
                        argVal = "vb6_VariantToSafeArray1DJoin(" + argVal + ")";
                    } else {
                        argVal = "vb6_VariantToSafeArray1D(" + argVal + ")";
                    }
                } else if (paramBase == Vb6Type::Long || paramBase == Vb6Type::Integer
                           || paramBase == Vb6Type::Byte || paramBase == Vb6Type::Boolean) {
                    if (argVal.rfind("vb6_GetControlPicture(", 0) == 0) {
                        // 控件 Picture 对象当 Long 形参用 (SelectObject SrcDC, Image1.Picture)：
                        // VB6 StdPicture 默认属性 Handle，转 IPicture::get_Handle 而非 VariantToLong。
                        argVal = "(int64_t)(intptr_t)vb6_PictureHandleOf((void*)(" + argVal + "), (int32_t*)0)";
                    } else {
                    const std::string vexitNumeric = (i == 0) ? nullFamilyVExitCName(node) : std::string();
                    if (!vexitNumeric.empty()) {
                        callee = vexitNumeric;
                    } else if (callee == "vb6_String" && i == 1) {
                        // §11.266 (第二百八十四刀): String(n, charCode) 的 charCode 位收变体时
                        // 要的是**字符**不是数值。真机 P305: 变体串 "x" ⇒ 120（首字符，
                        // 而不是 VariantToLong 的 0）、变体空串 ⇒ 5、Null ⇒ 94、Empty ⇒ 0、
                        // 数值变体按 CInt 收（65.9 ⇒ 66）。判据全在 vb6_VariantCharCode 一处。
                        argVal = "vb6_VariantCharCode(" + argVal + ")";
                    } else {
                        argVal = "vb6_VariantToLong(" + argVal + ")";
                    }
                    }
                } else if (paramBase == Vb6Type::LongPtr || paramBase == Vb6Type::ULong) {
                    // Fix 092r (Charts 2020 x64): LongPtr/ULong ByVal 形参接收 Variant
                    // 实参 (如 GetTextSize 里 Dim hFont 无类型 = Variant, 存 GDI+ Font
                    // 对象指针), 必须用 vb6_VariantToLongPtr (intptr_t, 完整64位指针) —
                    // 原生成 vb6_VariantToLong 把 GDI+ 对象指针截断成 32 位 → 绘图时
                    // GdipMeasureString 内解引用坏指针 → 0xC0000005 (x86 下 LongPtr=32
                    // 位无截断, 故仅 x64 崩溃).
                    argVal = "vb6_VariantToLongPtr(" + argVal + ")";
                } else if (paramBase == Vb6Type::Double || paramBase == Vb6Type::Single
                           || paramBase == Vb6Type::Currency || paramBase == Vb6Type::Date) {
                    // Fix 090r: Date 形参 (OLE date = double) 与 Currency 同取
                    // vb6_VariantToDouble — 缺 Date 导致实参是 Variant 数组元素
                    // (vb6_VariantArrayGet) 时裸传 → C2440 VARIANT→double
                    // (cZipArchive pvVfsOpen: pvToFileTime(me, arr(i)) 形参 ByVal Date)
                    argVal = "vb6_VariantToDouble(" + argVal + ")";
                } else if (paramBase == Vb6Type::String) {
                    // 账 #(2026-11-07): Declare 的 ByVal String 实参在 arg_emit 里已按 ANSI
                    // 编组成 char* (Variant 来源也一样)。这里若再包一层 vb6_VariantToString
                    // 会把 ANSI 转回 BSTR, 而转发桩按 LPCSTR (PathIsURLA 这类 A 版 API)
                    // 收到 UTF-16 ⇒ 只认出首字符 (实测 `PathIsURL(SrcImg)` 恒 0 ⇒ URL
                    // 分支永不进, 远程图片全丢)。已编组的一律原样留下。
                    const bool declareAnsiByValString =
                        isDeclareAnsiCall && i < calleeParams.size()
                        && calleeParams[i].isByVal && calleeParams[i].type == Vb6Type::String;
                    if (!declareAnsiByValString) {
                    // Fix 049b/092a: 仅当 C 表达式**顶层**已是 BSTR 时跳过提取.
                    // 旧实现用子串 find("vb6_BSTR") — 对"内部实参含
                    // vb6_BSTR_FromStr(...)"的 Variant 表达式天然命中 → 整体跳过
                    // 提取 → C2440 (vb6_VARIANT→BSTR):
                    //   cAesCBC 25 StrConv(LoadResData("AES.CBC","JSCRIPT"), 64, 0)
                    //   → argVal = vb6_LoadResData(vb6_BSTR_FromStr(..), ..) 含子串.
                    // 改为与 5080 同源的**顶层前缀**判断 (只看表达式开头).
                    // 注: 进入本分支的前提是实参已被判为 Variant
                    // (isDefinitelyVariantExpr / cExprIsVariant), 顶层判断足以避免
                    // 对 MsgBox 专用逻辑/4622 分支已转换结果的二次包装.
                    static const char* bstrTopPrefixes092a[] = {
                        "vb6_BSTR_",
                        "VB6_SA_AT(BSTR,",
                        "vb6_VariantToString(",
                        "vb6_CStrStrict(",
                        "vb6_BSTR_FromStr("};
                    bool topIsBstr092a = false;
                    for (auto* bp092a : bstrTopPrefixes092a) {
                        if (argVal.compare(0, strlen(bp092a), bp092a) == 0) {
                            topIsBstr092a = true;
                            break;
                        }
                    }
                    if (!topIsBstr092a) {
                        // C30-11 第七十一刀: Len/Trim/LTrim/RTrim/UCase/LCase 收到**整只槽**时
                        // 改道到变体位 (vb6_LenV/... 收 VARIANT、Null 进 Null 出)。
                        // 为什么必须在**这一站**改道, 而不是学 AbsV 等到装箱站再改名:
                        //   这一站的通用口会先折 vb6_CStrStrict(槽), 而 hoistOwnedTempArgs
                        //   把那枚串提成 `BSTR _own_N = vb6_CStrStrict(nv);` 一条**独立语句**;
                        //   装箱站那时只看到 `vb6_Len(_own_N)`, 既认不出实参、也删不掉那条语句
                        //   ⇒ 94 在造临时量时就抛了 (这正是 §11.44 第六节记的那个坑)。
                        // 判据不在这里另写: 与 oracle 共用 nullFamilyVExitCName。
                        const std::string vexit71 = nullFamilyVExitCName(node);
                        if (!vexit71.empty()) {
                            callee = vexit71;
                            // argVal 原样 (整只槽) —— 不造临时量, 也就没有 94。
                        } else {
                        // C30-11 第六十二刀: 这一站是"Variant 实参 → String 形参"的总口，
                        // 按 VB6 口径 Null 该给 **94**（读数：Asc 94 / Replace 94 /
                        // Join 分隔符 94 / Split 源 94），旧写法 vb6_VariantToString 静默给空串
                        // ⇒ 第五十九刀记的 J14（Join(arr, Null) 真 94 / 我们 0）就是这里。
                        if (argVal.rfind("vb6_VariantFromComResult(", 0) == 0)
                            argVal = "vb6_CStrStrict(vb6_ComDefaultVariant(" + argVal + "))";
                        else
                            argVal = "vb6_CStrStrict(" + argVal + ")";
                        }
                    }
                    }
                } else if (paramBase == Vb6Type::Object) {
                    // Fix 227: 形参 Type=Object 但实参**本身已是对象指针**时, 不能再包
                    // vb6_VariantToObjectVal —— 那个 helper 按值收 vb6_VARIANT, 把类指针塞进去
                    // ⇒ C2440 "无法从 vb6_cls_CoolBar * 转换为 vb6_VARIANT"
                    // (ComCtlsDemo CbrBand.c:201 / CbrBands.c:73 / ImcComboItem.c:109 等 ×33)。
                    // VB6 源码 ComCtlsBase.bas:881
                    //   Public Sub ComCtlsImlListImageIndex(ByVal Control As Object, …)
                    // 生成的 C 形参是 void* Control —— 指针直接传就是 VB6 的语义 (Object 形参收对象引用):
                    //   ComCtlsImlListImageIndex(Control:=ShadowCoolBar, …) 的 ShadowCoolBar 是
                    //   `Private Function ShadowCoolBar() As CoolBar`, C 型 vb6_cls_CoolBar*。
                    // 只有实参确实是 VARIANT **值** (后期绑定读 / Variant 变量) 才需要那层解盒。
                    // 判据刻意保守: 只把"能确证是项目类实例"的那一档摘出来直传, 其余形状维持原行为,
                    // 以免引入新的 directions 错误。
                    bool argIsVariantVal227 = isVariantSlot(argVal, nullptr);  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
                    bool argIsClassInst227 =
                        !argIsVariantVal227
                        && (!inferClassTypeOfExpr(*node.positional[i]).empty()
                            || argVal == "vb6_UserControl_Font"
                            || argVal == "vb6_Ambient_Font");
                    if (argIsClassInst227) {
                        argVal = "(void*)(" + argVal + ")";
                    } else {
                        argVal = "vb6_VariantToObjectVal(" + argVal + ")";
                    }
                }
            }
        }
        // Fix 086: ByVal Variant形参兜底 — 实参为具体标量/BSTR/对象指针时,
        // 用 _Generic vb6_VariantFromValue 包装. _Generic 按实参C类型自动选择
        // 构造函数 (int→VariantLong, BSTR→VariantString, SafeArray*→VariantArray,
        // 类指针→VariantObject, 已是VARIANT→恒等), 从根源消除 int/BSTR/double→
        // vb6_VARIANT 方向的 C2440.
        if (!isByRef && i < calleeParams.size() && calleeParams[i].isByVal
            && (calleeParams[i].type == Vb6Type::Variant
                || calleeParams[i].type == Vb6Type::Empty)
            // <vbeclipse> <VBFlexGridDemo> 同族 guard (arg_emit / 091s): 判据
            // 看 mapTypeRef 那份 C 类型是不是 vb6_VARIANT, 不是才不装。
            && (calleeParams[i].typeRefName.empty()
                || cTypeForDeclaredTypeName(calleeParams[i].typeRefName) == "vb6_VARIANT")) {
            bool alreadyVariant = isVariantSlot(argVal, nullptr);  // P1.3: ast 不可得 (argVal 距 emitExpr 超 5 行)
            if (!alreadyVariant && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                auto& idArg86 = static_cast<IdentifierExpr&>(*node.positional[i]);
                if (knownVariantVars_.count(Symbol::toLower(idArg86.name))) alreadyVariant = true;
            }
            // &(x) 形态是 ByRef 风格临时/取址, 不适合按值包装
            if (!alreadyVariant && argVal.compare(0, 2, "&(") != 0) {
                Vb6Type argT86 = inferExprType(*node.positional[i]);
                bool argIsArr86 = (static_cast<uint16_t>(argT86) & static_cast<uint16_t>(Vb6Type::Array)) != 0;
                Vb6Type argBase86 = static_cast<Vb6Type>(
                    static_cast<uint16_t>(argT86) & ~static_cast<uint16_t>(Vb6Type::Array));
                bool scalarLike =
                    argT86 == Vb6Type::Long || argT86 == Vb6Type::Integer
                    || argT86 == Vb6Type::Boolean || argT86 == Vb6Type::Byte
                    || argT86 == Vb6Type::Double || argT86 == Vb6Type::Single
                    || argT86 == Vb6Type::Currency || argT86 == Vb6Type::Date
                    || argT86 == Vb6Type::LongPtr || argT86 == Vb6Type::String
                    || argT86 == Vb6Type::Object || argBase86 == Vb6Type::Object
                    || argIsArr86;
                if (scalarLike) {
                    // Fix 198: 布尔实参 → VT_BOOL (_Generic 会按 int16_t 选 VT_I2).
                    argVal = boxToVariant(node.positional[i].get(), argVal);
                }
            }
        }
        // Fix 038b-2: calleeParams 为空 (运行时/内置函数) 时的参数类型转换.
        // 通过 getRuntimeParamCType 查找期望的 C 类型, 当实参为 Variant 时
        // 自动插入 VARIANT→具体类型提取函数. 解决 vb6_ErrRaise, vb6_BSTR_Assign,
        // vb6_BSTR_Concat, vb6_StrCmp 等运行时函数的 C2440 错误.
        // 注意: 仅使用 cExprIsVariant (C 字符串级) 和 knownVariantVars_ 检测,
        // 不使用 isDefinitelyVariantExpr (AST 级), 因为符号表中的 Variant 返回类型
        // 可能与实际 C 函数返回类型不一致 (如 prop_get 返回 void* 而非 vb6_VARIANT).
        // Fix 091e: 形参符号类型不可信 (无非空参数表, 或符号表把 builtin 形参登记为
        // Variant/Empty — 如 LenB/Len 被推断为 Variant) 时同样查运行时表. 此前仅
        // calleeParams 为空才查表, 导致 Variant 实参原样传给 BSTR 形参:
        // cTlsSocket 200 vb6_LenB_BSTR(vb6_VariantFromComResult(ComGetProp(...))) C2440.
        bool rtParamTypeUsable = (i >= calleeParams.size())
            || calleeParams[i].type == Vb6Type::Variant
            || calleeParams[i].type == Vb6Type::Empty;
        if (!isByRef && rtParamTypeUsable) {
            // 账 #305 §B176 (第六十七刀): 「这一位要什么 C 档」先问**那一位权威** ——
            // 没有类型化形参表的那族内在函数由 `builtinNoParamTableFormalCType` 按**写出来的**
            // arity 答档 (Fix 175 与它同源, §B174/§B175 那张名单现在就是这张表)。它答得出就用它,
            // 答不出才回落到 `getRuntimeParamCType` (按 callee 名登的 C 签名表)。
            // 为什么这个次序是要紧的: 那张表的行是**按 VB 写出来的 arity 里"串在哪几位"**登的,
            // 而这一臂问的是**发码位号** —— `vb6_InStr {"BSTR","BSTR"}` 对两参形正好, 对
            // `InStr(start, s1, s2)` 就把 `int32_t start` 那位答成 BSTR ⇒ 把该转数值的 Variant
            // 实参解成串交进 int 形参 (cl 只 warning, 运行时 start = 被截断的指针 ⇒ 静默答 0)。
            // 同一位权威反过来也管 BSTR: Variant 交进 GetSetting/MsgBox 标题/InputBox 那几形
            // 以前**没人问** (那张表里根本没有这些名字) ⇒ 裸结构体交进 BSTR 形参 = cl C2440。
            std::string rtParamType;
            {
                const Vb6Type first176 = node.positional.empty()
                    ? Vb6Type::Empty
                    : (node.positional[0] ? inferExprType(*node.positional[0]) : Vb6Type::Empty);
                std::string kind176 = builtinNoParamTableFormalCType(
                    callee, node.positional.size(), i, first176);
                // 账 #305 §B177 (第六十八刀): 宏的分派位(= InStr 的 needle) 上 **Variant 裸交**。
                // `vb6_InStr` / `vb6_InStrC` 是按 needle 分派的 _Generic 宏, needle 是
                // vb6_VARIANT 时选 `vb6_InStrVar` / `vb6_InStrVarC` —— 那里自己
                // `vb6_VariantToString` 再 `vb6_BSTR_Free` (vb6rtl_string.c:235-247)。
                // 发码侧抢先解一层语义同值, 但多一份没人回收的临时串 (两台实测:
                // 20000 次 `InStr(hay, v)` 比同形状的串实参多 753664 字节, `.build/k68_lp2_x64` /
                // `_x86` 修前 753664、修后 0) ⇒ 把这一位的答案换成「形参本来就是槽」,
                // 复用下面那条既有的闸 —— 不新开一站、不新写一种形状。
                // 同格另一半年: 这一位对**数值**实参照旧要折 (§B174/§B175 那一站看的是
                // `builtinNoParamTableFormalCType` 的 BSTR 档, 六十七刀把它答成空过, 于是
                // `InStr(2, s, 7)` 发裸 int 进 `wchar_t*` —— cl 不报, 两台跑到那行都崩)。
                // 位号两问同源: 都走 builtinNoParamTableDispatchSlot 那一处, 不许在这里再数一遍。
                if (kind176 == "BSTR"
                    && builtinNoParamTableVariantMayStayRaw(
                           callee, node.positional.size(), i, first176)) {
                    kind176 = "vb6_VARIANT";
                }
                rtParamType = kind176.empty() ? getRuntimeParamCType(callee, i) : kind176;
                if (callee == "vb6_InStrV") {
                    const size_t needle = builtinNoParamTableDispatchSlot(
                        "vb6_InStr", node.positional.size(), first176);
                    rtParamType = (needle != SIZE_MAX
                                   && (i == needle || i + 1 == needle))
                                      ? "vb6_VARIANT" : "int32_t";
                }
                // 账 #305 §B180 (第六十九刀): 这一位要不要**收整枚槽**（= 不解包），一处问句
                // 两站同归 —— 这里撤回解包，`builtin_fixup` 那一站照着同一问句把 callee 换成
                // 收槽的出口 `vb6_StrPtrVar`。撤掉的病形是 `vb6_StrPtr(vb6_VariantToString(v))`：
                // 每次调用现造一枚 BSTR 把地址交出去、那枚串没人回收 (两台实测 1089536/909312
                // 字节每 18000 次；真语料 41 处)。⚠ 这一问**看实参不看位号** —— 同一个
                // `vb6_StrPtr` 在全语料另有 1478 处交的是普通 String 变量，按位号无条件答槽
                // 会把它们全打成 C2440 (读数与理由见 cgen_util_type.cpp 那一问)。
                if (rtParamType == "BSTR" && node.positional[i]
                    && builtinWantsRawSlotFromVariant(callee, node.positional.size(), i,
                                                      *node.positional[i])) {
                    rtParamType = "vb6_VARIANT";
                }
                if (callee == "vb6_InStrV" && rtParamType == "vb6_VARIANT") {
                    if (node.positional[i]
                        && (node.positional[i]->kind == ASTNodeKind::MemberAccessExpr
                            || node.positional[i]->kind == ASTNodeKind::WithMemberExpr)
                        && inferExprType(*node.positional[i]) == Vb6Type::String) {
                        const std::string wrapped = wrapToBSTR(argVal, *node.positional[i]);
                        if (!wrapped.empty()) argVal = wrapped;
                    }
                    if (!isVariantSlot(argVal, node.positional[i].get())) {
                        argVal = boxToVariant(node.positional[i].get(), argVal);
                    }
                }
            }
            if (!rtParamType.empty() && rtParamType != "vb6_VARIANT"
                 && rtParamType != "vb6_VARIANT*") {
                // 账 #305 §B173 (第六十四刀): 「这枚实参是不是整只槽」在本文件里由**两条臂**
                // 回答 —— 上面那条 Fix 029「形参类型已知」的臂先问 AST (`isDefinitelyVariantExpr`)
                // 再问文本; 这一臂 (内置/运行时, calleeParams 空或档为 Variant) 此前**只问文本**。
                // 同一枚 UDT 的 Variant 成员 `u.UV` 因此两种命运: `Left`/`Len`/`Replace`/`Val`
                // 在 builtin_funcs.inc 里带**类型化形参表** ⇒ 落上臂 ⇒ 被 AST (Fix 090l) 认出 ⇒
                // `vb6_VariantToString(u.UV)`; 而 `InStr` 只登记返回档 (`addBuiltinFunc("InStr",
                // Vb6Type::Long)`, 形参表为空因为 start 可选) ⇒ 落这一臂 ⇒ 文本认不出 ⇒ 裸
                // `vb6_InStr(1, u.UV, …)` = cl C2440 (vb6_VARIANT → BSTR), x64/x86 都编不过。
                // 口径 = §B147「改道吃 AST ∪ 文本」: 下面那三枚手抄 (COM 前缀 / knownVariantVars_
                // / Fix 089i 符号返回档) 全是 AST 那一位已覆盖的子集, 刻意**留着**当并集的另一半,
                // 撤它们要另一格读数 (089i 对模块 Function 的 Unknown 档比 AST 宽)。
                // 账 #305 第二百四十九刀: 这一臂与上面那条「形参类型已知」的臂同问一件事 ——
                // 形参按**值**要这一发而它走的是交回对象的出口 ⇒ 先换成同元的通用出口 (理由与
                // 那位主人都在 cgen_util_com.cpp)。这一臂的「形参是不是对象指针」问的是 C 档:
                // 那张运行时签名表里唯一交回对象的是 `void*` (vb6_UnloadForm), 它照旧收裸指针。
                if (rtParamType != "void*") {
                    std::string twin249b = comValueTwinForObjectReadExpr(argVal);
                    if (!twin249b.empty()) argVal = twin249b;
                }
                // 账 (prjNewAniGif ucGIF.LoadGIF): 定长串交进 BSTR 形参要换算 —— 但只能走
                // wrapToBSTR 那本账: 它**只认成员访问** (UDT 定长串字段的 C 类型是 char[N])。
                // 裸定长串变量 (`Dim s As String * 255`) 在 C 侧仍是 BSTR 模型, 再包一次就是
                // 把 BSTR 当 char* 解 —— tests/strnul_drive 的 InStr(strDrives, Chr$(0)) 立刻
                // 变 False, ClsTreeExplorer 的驱动器列表也跟着空。
                if (rtParamType == "BSTR" && node.positional[i]
                    && (node.positional[i]->kind == ASTNodeKind::MemberAccessExpr
                        || node.positional[i]->kind == ASTNodeKind::WithMemberExpr)
                    && inferExprType(*node.positional[i]) == Vb6Type::String) {
                    std::string wrapped474 = wrapToBSTR(argVal, *node.positional[i]);
                    if (!wrapped474.empty()) argVal = wrapped474;
                }
                // P2 (A7): 本臂的提取/退让只对整只槽成立 (数组本体由 !isArr 排除)。
                bool argIsVariant = isVariantSlot(argVal, node.positional[i].get());
                // Fix 113c: 实参是裸 COM 结果 (void* 承载 COM VARIANT*) 时, 语义即
                // Variant — 必须判为 Variant 才能触发下方 Variant→具体类型提取
                // (vb6_VariantFromComResult + 按 rtParamType 提取). 否则 void* 裸传
                // 给 BSTR/String 形参 (如 UserControl.TextWidth(cAxisItem.Item(i)))
                // 在 C 层 void*→BSTR 隐式转换, 运行时把垃圾指针喂给
                // GetTextExtentPoint32W 崩溃 (Charts 2020 ucChartBar_DrawVertical).
                // 注意: 仅裸 vb6_ComCall/ComGetProp/ComCallByDispid (返回 void*, 承载堆上 VARIANT);
                // vb6_ComCallInt/BSTR/Double/Object 返回具体类型, 前缀不会匹配.
                // 此检测刻意不进 cExprIsVariant (Fix 113 已回退): 那样会让
                // vb6_ComCall 在 ByVal Variant 打包分支 (Fix 086) 被误判为"已装箱
                // vb6_VARIANT", 跳过 vb6_VariantFromValue 导致 void*→vb6_VARIANT C2440.
                if (!argIsVariant) {
                    // 账 #305 第二百四十九刀: 名单里撤掉交回对象指针的那枚出口 —— 上面已把它
                    // 换成通用出口那枚孪生 (void* 形参那一臂压根不换, 它也不该被当成堆 VARIANT).
                    bool argIsComRes113 =
                        (argVal.compare(0, 12, "vb6_ComCall(") == 0)
                        || (argVal.compare(0, 20, "vb6_ComCallByDispid(") == 0)
                        || (argVal.compare(0, 15, "vb6_ComGetProp(") == 0);
                    if (argIsComRes113) argIsVariant = true;
                }
                // 也检查已知 Variant 变量
                if (!argIsVariant && node.positional[i]->kind == ASTNodeKind::IdentifierExpr) {
                    auto& idArg = static_cast<IdentifierExpr&>(*node.positional[i]);
                    std::string argLower = idArg.name;
                    std::transform(argLower.begin(), argLower.end(), argLower.begin(), ::tolower);
                    if (knownVariantVars_.count(argLower)) argIsVariant = true;
                }
                // Fix 089i: 函数调用返回 Variant 的实参 (VB 未声明返回类型 =
                // Variant, 如 json_ParseErrorMessage(...) 作为 Err.Raise 的
                // Description) — cExprIsVariant 只查字符串前缀, 对
                // "vb6_<mod>_<fn>(...)" 用户函数调用文本不生效 → C2440.
                // 查被调函数符号的返回类型: kind Function/PropertyGet 且
                // returnType Variant → C 层返回 vb6_VARIANT, 需按参数类型提取.
                // 不匹配对象属性 (As Object → void*, returnType 非 Variant).
                if (!argIsVariant && node.positional[i]->kind == ASTNodeKind::IndexOrCallExpr) {
                    auto& callNode89i = static_cast<IndexOrCallExpr&>(*node.positional[i]);
                    if (callNode89i.callee
                        && callNode89i.callee->kind == ASTNodeKind::IdentifierExpr) {
                        std::string calleeLower89i =
                            static_cast<IdentifierExpr&>(*callNode89i.callee).name;
                        std::transform(calleeLower89i.begin(), calleeLower89i.end(),
                                       calleeLower89i.begin(), ::tolower);
                        // Fix 113d: 多态内置 IIf 的符号类型登记为 Variant
                        // (semantic_analyzer builtin_funcs.inc: addBuiltinFunc("IIf",
                        // Vb6Type::Variant)), 但 codegen 已按上下文发出**具体类型**
                        // 版本 vb6_IIfLong/vb6_IIfDouble/vb6_IIfBSTR — 三者 C 返回
                        // 类型分别是 int32_t/double/BSTR, 均**不是** vb6_VARIANT.
                        // 此处若仍按符号类型判为 Variant, 会对具体类型结果二次套
                        // vb6_VariantToLong/String 提取 → C2440
                        // (int32_t/double/BSTR → vb6_VARIANT). Charts 2020
                        // LabelPlus.PictureFromURL:
                        //   UserControl.AsyncRead sUrl, vbAsyncTypeByteArray, "URL",
                        //       IIf(UseCache, 0, vbAsyncReadForceUpdate)
                        //   → 原生成 vb6_VariantToLong(vb6_IIfLong(...)) C2440.
                        // 注: vb6_IIfVariant( 才是真正的 vb6_VARIANT, 仍需按符号
                        // 判为 Variant (用于 Variant→BSTR/数值 提取).
                        // 语义与 isDefinitelyVariantExpr 的 isPolymorphicBuiltin
                        // 一致 (iif/choose/switch), 此处仅针对已发射的 IIf 具体形态.
                        bool emittedConcretePoly89i =
                            argVal.rfind("vb6_IIfLong(", 0) == 0
                            || argVal.rfind("vb6_IIfDouble(", 0) == 0
                            || argVal.rfind("vb6_IIfBSTR(", 0) == 0;
                        if (!emittedConcretePoly89i)
                        for (const auto& [k89i, s89i] : symTab_.moduleScope()->symbols()) {
                            if (s89i->kind != SymbolKind::Function
                                && s89i->kind != SymbolKind::PropertyGet) continue;
                            if (s89i->lowerName != calleeLower89i) continue;
                            // 返回类型语义 Variant (VB 未声明返回 = Variant).
                            // 对象属性 As Object → void* (returnType Object),
                            // 不会误匹配; PropertyGet 的 Unknown 属性(可能 void*)
                            // 保守不包, 仅模块 Function 的 Unknown(未推断出类型但
                            // 模块函数 C 返回 vb6_VARIANT)才包.
                            bool retIsVar89i =
                                (s89i->type == Vb6Type::Variant
                                 || s89i->type == Vb6Type::Empty);
                            if (s89i->kind == SymbolKind::PropertyGet) {
                                if (retIsVar89i) argIsVariant = true;
                            } else if (retIsVar89i
                                       || s89i->type == Vb6Type::Unknown) {
                                argIsVariant = true;
                            }
                            break;
                        }
                    }
                }
                if (argIsVariant) {
                    // Fix 090c0: 实参是 COM 结果且被判定为 Variant —
                    // vb6_ComCall/vb6_ComGetProp 返回 void* (COM Variant 承载),
                    // 提取 (VariantToSafeArray1D 等期望 vb6_VARIANT 按值) 前需先
                    // vb6_VariantFromComResult 转为 vb6_VARIANT. 如 cLogs
                    // MakeLogContent: Join(CacheDatas(i), Span) — Collection 元素
                    // 是 Variant 数组 → 原生成 VariantToSafeArray1D(vb6_ComCall(...))
                    // → C2440 (无法从 void* 转换为 vb6_VARIANT).
                    // 精确前缀避免误伤 vb6_ComCallInt( (返回 int32) /
                    // vb6_ComGetStringProp( (返回 BSTR).
                    // 账 #305 第二百四十九刀: 同一份撤除的第二处 —— 交回对象指针的那枚出口既
                    // 已在上面换成孪生的通用出口 (非 void* 形参), 就再不可能以它的原形走到这里;
                    // 而 void* 形参那一臂要的正是那枚裸指针, 把它当堆 VARIANT 解 = 二次错读。
                    bool isComResultVal =
                        (argVal.find("vb6_ComCall(") == 0)
                        || (argVal.find("vb6_ComCallByDispid(") == 0)
                        || (argVal.find("vb6_ComGetProp(") == 0);
                    if (isComResultVal) {
                        argVal = "vb6_VariantFromComResult(" + argVal + ")";
                    }
                    if (rtParamType == "int32_t" || rtParamType == "int16_t"
                        || rtParamType == "uint8_t" || rtParamType == "LONG") {
                        argVal = "vb6_VariantToLong(" + argVal + ")";
                    } else if (rtParamType == "double" || rtParamType == "float") {
                        argVal = "vb6_VariantToDouble(" + argVal + ")";
                    } else if (rtParamType == "BSTR") {
                        // Fix 089k: 顶层表达式是否已是 BSTR — 原 049b 用
                        // argVal.find("vb6_BSTR") 子串包含判断, 对内部实参含
                        // vb6_BSTR_FromStr(...) 的用户函数调用 (如
                        // json_ParseErrorMessage(...)) 误判"已 BSTR" → 跳过
                        // vb6_VariantToString 包装 → C2440 (vb6_VARIANT→BSTR).
                        // 收紧为剥外层括号后的顶层前缀判断.
                        auto exprTopIsBstr = [](const std::string& s) -> bool {
                            std::string t = s;
                            while (t.size() >= 2 && t.front() == '(' && t.back() == ')') {
                                int depth = 0;
                                bool whole = true;
                                for (size_t k = 0; k < t.size(); k++) {
                                    if (t[k] == '(') depth++;
                                    else if (t[k] == ')') {
                                        depth--;
                                        if (depth == 0 && k < t.size() - 1) {
                                            whole = false;
                                            break;
                                        }
                                    }
                                }
                                if (!whole) break;
                                t = t.substr(1, t.size() - 2);
                            }
                            static const char* bstrTopPrefixes[] = {
                                "vb6_BSTR_",
                                "VB6_SA_AT(BSTR,",
                                // 已由 vb6_VariantToString 转换的结果必为 BSTR,
                                // 顶层识别避免二次包装 → C2440 (BSTR→vb6_VARIANT).
                                "vb6_VariantToString(",
                                // Fix 091h: 移除 "vb6_VariantFromComResult(" —
                                // 该函数返回 vb6_VARIANT (vb6rtl.h:918), 不是 BSTR.
                                // 旧前缀把 COM 属性结果误判为"已 BSTR" → 跳过提取 →
                                // C2440 "vb6_VARIANT → BSTR" (cTlsSocket 200 LenB,
                                // cToolsList 25 prop_let_Filter, cAesCBC 25 StrConv,
                                // Demo_Database 310/506/678 BSTR_Concat).
                                "vb6_BSTR_FromStr("};
                            for (auto* bp : bstrTopPrefixes) {
                                size_t bpl = strlen(bp);
                                if (t.compare(0, bpl, bp) == 0) return true;
                            }
                            return false;
                        };
                        if (!exprTopIsBstr(argVal)) {
                            // C30-11 第九十一刀: LenB 没有走上面那个 `paramBase == String` 的改道口
                            // （它在**运行时 C 签名表**里的那一格写的是 BSTR 宏的第一臂，而不是
                            // 内置函数的形参档），于是整只 VARIANT 槽到这一站才被折。同一句问一遍：
                            // 这枚调用的实参是整只槽、且它有无出变体口 ⇒ 改名 + 原样交槽。
                            // 不改名的话 `n = LenB(v)`（v=Null）发成 vb6_LenB(VariantToString(v))
                            // = 静默 0 / Err 0，真机与 Len 同一条 = 94 且目标不动。
                            const std::string vexit91 = nullFamilyVExitCName(node);
                            if (!vexit91.empty()) {
                                callee = vexit91;
                            } else if (callee == "vb6_Format" && i == 1
                                       && node.positional[i]
                                       && nullGuardBoxV255(node.positional[i].get(), argVal)
                                              == "vb6_VariantNull()") {
                                // §11.262 (第二百八十刀): format 串位收 Null ⇒ **94**（真机 P296 C2/C3），
                                // 宽松口会把它折成空串再当「无格式串」走默认转换（答 "5"）。
                                // 只认 Null 字面量；其余档逐字不变。
                                argVal = "vb6_CStrStrict(" + argVal + ")";
                            } else {
                                argVal = "vb6_VariantToString(" + argVal + ")";
                            }
                        }
                    } else if (rtParamType == "void*") {
                        // 账 (Outlook2013): `Unload <外部窗体名>` 的实参站在 call_arg_emit
                        // 已交出 vb6_form_hwnd_X() (裸 HWND 指针, 非 Variant 槽); 实参名是
                        // 窗体符号会被 argIsVariant 判真 → 旧路再包 vb6_VariantToObjectVal
                        // ⇒ void* 进 vb6_VARIANT* 形参 (C2440, frmMain:1504 ×3)。
                        bool formArg264u = false;
                        if (node.positional[i]
                            && node.positional[i]->kind == ASTNodeKind::IdentifierExpr
                            && (callee == "vb6_UnloadForm" || callee == "vb6_LoadForm")) {
                            formArg264u = knownFormModuleNames_.count(Symbol::toLower(
                                static_cast<IdentifierExpr&>(*node.positional[i]).name)) != 0;
                        }
                        if (!formArg264u) {
                            argVal = "vb6_VariantToObjectVal(" + argVal + ")";
                        }
                    } else if (rtParamType == "vb6_SafeArray1D*") {
                        // 账 #305 §B172 (第七十刀): UBound/LBound 的变体实参站换成**严格**提取。
                        //   真 VB6 IDE 读数: `UBound(nv)` / `UBound(Empty)` / `UBound(装 5 的 Variant)`
                        //   三格全是 13 Type mismatch；宽松版交回 NULL, 到 vb6_UBound 里只能报 9。
                        //   只认这两枚 callee —— 同一站还给 Join / ReDim 等用，那些格的读数不同
                        //   (Join(Null) = 94, ai/039 §11.35), 不能跟着一起换。
                        //   真数组但未分配不走这一站 (首参不是槽), 仍旧 9 (口径未动)。
                        if (callee == "vb6_UBound" || callee == "vb6_LBound") {
                            argVal = "vb6_VariantToSafeArray1DStrict(" + argVal + ")";
                        } else {
                            argVal = "vb6_VariantToSafeArray1D(" + argVal + ")";
                        }
                    }
                }
            }
        }
        // 账 #433 §B207 (第一百零五刀): 文本实参进**日期形参**这一问 —— 两条臂都答不了它, 所以
        //   这一条**刻意落在两条臂之外**(它们各自都以 `argIsVariant` 为闸), 一处答两臂的实参。
        //   病形 = `As String` 变量直递进 `double` date 形参 = cl C2440, 承面 9 处(逐形实测,
        //   尺 `.build/k672_k103_readings.md` 同形; 本刀九处全部复现)。
        //   ⚠ 为什么「是不是日期形参」不能拿 `rtParamType == "double"` / `paramBase == Double`
        //   当判据: C 侧日期与数值都是 double, 而**引擎对文本实参的答案按 builtin 分两种** ——
        //   `FormatDateTime("46027",0)` = 2026/1/5(日期解析)、`Sqr("4")` = 2(数值折算)
        //   (cscript 实测, 尺 `.build/k207d_fdt.vbs`)。照 C 签名反推会把后者一起误伤
        //   (这正是 §B174 教训① 的同一形状, 所以另立一位权威而不是复用签名)。
        //   两个来源各有各的权威, 这里合成一处问:
        //     ① 带类型化形参表的那族(Year/Month/Day/Weekday/DateAdd/DateDiff/DatePart) ——
        //        权威 = 上面那条臂自己的 `calleeParams[i].type == Vb6Type::Date`(Fix 090r 那档);
        //     ② 没有类型化形参表的那族(FormatDateTime) —— 权威 = `builtinNoParamTableFormalIsDate`
        //        (§B206 补进 kNoTableFormalKinds176, 这一位是它答的 "double")。
        //   出口是 `vb6_CDate` 而不是账本原候选的 `vb6_DateValue`: 引擎对这一位是**宽松**的
        //   —— 纯数字文本按序列号("46027"→2026/1/5, 连 "-5"→1899/12/25 都收), 认不出才报 13;
        //   `vb6_CDate` 与引擎逐格相同, 而 `vb6_DateValue`(→`vb6_DateParse`)**严格**,
        //   `DateValue("46027")` 引擎也报 13 —— 用它会把合法实参判死(本刀开工前量完否掉的)。
        if (!isByRef && node.positional[i]
            && inferExprType(*node.positional[i]) == Vb6Type::String) {
            const bool dateParamFromTable433 =
                (i < calleeParams.size() && calleeParams[i].type == Vb6Type::Date);
            const bool datePosFromList433 =
                builtinNoParamTableFormalIsDate(callee, node.positional.size(), i);
            if (dateParamFromTable433 || datePosFromList433) {
                // `vb6_CDate` 的 C 形参是 `vb6_VARIANT`(vb6rtl_builtin.h:358), 所以文本实参
                // 要先装箱 —— `vb6_VariantFromValue` 的 _Generic 按 BSTR 档交 vb6_VariantString
                // (标量→Long/Int/Double、BSTR→String, 见 vb6rtl_variant.h 那张表)。
                // ⚠ 别直接发 `vb6_CDate(<BSTR>)`: 那是反向 C2440(BSTR→vb6_VARIANT), 本刀先踩过。
                argVal = "vb6_CDate(vb6_VariantFromValue(" + argVal + "))";
            } else if (builtinNoParamTableFormalWantsNumericFold(callee, node.positional.size(), i)) {
                // 账 #434 §B208 (第一百零六刀): 同一格问句的**另一半** —— 数值形参吃文本实参
                // (Sqr(s) / Abs(s) / Int(s) … 与 DateAdd 的位 1), 改前同样是裸 BSTR 直递 = C2440。
                // 出口 `vb6_CDbl`(不是 vb6_CDate, 也不是 vb6_Val): 引擎判别格 `Sqr("2026/1/5")`
                // = **err13** —— 日期串进数值形参要报错; 用 CDate 会把它折成序列号 46027 再开方。
                // `vb6_Val` 是 Val 的宽松语义(遇非数字就停、永不报错), 与引擎那一格要的 13 相反。
                // 八格与引擎逐格相同 (cscript 尺 .build/k434_oracle.vbs), 含区域化数字("1,234.5")
                // 与前后空白(" 42 ")两格 —— 那两格是「引擎收」的证明, 换成手写解析就答不出。
                argVal = "vb6_CDbl(vb6_VariantFromValue(" + argVal + "))";
            }
        }
        // Fix 113j: ByRef **Variant** 形参 + 具体类型左值实参归一.
        // 很多 .ctl 的辅助函数写成 `text As Variant` (无 ByVal → ByRef), C 形参
        // 是 vb6_VARIANT*. 若实参是 BSTR/Long/Double 之类**具体的左值**
        // (UDT 字段 / me->字段 / VB6_SA_AT(...).field), 前面 ByRef 链只发出
        // &(左值) → 类型是 BSTR*/int32_t*, 被调方按 VARIANT 解析 → vt 与数据字段
        // 全部错位 → 文本渲染成一排"豆腐块"空框.
        //   Charts 2020 ucTreeMaps.DrawText(text As Variant):
        //     DrawText hGraphics, m_Serie(i).SerieName, ...
        //   原生成 vb6_ucTreeMaps_DrawText(..., &(VB6_SA_AT(...).SerieName), ...)
        //   = BSTR* 传进 vb6_VARIANT* 形参.
        // 这里按实参 VB 类型改发字段式 VARIANT 复合字面量.
        // 实参本身就是 Variant 左值时 inferExprType 返回 Variant → 不匹配任何
        // 分支, 保持原 &(x) 不变 (这是正确的, 不能破坏).
        // 账 #305 §B162 (PD 冒烟第二刀): ByRef Variant 形参 + **数组实参**的 `&名字` 形。
        // 113j 只认 `&( … )` 那一形；而数组实参在 ByRef 发射站走「局部指针变量」那一臂
        // (`argVal = "&" + innerName`)，于是裸 `&b` 直接当 VARIANT* 用：被调方按
        // `VarPtr(arr)+8` 读 offset 8，读到的是相邻栈槽/垃圾（往往是 0）。
        // 实测 PhotoDemon 启动：pdFSO.FileSaveAsText 的 `Dim fileBytes() As Byte` →
        // Strings.UTF8FromStrPtr(ByRef dstUtf8() As Byte) →
        // `VBHacks.IsArrayInitialized(dstUtf8)` ⇒ 0xC0000005 @ vb6_di_GetMem4 (读 0)。
        // 过程数组形参的 C 形是 `vb6_SafeArray1D**`，描述符是 `(*p)`、回写槽就是 `p` 本身；
        // 局部/模块数组的 C 形是描述符指针，描述符就是名字、回写槽是 `&名字`。
        if (isByRef && i < calleeParams.size()
            && calleeParams[i].type == Vb6Type::Variant
            && argVal.size() > 1 && argVal[0] == '&' && argVal[1] != '(') {
            const std::string nmB162 = argVal.substr(1);
            bool bareB162 = !nmB162.empty();
            for (size_t ci = 0; bareB162 && ci < nmB162.size(); ++ci) {
                const unsigned char ch = (unsigned char)nmB162[ci];
                if (!(std::isalnum(ch) || ch == '_')) bareB162 = false;
            }
            if (bareB162) {
                std::string nmLowerB162 = nmB162;
                std::transform(nmLowerB162.begin(), nmLowerB162.end(), nmLowerB162.begin(), ::tolower);
                std::string descB162, wbB162;
                Vb6Type elemB162 = Vb6Type::Variant;
                bool isArrB162 = false;
                if (currentProc_) {
                    for (const auto& pB162 : currentProc_->P().params) {
                        std::string pnB162 = pB162.name;
                        std::transform(pnB162.begin(), pnB162.end(), pnB162.begin(), ::tolower);
                        if (pnB162 != nmLowerB162) continue;
                        if ((static_cast<uint16_t>(pB162.type)
                             & static_cast<uint16_t>(Vb6Type::Array)) != 0) {
                            descB162 = "(*" + nmB162 + ")";
                            wbB162 = nmB162;
                            elemB162 = static_cast<Vb6Type>(static_cast<uint16_t>(pB162.type)
                                & ~static_cast<uint16_t>(Vb6Type::Array));
                            isArrB162 = true;
                        }
                        break;
                    }
                }
                if (!isArrB162 && knownArrays_.count(nmLowerB162)) {
                    descB162 = nmB162;
                    wbB162 = "&" + nmB162;
                    auto itElem = arrayElemTypes_.find(nmLowerB162);
                    elemB162 = (itElem != arrayElemTypes_.end())
                                   ? itElem->second
                                   : resolveReDimElemType(nmLowerB162, nullptr);
                    isArrB162 = true;
                }
                if (isArrB162) {
                    std::string tmpB162 = "_vb6_arrarg_" + std::to_string(ansiCounter_++);
                    c_.emitLine("vb6_VARIANT " + tmpB162 + " = vb6_VariantArrayTyped("
                                + descB162 + ", " + mapSaElemType(elemB162)
                                + ");  /* 账 §B162: ByRef Variant 数组实参装箱 (过程形参/数组载体) */");
                    c_.addPostLine("vb6_VariantArrayWriteBack(&" + tmpB162 + ", " + wbB162
                                   + ");  /* 账 §B162 补: ByRef Variant 数组实参回写 */");
                    argVal = "&" + tmpB162;
                }
            }
        }
        if (isByRef && i < calleeParams.size()
            && calleeParams[i].type == Vb6Type::Variant
            && argVal.size() > 3 && argVal.compare(0, 2, "&(") == 0
            && argVal.back() == ')') {
            Vb6Type argT113j = inferExprType(*node.positional[i]);
            std::string inner113j = argVal.substr(2, argVal.size() - 3);
            // 账 #305 §B161 (PD 冒烟刀): 实参是**数组载体**时不能按元素档装箱。
            // 本条 113j 原来照 inferExprType 分档，而它对**类字段数组** (`me->m_X`) 答的是
            // Long (未知成员缺省) ⇒ 发 `.vt=VT_I4, .lVal=(int32_t)(me->m_X)`：x86 上 parray 槽
            // (偏移 8) 就是被截断的字段指针，字段为 NULL 时是 0 ⇒ 被调方
            // `GetMem4 VarPtr(arr)+8` 取到 0、第二次 GetMem4(0) 直接 AV。实测 PhotoDemon
            // 启动: 0xC0000005 @ vb6_di_GetMem4 ← VBHacks_IsArrayInitialized ← pdDIB_SuspendDIB
            // (m_SuspensionBuffer 是 Private …() As Byte)。数组走带声明元素档那一口 + 回写。
            Vb6Type elem113j = Vb6Type::Variant;
            std::string innerLs113j = inner113j;
            std::transform(innerLs113j.begin(), innerLs113j.end(), innerLs113j.begin(), ::tolower);
            std::string keyLs113j = innerLs113j;
            if (keyLs113j.compare(0, 4, "me->") == 0) keyLs113j = keyLs113j.substr(4);
            bool isArr113j = classFieldArrayArgElem(inner113j, &elem113j);
            if (!isArr113j && isArrayCarrierArgName(keyLs113j, inner113j)) {
                isArr113j = true;
                elem113j = resolveReDimElemType(keyLs113j, nullptr);
            }
            if (isArr113j) {
                std::string tmpArr113j = "_vb6_arrarg_" + std::to_string(ansiCounter_++);
                c_.emitLine("vb6_VARIANT " + tmpArr113j + " = vb6_VariantArrayTyped("
                            + inner113j + ", " + mapSaElemType(elem113j)
                            + ");  /* 账 §B161: ByRef Variant 数组实参装箱 (类字段/载体) */");
                c_.addPostLine("vb6_VariantArrayWriteBack(&" + tmpArr113j + ", &" + inner113j
                               + ");  /* 账 §B161 补: ByRef Variant 数组实参回写 */");
                argVal = "&" + tmpArr113j;
            } else if (argT113j == Vb6Type::String) {
                argVal = "(&(vb6_VARIANT){.vt=VT_BSTR, .bstrVal=" + inner113j + "})";
            } else if (argT113j == Vb6Type::Long || argT113j == Vb6Type::Integer
                       || argT113j == Vb6Type::Byte) {
                argVal = "(&(vb6_VARIANT){.vt=VT_I4, .lVal=(int32_t)(" + inner113j + ")})";
            } else if (argT113j == Vb6Type::Double || argT113j == Vb6Type::Single
                       || argT113j == Vb6Type::Currency || argT113j == Vb6Type::Date) {
                argVal = "(&(vb6_VARIANT){.vt=VT_R8, .dblVal=(double)(" + inner113j + ")})";
            } else if (argT113j == Vb6Type::Boolean) {
                argVal = "(&(vb6_VARIANT){.vt=VT_BOOL, .boolVal=(int16_t)(" + inner113j + ")})";
            }
        }
        // Fix <vbeclipse> <VBFlexGridDemo>: 形参 C 类型是 `vb6_ComIface_X*` (VB
        // `As SomeInterface`, 从 TLB 或工程接口来)，而实参是 void* (VB `As Object`
        // 后期绑定值) 时，显式补一层 (T*) —— cl 19.29 静默隐式转 void*→typed*,
        // cl 19.51 直接 C2172 "actual parameter is not a pointer" (VTableHandle.bas
        // `Call ReplaceIOleControl(This)` 六处一次爆红)。VB6 语义本就是 Object →
        // Interface 的 QI 转换，这里做的是**类型层的显式化**，不改运行期行为。
        // 判据走 cParamTypedComIfaceCType (全局 symTab_.lookup)，与 wrap guard
        // 那三条同源 —— cTypeForDeclaredTypeName 走 mapTypeRef 只看当前模块，
        // CI 上 TLB 接口挂全局那一份查不到, 会兜底成 void* (dbg210 实测)。
        if (i < calleeParams.size() && !isByRef) {
            const std::string ifaceCT = cParamTypedComIfaceCType(calleeParams[i]);
            if (!ifaceCT.empty()) {
                if (argVal.rfind("(" + ifaceCT + ")", 0) != 0) {
                    argVal = "(" + ifaceCT + ")" + argVal;
                }
            }
        }
        // 账 #305 §B218 (甲) 腿⑤ 第二格 (第一百三十七刀): 形参槽收工程类实例指针、实参自带一枚
        // 移交来的对价 (`New <类>` / 被调方返回槽交回来的那一枚) ⇒ 这一站先落一枚自己的临时量,
        // 调用行之后当场交回 —— 修前这一枚没有任何一站退 (实测 Q1-term=0, VB6 答 3)。
        // 问句与发码都只在那一位主人里答 (见 cgen_com.cpp); ByRef 那一支在
        // cgen_expr_call_arg_emit.inc 的 092r 分支已落临时, 那边登记交回, 这里只管 ByVal。
        if (!isByRef && i < calleeParams.size() && i < node.positional.size()
            && node.positional[i]) {
            const std::string clsArg136 = cParamClassPtrType(calleeParams[i]);
            if (!clsArg136.empty()
                && argHandsOverProjectRef(*node.positional[i], clsArg136)) {
                const std::string tmpArg136 = classSlotTempName(clsArg136, tempCounter_++);
                c_.addPending(clsArg136 + " " + tmpArg136 + " = " + argVal + ";");
                registerClassArgRefHandback(clsArg136, tmpArg136);
                argVal = tmpArg136;
            }
        }
        /* 站点: .ctl 里 `Call mIOleInPlaceActivate.InitIPAO(m_uIPAO, Me)` /
           `SetIPAO(m_uIPAO, Me)` (ucSegmentedControl.ctl:1807/1851)。
           C3 的进程内 UserControl 宿主模型里, `me` 是**裸实例结构体** (首字段 __comObj
           恒为 NULL), 没有 OLE 身份对象; 真实 VB6 这一格交的是控件自己的 IUnknown。
           把裸结构体递给 `As Object` 形参 ⇒ 下游 `ObjPtr(Ctrl)` 交回结构体地址 ⇒
           DispCallFunc 把首字段当 vtable 解引用 ⇒ AV read at 0 (实测 C3 产物启动即崩)。
           按宿主模型既有口径: 无 OLE 身份 ⇒ 交 NULL。mIOleInPlaceActivate 的两个入口
           都用 `If pInterface <> 0&` 守着, 于是这段 IPAO 钩子成为 no-op —— 它只服务于
           "把容器加速键转发进来", 与 UC 的绘制/命中/生命周期无关 (无容器 EXE 模式)。
           只认**设计器模块里整枚 `Me` 作实参**这一格 (C 文本恰为 me / &me), 不碰
           `Me.成员` 与其它实参 —— `me->x` 那种形态的 C 文本是 me->x, 不会命中。 */
        /* 只认 IPAO 钩子的两个入口 (InitIPAO / SetIPAO) —— 必须按**被调名**钉住。
           早先按"整枚 Me 作实参"裸判, 把 VBFlexGridDemo 里其它 `Something(Me)`
           也一并交成 NULL, 该工程启动即 0xC000041D (实测 A/B)。 */
        std::string ipalow;
        if (node.callee) {
            if (node.callee->kind == ASTNodeKind::IdentifierExpr)
                ipalow = Symbol::toLower(static_cast<IdentifierExpr&>(*node.callee).name);
            else if (node.callee->kind == ASTNodeKind::MemberAccessExpr)
                ipalow = Symbol::toLower(static_cast<MemberAccessExpr&>(*node.callee).memberName);
        }
        const bool isIpaoHook = (ipalow == "initipao" || ipalow == "setipao");
        if (isDesignerModule_ && isIpaoHook && (argVal == "me" || argVal == "&me")) {
            /* ByRef 那一档必须交**指向 NULL 的槽**而不能交裸 0 —— 被调方 `Ctrl` 是
               void**, 函数体里 `ObjPtr(Ctrl)` 发成 `vb6_ObjPtr((*Ctrl))`, 交 0 就成了
               解引用空指针 (实测 av read 0)。交 &(void*){0} 时 (*Ctrl) == NULL ⇒
               ObjPtr 答 0 ⇒ Invoke 的 `If pInterface <> 0&` 整段跳过。 */
            argVal = isByRef ? "&(void*[1]){0}" : "(void*)0";
        }
        // 第一百零二刀 (§11.80): 首枚命中之前的实参（含命中那枚）逐枚提升成临时量，
        // 每枚求值前比一次序号 —— 真机 I1（gN=0）/ I2（gN=1）量的就是这个顺序。
        // 地址实参 (&x) 求值无副作用也不会报错，直接留在调用里。
        // 第一百九十一刀 (§11.174): 上界改取**最后一枚可 raise** 的实参 (stmtCallArgLastRaise_),
        // 并且**简单左值**的 ByRef 实参不提升 —— 它本来就是地址 (`&x`), 提升成临时量会把
        // 被调方的写回丢到 `_agN` 上。但 ByRef 里那些**复合表达式**(晚绑定读 / 调用 /
        // 复合字面量)仍要提升: 不提升就等于把它们挪到守卫**内**的调用里, raise 之后
        // 调用照进 (b250 那格就是这个形状 —— 跳过提升会把神谕里"已修"的那行打回"病形").
        bool simpleByRefLvalue = false;
        if (isByRef && i < node.positional.size() && node.positional[i]) {
            // 只认**裸变量**。成员访问不在此列: `o.NoSuchProperty` 晚绑定读也是
            // MemberAccessExpr, 它**会 raise** —— 当成左值跳过提升, 就会把守卫里的
            // "raise 即不进入" 打回病形 (b250 那格正是如此)。
            simpleByRefLvalue = (node.positional[i]->kind == ASTNodeKind::IdentifierExpr);
        }
        // Load/Unload 控件数组元素: 实参形状本身就是 vb6_CtrlArr_GetAt(...)，不能被
        // 提升成 _agN 临时量（后面的 builtin_fixup 只认这个形状来改发 CtrlArr_Load/Unload）。
        const bool ctrlArrLoadArg102 =
            (callee == "vb6_LoadForm" || callee == "vb6_UnloadForm")
            && argVal.rfind("vb6_CtrlArr_GetAt(", 0) == 0;
        if (!ctrlArrLoadArg102 && !stmtCallArgSerial_.empty() && (int)i <= stmtCallArgLastRaise_
            && argNestDepth_ == 1
            && !simpleByRefLvalue
            && !(argVal.size() > 1 && argVal[0] == '&')) {
            // 第一百九十一刀 (§11.174): 值已经被转成指针/句柄的实参（`ByVal … As Any` /
            // `LongPtr` / 接口视图）不许再套 Variant 聚合提升 —— 那会写出
            // `vb6_VARIANT _asX = (void*)…` = C2440（VBFlexGrid MainForm 的
            // `OleCreatePropertyFrame … Pages.pElems` 实测，x86 编译红）。
            const bool argIsPointerish =
                   (argVal.size() >= 6 && argVal.compare(0, 6, "(void*") == 0)
                || (argVal.size() >= 10 && argVal.compare(0, 10, "(intptr_t)") == 0)
                || (argVal.size() >= 9 && argVal.compare(0, 9, "(vb6_ivr") == 0);
            // 已经是地址的实参（`&x` 的括号形 `(&(float){…})`）不能提进**值**临时量：
            // `float _ag = (&(float){…})` 是 C2440（Charts 2020 Form2 实测）。
            // Variant 聚合那一臂不在此列 —— 它提的是 `vb6_VariantCopy(&_agN, …)`。
            const bool argIsAddrLiteral =
                   (argVal.size() >= 2 && argVal.compare(0, 2, "(&") == 0);
            std::string gtyp102 = "int32_t";
            if (i < calleeParams.size() && !calleeParams[i].isParamArray) {
                gtyp102 = mapType(calleeParams[i].type);
            } else if (i < node.positional.size() && node.positional[i]) {
                gtyp102 = mapType(inferExprType(*node.positional[i]));
            }
            // 账 #b823 (BSNOWCALC 簇 C 闸 ii): 内建调用 (calleeParams 未填, 如
            //   Clipboard.SetText Val(lbL.Caption)) 的抬升临时量, 类型走了原始实参
            //   推断 (Val→double), 但 argVal 早已按 String 形参串化成 vb6_CStrDbl/
            //   vb6_CStr(…) (BSTR) → 存 BSTR 进 double 临时量 C2440。临时量类型必须
            //   跟"实际存入的值"走。仅当前 C2440 形态: 值为 BSTR 返回式且算出的是数值型
            //   → BSTR。非数值 (void*/struct/已是 BSTR) 一律不动 → 既有工程零漂移。
            {
                bool valIsBstr102 =
                       argVal.rfind("vb6_CStrDbl(", 0) == 0
                    || argVal.rfind("vb6_CStr(", 0) == 0
                    || argVal.rfind("vb6_BSTR_", 0) == 0
                    || argVal.rfind("vb6_VariantToString(", 0) == 0;
                bool gtypNum102 =
                       gtyp102 == "double"  || gtyp102 == "float"
                    || gtyp102 == "int32_t" || gtyp102 == "uint32_t"
                    || gtyp102 == "int64_t" || gtyp102 == "uint64_t"
                    || gtyp102 == "int16_t" || gtyp102 == "uint16_t";
                if (valIsBstr102 && gtypNum102) gtyp102 = "BSTR";
            }
            // b935: 带 On Error Resume Next 的实参提升. b931 把含裸 COM 读的算术改发
            // vb6_VarAddV/SubV/MulV/DivV(...) (C 值整只 vb6_VARIANT), 但 AST 推断仍可能
            // 答数值 (Charts 2020 ClsResizer.cls: CallByName 实参 → double _ag = vb6_VarDivV(...);
            // ucSegmentedControl PropPagSC: VScroll1.Max/SmallChange setter 实参 → int ← Variant)。
            // 临时量必须按**实际 C 值类型**选 vb6_VARIANT, 否则 C2440.
            const bool valIsVariantResult102 =
                gtyp102 != "vb6_VARIANT" && isVariantSlot(argVal, nullptr);
            if (valIsVariantResult102) gtyp102 = "vb6_VARIANT";
            // 落不到标量/串/对象类型的（Variant / UDT）不提升，留着当登记缺口。
            if (gtyp102 != "vb6_VARIANT" && !argIsAddrLiteral) {
                if (!stmtCallArgEmitted_) {
                    c_.emitLine("const int32_t " + stmtCallArgSerial_ + " = vb6_ErrSerial();");
                    stmtCallArgEmitted_ = true;
                }
                std::string gtmp102 = "_ag" + std::to_string(tempCounter_++);
                c_.emitLine(gtyp102 + " " + gtmp102 + " = 0;");
                c_.emitLine("if (" + stmtCallArgSerial_ + " == vb6_ErrSerial()) { "
                            + gtmp102 + " = " + argVal + "; }");
                argVal = gtmp102;
            } else if (i < node.positional.size() && node.positional[i]
                       && ((mapType(inferExprType(*node.positional[i])) == "vb6_VARIANT")
                           || valIsVariantResult102)
                       // 第一百九十一刀 (§11.174): 聚合体提升**只留给晚绑定读**。
                       // 只是"会 raise"的实参（调用 / New / 算术）如果也走这一臂，
                       // 接口视图那种实参 (`vb6_argtmp_vb6_ivref_*`，C 类型是指针)
                       // 就会被写成 `vb6_VARIANT _asX = <指针>` —— C2440，
                       // 被调方收的也不是 Variant (b448 实测就是这个)。
                       && (exprHasLateBoundComRead(node.positional[i].get())
                           || valIsVariantResult102)
                       && !argIsPointerish
                       // 账 §56.59（C2440 桶 E）: 「实参推断成 Variant」不等于「实参的 C 值
                       // 就是一只槽」。`(o.Count + 100)` 这种算术因内含晚绑定读被测成
                       // Variant，但 C 值仍是 int/double；聚合提升会写出
                       // `vb6_VARIANT _asN = (<int>)` ⇒ C2440
                       // （PhotoDemon cFileDialogVista 1256/1261、FormMetadata 2568/2735）。
                       // 只放行 C 值本身就是槽的那一形；ByRef 的整枚聚合体
                       // `(&(vb6_VARIANT){...})` 也是「一只槽的地址」，同样放行
                       // （b250_vararg_guard_shape 钉的就是这一形）。
                       && (isVariantSlot(argVal, node.positional[i].get())
                           || argVal.find("(&(vb6_VARIANT){") != std::string::npos)) {
                // 判据用**实参自身**的 C 类型，不是形参声明的类型：内建调用的形参表会答
                // Variant（如 `ObjPtr(CurrControl)` 那一槽），而实参本身是 `void*` /
                // `vb6_cls_X*` —— 拿它初始化 vb6_VARIANT 就是 C2440，被调方要的也不是
                // Variant（实测 FlexGridX86: VisualStyles.c(162)/(195)/(197) C2440 +
                // 随之 C2172）。非 Variant 的实参照旧不提升。
                // 第一百零五刀 (§11.83): 聚合体（Variant）槽。真机 K 族量到与 Long 槽同一条
                // 规则（K1 gHit=0 / K2 gN=1 gHit=0 / K5 gHit=0）：「命中即整句中止」。
                // 聚合体不能 `= 0` 起手，但**可以声明**：vb6_VariantEmpty() 起手，
                // 深拷贝 vb6_VariantCopy 拿自己那一份所有权，调用结束后 vb6_VariantClear 归还。
                // ByRef 那一形交的是 `(&(vb6_VARIANT){...})` 临时量，提升后改交 `&_agN`。
                if (!stmtCallArgEmitted_) {
                    c_.emitLine("const int32_t " + stmtCallArgSerial_ + " = vb6_ErrSerial();");
                    stmtCallArgEmitted_ = true;
                }
                std::string gtmp102 = "_ag" + std::to_string(tempCounter_++);
                c_.emitLine("vb6_VARIANT " + gtmp102 + " = vb6_VariantEmpty();");
                if (isByRef) {
                    // ByRef 那一形交的本来就是 `(&(vb6_VARIANT){...})` 临时量（指针）。
                    c_.emitLine("if (" + stmtCallArgSerial_ + " == vb6_ErrSerial()) { vb6_VariantCopy(&"
                                + gtmp102 + ", " + argVal + "); }");
                } else {
                    // ByVal 那一形的 argVal **本身就是 vb6_VARIANT 值**，不能当复合字面量的首成员
                    // 初始化器（那是 vt/uint16_t）。先接进一枚局部量再深拷贝；这枚局部量同时
                    // 把「求值发生在守卫内」钉住（真机 K2 gN=1 / K3 gN=0）。
                    const std::string stmp102 = "_as" + std::to_string(tempCounter_++);
                    c_.emitLine("if (" + stmtCallArgSerial_ + " == vb6_ErrSerial()) { vb6_VARIANT "
                                + stmp102 + " = " + argVal + "; vb6_VariantCopy(&" + gtmp102
                                + ", &" + stmp102 + "); }");
                }
                stmtCallArgVarTemps_.push_back(gtmp102);
                argVal = isByRef ? ("&" + gtmp102) : gtmp102;
            }
        }
        // 账 #305 §11.160 (第一百七十七刀): ByVal Currency 形参在调用点就折到 4 位。
        // 出口只此一位 (currencyByValArgWrap): 与赋值站 §11.158 一样只问 RTL 的 vb6_CCur。
        if (!isByRef && !calleeIsBuiltin && !calleeIsDeclare && !calleeParamIsArray
            && i < calleeParams.size()) {
            argVal = currencyByValArgWrap(
                i < node.positional.size() ? node.positional[i].get() : nullptr,
                argVal, calleeParams[i].type, calleeParams[i].isByVal);
        }
        args.push_back(std::move(argVal));
    }

    // Fix 081c: For named-arg path, track which Optional params were actually passed
    // (before gap-filling sets filled[i]=true for padding params too)