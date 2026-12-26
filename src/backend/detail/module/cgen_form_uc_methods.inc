// cgen_form_uc_methods.inc - emitDesignerControlDecls 函数体片段：紧跟
// `cgen_form_uc_props.inc` 之后、`static const vb6_UserControlDesc vb6_<ctl>_ucHostDesc = {`
// 之前，发射 UserControl **自有 Public Sub 的按名桥**（表 + thunk）。
//
// Fix <vbeclipse> rev21. 为什么需要这一档（与 rev18 的 props 桥同族, 但缺了它
// **整个停靠区摆不出来**）:
//   工程里 `Set l_ucFolder = Controls.Item(id)` 之后调 `l_ucFolder.ShowView ViewId`
//   是**晚绑定**（工程自己把变量声明成 Variant），cgen 发的是
//     vb6_ComCall(实例, L"ShowView", {vb6_ComPackBSTR(ViewId)}, 1)
//   而宿主模型的方法分派（uc_hostmodel_call.inc）只有一张 **Win32 内建成员**表
//   （Refresh/Cls/Move/Show/Hide/ZOrder/…）—— `ShowView` 是 .ctl 里自己写的
//   Public Sub，不在那张表里 ⇒ 落进末尾"未知方法一律空实现"被**静默丢弃**。
//   实证 play78 (--arch x86): 5 处 `vb6_ComCall(ucFolder实例, L"ShowView", …)`
//   全落空 ⇒ ucFolder.ShowView 里那句 `l_View.View.Visible = True` 从未执行
//   ⇒ 所有视图窗体永远 Visible=False ⇒ ucFolder.ViewArea_Resize 的
//   `If .Visible Then .Move …` 闸门永闭 ⇒ 视图窗体停在 0x0 / 设计期尺寸
//   ⇒ **子面板空白**。与 rev20 的 ScaleWidth 隔离是两个独立缺陷（那是"读到别的
//   实例", 这是"根本没调"）, 两者都在同一条链上, 修 rev20 不解决本条。
//
// 这里为**能安全还原的 Public Sub** 各发一个 thunk, 再发一张 {名字, argc, fn} 表
// 交给 vb6_UserControlDesc.methods; 宿主模型在实例归一成 HWND **之前**查它
// (见 vb6_UcMethodDesc 注释 —— 必须排在 Refresh 之前, 因为同名时真 VB6 走用户写的那个)。
//
// ⚠ 为什么落在 emitDesignerControlDecls 而不是 emitFormFramework:
//   与 cgen_form_uc_props.inc 同因 —— cgen_base_generate_decl_pass.inc:39 里
//   `.ctl` 走的是 `else if (frmDesc) emitDesignerControlDecls(*frmDesc)` 分支。
//
// 判据（保守, 缺席即保持改动前行为 = 静默丢弃, 不会更糟）:
//   - 只收 `SymbolKind::Sub` / **无显式返回类型的 `Function`**（返回 Variant）。
//     Event（MouseDown/Click/…）由 desc 里既有的 mouseDown/… 槽转发, 不在此表。
//   - 形参必须**逐个**满足: ByVal + 标量（String/Long/Integer/Boolean/Double/
//     Single/Byte/LongPtr/Date）**或 rev31 新增的对象类**（Picture / Object /
//     工程类，见下面 rev31 注释）。ByRef 形参、Variant/UDT/数组/ParamArray 一律不发。
//     对象位的 argv 形态已实测确认（不是 VARIANT 值，是 GetProp 的裸 void*），
//     thunk 原样转发、不接管所有权。
//   - 有 Optional 形参时, 引擎按**实参个数**匹配（md->argc = 形参总数, 含 Optional）;
//     `_has_<name>` 标记按**全局约定统一追加到参数表末尾**（与 cgen_decl.cpp 的
//     makeParamList / cgen_expr_call_opt_pad.inc 同口径, rev33 修 —— 详见下面
//     call 构造处的注释: 按形参紧跟插入会与声明端错位一整段）。
//   - 只发 **最多 4 个形参**的（超过 4 个的桥收益低、代码量大, 缺席不改变症状）。

{
    struct UcMethPick {
        std::string name;
        std::string fn;                                       // 生成的 thunk 名
        bool        isFn = false;                             // 无类型 Function (返回 Variant)
        bool        isPropGet = false;                        // 带参 Property Get (按名/晚绑定调用)
        // G3: 返回槽的装箱形态 (0=原生就返回 vb6_VARIANT, 原样搬; 1=原生返回工程类
        // 裸实例指针; 2=原生返回 void* 的 COM 对象)。判据见下面 pick 段那格注释。
        int32_t     retBox = 0;
        // b717: retBox==4（标量返回）时的 VB6 标量类型名。必须存**VB 名**而不是
        // 从原生 C 类型反查：Boolean 与 Integer 的原生都是 int16_t，反查分不开，
        // 而 Boolean 装箱必须走 vb6_VariantBool（_Generic 会挑成 VT_I2）。
        std::string retVb;
        std::vector<std::string> paramVb;                     // 每形参的 VB6 标量类型名
        std::vector<std::string> paramC;                      // 每形参的 C 拆箱表达式类型
        std::vector<bool> byRef;                              // 每形参是否 ByRef (ucTreeView)
    };
    std::vector<UcMethPick> ucMeths;
    ucHostMethodCount_ = 0;

    // 标量类型名（VB6 拼写）→ C 拆箱表达式。与 cgen_form_uc_props.inc 的
    // vbScalarOfName / unboxUcSetter 同口径, 避免两处漂移。
    auto vbScalarOfName = [](const std::string& n) -> std::string {
        const std::string l = Symbol::toLower(n);
        if (l == "boolean" || l == "integer" || l == "long" || l == "longptr"
            || l == "byte" || l == "single" || l == "double" || l == "date"
            || l == "string") return l;
        return std::string();
    };
    auto vbScalarOfType = [](Vb6Type t) -> std::string {
        switch (t) {
            case Vb6Type::Boolean: return "boolean";
            case Vb6Type::Integer: return "integer";
            case Vb6Type::Long:    return "long";
            case Vb6Type::LongPtr: return "longptr";
            case Vb6Type::Byte:    return "byte";
            case Vb6Type::Single:  return "single";
            case Vb6Type::Double:  return "double";
            case Vb6Type::Date:    return "date";
            case Vb6Type::String:  return "string";
            default: return std::string();
        }
    };
    // 参数在 C 侧的类型（thunk 调原生 Sub 时按这个拆箱后传）。
    // String 用 `wchar_t*` 而不是 `BSTR` —— 生成代码的 TU 只 include <stdint.h>/
    // <wchar.h>/windows.h，BSTR 宏未必可见；C 里 BSTR 就是 wchar_t*，ABI 相同。
    auto cTypeOfVbScalar = [](const std::string& vb) -> std::string {
        if (vb == "boolean") return "int16_t";
        if (vb == "integer") return "int16_t";
        if (vb == "long" || vb == "longptr") return "int32_t";
        if (vb == "byte")    return "uint8_t";
        if (vb == "single")  return "float";
        if (vb == "double" || vb == "date") return "double";
        if (vb == "string")  return "wchar_t*";
        return std::string();
    };
    // (const vb6_VARIANT*) → 上面那个 C 类型。String 走 vb6_ho_variantToBstr（**借
    // 用** BSTR: 不新建、不 VariantClear、不 SysFreeString —— 生命周期归调用方那个
    // 实参 Variant, 与 rev18 props 桥的 String setter 同取舍）。
    auto unboxArg = [](const std::string& vb, int32_t idx) -> std::string {
        const std::string a = "(*(vb6_VARIANT*)argv[" + std::to_string(idx) + "])";
        if (vb == "boolean") return "(int16_t)vb6_VariantToBool(" + a + ")";
        if (vb == "integer") return "(int16_t)vb6_VariantToLong(" + a + ")";
        if (vb == "long" || vb == "longptr") return "vb6_VariantToLong(" + a + ")";
        if (vb == "byte")    return "(uint8_t)vb6_VariantToLong(" + a + ")";
        if (vb == "single")  return "(float)vb6_VariantToDouble(" + a + ")";
        if (vb == "double" || vb == "date") return "vb6_VariantToDouble(" + a + ")";
        if (vb == "string")  return "vb6_ho_variantToBstr(argv[" + std::to_string(idx) + "])";
        return std::string();
    };
    // Fix <vbeclipse> rev31/rev34: 对象形参的拆箱。
    //
    // ⚠ argv[i] 对**对象位**不是 VARIANT 值本身, 而是 `vb6_ComGetProp` 之类返回的
    //   **裸指针** (指向一个 VARIANT)。实测生成的 C (`ucFolder.c`):
    //     vb6_ComCall(…, L"Add", {BSTR, BSTR, vb6_ComGetProp(…, L"Icon"), BSTR}, 4)
    //   第三个实参**没有**经过 vb6_ComPackValue —— 它就是 GetProp 的 void* 返回。
    //   rev26 就是在这里按"值"解而崩的 (0xC0000374)。
    //
    // Fix <vbeclipse> rev34: 但**不能**把这个裸指针原样当对象指针转发。
    //   argv[i] 的类型是 `VARIANT*`, 而原生形参 (`vb6_ComIface_Picture*` /
    //   `vb6_cls_X*`) 要的是**对象指针** —— 两者差一层解引用。rev31 原样转发后:
    //     ucTabStrip.Add 的 `Optional Icon As Picture` 位收到一个指向 VARIANT 的指针,
    //     `vb6_ucTab_prop_set_Icon` → `vb6_SetControlPictureFromCom(hwnd, NewIcon)`
    //     把 VARIANT 当 IPicture 调 `lpVtbl->…` ⇒ **0xC0000005**。
    //   正确口径: 按 `vb6_VARIANT` 读出 vt, vt==Dispatch 才取 pdispVal ——
    //   与 `vb6_VariantToObjectVal` (vb6rtl.c) 同款, 但**按值**收参以兼容
    //   `argv[i]` 这个右值。vt 不对 (Empty/Null/取不到) ⇒ NULL, 原生侧判空即可。
    //   **不接管所有权**: argv 是引擎 `vb6_ComCall` 建的实参, 生命周期归它。
    //
    // 用现成的 `vb6_VariantToObjectVal`（vb6rtl_variant.h:280, 按值收 vb6_VARIANT,
    // 内部判 vt==vb6_vtDispatch 才给 pdispVal）而不是手写 `(vt==9 ? pdispVal : 0)`:
    //   - `argv[i]` 是右值（GetProp 的返回值），`vb6_VariantToObject` 要左值，取不了址
    //     —— 这正是 Fix 029 加 `…Val` 按值版的原因；
    //   - 少一处魔数就不会漂（`vb6_vtDispatch=9` 与 Windows `VT_DISPATCH=9` 同值，
    //     但语义归属不同，写死数字会掩盖"这到底是哪套 vt"这个问题）。
    //   生成的 TU 里该函数已在用（Perspective.c / SubClass.c 的 `l_Folder = …`），
    //   声明可见，无需额外 extern。
    auto unboxObject = [](int32_t idx) -> std::string {
        return "vb6_VariantToObjectVal(*(vb6_VARIANT*)argv[" + std::to_string(idx) + "])";
    };

    if (symTab_.moduleScope()) {
        for (auto& kv : symTab_.moduleScope()->symbols()) {
            Symbol* ps = kv.second.get();
            if (!ps) continue;
            if (ps->kind != SymbolKind::Sub && ps->kind != SymbolKind::Function
                && ps->kind != SymbolKind::PropertyGet) continue;
            if (ps->access != AccessLevel::Public) continue;
            // b939: 带参 Public Property Get 也要进按名方法表。
            // 0 参 Property Get 已由 cgen_form_uc_props.inc 的 props 桥覆盖；
            // 带参 getter (`obj.ListImages(i)` 这类晚绑定读) 此前既不在 props 表
            // (无参签名对不上), 也不在 methods 表 (只收 Sub/Function) ⇒ 宿主 Call 站
            // 回 438 (APIBible MyListBox.ReDrawList 读 m_ImageList.ListImages 失败,
            // 整张列表在画第一行后中断)。这里把它当有返回值的「方法」发 thunk/表项。
            const bool isPropGetPick = (ps->kind == SymbolKind::PropertyGet);
            if (isPropGetPick && ps->P().params.empty()) continue;
            // 同 props 桥: moduleScope 里混着 driver_crossmod 注入的外部副本,
            // 收了会给别的模块的方法发 thunk → LNK2019。
            if (ps->isExternal) continue;
            // 内置符号 (VBA.Array / VBA.CallByName 等预注册 Function) 不是本控件自己的
            // 方法, 它们的原生名是 `vb6_<名字>` 而非 `vb6_<ctl>_<名字>` —— 收进来会发
            // 出不存在/签名不符的调用 (实测 C2440: int → vb6_VARIANT)。
            // 旧判据的"空形参表一律不发"恰好挡住了它们, 放开零参后必须显式排除。
            if (ps->isBuiltin) continue;
            // ucTreeView: ucScrollbar.ctl `Public Function TrackMouseWheelOnHwndStop()`
            // 被 ucTreeViewPlus.ctl 的 `With ucScrollbar1: .TrackMouseWheelOnHwndStop`
            // 晚绑定调用; 旧判据只收 Sub ⇒ 未桥接 ⇒ 宿主模型回 438。
            // 只收**无显式返回类型**的 Function (VB6 默认 Variant) —— thunk 把原生
            // 返回的 vb6_VARIANT 原样写进 outRet; 有显式类型的返回值要按类型装箱,
            // 不发 (缺席 = 旧行为, 不会更糟)。
            const bool isFnPick = (ps->kind == SymbolKind::Function || isPropGetPick);
            /* 旧判据「有显式返回类型就不发」把**返回工程类 / 工程内 UserControl** 的公有
               Function 也挡在表外 —— 语义层认得出 B678Ret 这类工程内 .ctl 名，`ps->type`
               就不是 Variant。实测（本仓夹具）：`Public Function Self() As B678Ret` 根本
               不在 ucMethods 表里 ⇒ 晚绑定调它一律 438；PhotoDemon 的
               `GetZoomDropDownReference() As pdDropDown` 就是这一形。
               现在改成**正向名单**，只放行以下几类：
                 ① 无显式返回类型 / As Variant（retBox=0，旧行为）；
                 ② `As <工程类 / 工程内 UC>`（retBox=1，projectClassNameOf 认得）；
                 ③ `As Object` / `As Picture` / `As StdPicture` / `As Control`（retBox=2）；
                 ④ `As <Enum>`（retBox=3，b695）；
                 ⑤ `As <标量>`（retBox=4，b717）—— vbScalarOfName 认的那九个。
               仍不发 —— 尤其**数组返回**（原生是 vb6_SafeArray1D*，塞进
               vb6_VariantObject 就是 C2440；实测 ucSlider_2022 / Charts2020 两份夹具
               各出两处）与 UDT 返回（原生是结构体值，同理）；Currency 也不在
               vbScalarOfName 表内（结构体，另有 ×10000 铁律那条路）。

               ── b717：标量返回为什么以前进不来、现在必须进来 ──
               旧版这份正向名单的意图是排除「数组 / UDT」，却顺手把**普通标量**也排掉了。
               真实现场：PD pdButtonToolbox.ctl:504 `Public Function GetWidth() As Long`，
               Toolbar_ToolSelect.frm:898 把它赋给 `Dim targetObject As Object` 再读
               ⇒ 晚绑定 ⇒ 查宿主方法表 ⇒ 表里没这一项 ⇒ 438。
               同一枚 UC 的 SetWidth（Sub，无返回类型）却在表里 ⇒ 写侧通、读侧断。
               而早期绑定（裸名 / 控件数组）走真函数调用，一直是好的 ——
               所以这不是「标量函数没实现」：原生 thunk 一直都在，只缺按名桥登记。 */
            if (isFnPick && ps->type != Vb6Type::Variant) {
                const std::string retGateName = ps->variableTypeName;
                const std::string retLower = Symbol::toLower(retGateName);
                if (ps->isArray || ps->dimCount > 0) continue;
                const bool objectishRet =
                    retLower == "object" || retLower == "picture"
                    || retLower == "stdpicture" || retLower == "control";
                // 枚举返回 (retBox=3): PD `Public Function GetControlType() As PD_ControlType`
                // 这类**枚举**Function 必须进表 —— 旧判据按"非对象/非工程类"continue 掉,
                // 于是宿主模型查不到它 ⇒ 晚绑定调用回 438, FormMain_Load 中止 (PD 冒烟实测)。
                // 原生 C 类型是 int32_t (见 cgen_base_type.cpp mapTypeRef: enum → int32_t),
                // 装箱走 vb6_VariantFromValue((int32_t)…) → VariantLong (_Generic 把 int 映射到它)。
                // 只认 EnumType: 其它命名类型 (UDT/数组等) 仍不发 (缺席=旧行为, 不会更糟)。
                Symbol* retEnumSym = retGateName.empty()
                    ? nullptr : lookupTypeSymbol(retGateName);
                const bool enumRet =
                    retEnumSym && retEnumSym->kind == SymbolKind::EnumType;
                // b717 标量返回 (retBox=4): 判据复用本文件既有的 vbScalarOfName,
                // 与 props 侧同口径, 不另立名单。数组返回上面已拦。
                const bool scalarRet = !vbScalarOfName(retLower).empty();
                if (!objectishRet && projectClassNameOf(retGateName).empty() && !enumRet
                    && !scalarRet)
                    continue;
            }
            // G3 (PD C2440 家族第四处): 返回类型的判定**必须与原生函数的 C 签名同源**。
            //
            // 原生返回值的 C 形态 = mapTypeRef(声明的 `As <名>`):
            //   · 无 As / As Variant → vb6_VARIANT   (thunk 原样搬, 旧行为)
            //   · As <工程类>        → vb6_cls_<X>*  (裸实例指针!)
            //   · As <其它命名类型>   → void*
            //
            // 语义层把「作用域里认不出的类型名」一律折成 Vb6Type::Variant
            // (semantic_analyzer_typeref.cpp:152 「未识别类型 → Variant」) ⇒ 上面那句
            // pick 判据把**工程类返回**的 Function 也放进来了 ⇒ thunk 里发
            //     vb6_VARIANT retMeth = vb6_<ctl>_<Name>(me);   ← 裸类指针塞结构体
            // ⇒ cl C2440。实测 PD 四处 (整编 emit 读数):
            //   pdCanvas.c:165 / pdStatusBar.c:160 / pdTreeviewOD.c:126 / pdTreeviewViewOD.c:109
            //
            // 判据用**返回类型名** (符号的 variableTypeName = 源码原样的 `As <名>`,
            // semantic_analyzer_decl.cpp:147 记在那儿) + 工程级类名表
            // (projectClassNameOf —— 不受同名成员遮蔽, 与 cgen_decl_var.cpp:249 同源)。
            // 装箱出口: 工程类 → vb6_VariantFromProjectInstance (裸实例指针装对象档
            // VARIANT 的**唯一**出口, vb6rtl_variant.h:348); void* → vb6_VariantObject。
            // ⚠ 不用 vb6_VariantFromValue —— 它的 _Generic default 落 vb6_VariantObject,
            //   会把类结构体地址当 IDispatch 塞进 pdispVal ⇒ 之后按 vtable 解引用 0xC0000005
            //   (「假对象」, 见 vb6rtl_variant.h:290 那段)。
            int32_t retBox = 0;
            std::string retVb717;
            if (isFnPick) {
                const std::string retName = ps->variableTypeName;
                const std::string retLower = Symbol::toLower(retName);
                if (retName.empty() || retLower == "variant") {
                    retBox = 0;                                  // 原生就返回 vb6_VARIANT
                } else if (!projectClassNameOf(retName).empty()) {
                    retBox = 1;                                  // vb6_cls_<X>* —— 工程实例
                } else if (!vbScalarOfName(retLower).empty()) {
                    // b717: 标量返回。判据复用本文件既有的 vbScalarOfName (与 props 侧
                    // 同口径), 不另立名单 —— 它认哪九个这里就放哪九个; Currency/UDT
                    // 天然不在表内, 无需额外排除。
                    retBox = 4;
                    retVb717 = vbScalarOfName(retLower);
                } else {
                    // 枚举返回: 原生是 int32_t (mapTypeRef: enum → int32_t), 不是 void*,
                    // 单独一档 (见上面收集判据处注释)。
                    Symbol* enSym = lookupTypeSymbol(retName);
                    retBox = (enSym && enSym->kind == SymbolKind::EnumType) ? 3 : 2;
                }
            }
            // 形参全 ByVal 标量才发（判据见文件头）。上限 4 个；0 个形参同样发
            // (旧判据把空形参表排除掉, 于是零参方法一条都进不了表)。
            if (ps->P().params.size() > 4) continue;
            UcMethPick pick;
            pick.name = ps->name;
            pick.isFn = isFnPick;
            pick.isPropGet = isPropGetPick;
            bool ok = true;
            std::vector<bool> isOpt;
            for (const ParameterInfo& pi : ps->P().params) {
                // ucTreeView (2026-11-06): ByRef **标量**形参也发桥。
                // 实证 ucScrollbar.ctl `Public Function TrackMouseWheelOnHwnd(lHwnd&)`:
                // 旧判据"ByRef 还原不了"整条跳过 ⇒ 表里没有它 ⇒ ucTreeViewPlus.Update 的
                // `With ucScrollbar1: .TrackMouseWheelOnHwnd UserControl.hwnd` 落进宿主模型
                // 末尾 ⇒ **Run-time error '438'** 打断 Form_Load ⇒ Form6 停在隐藏态(看着像
                // "按钮没反应")。引擎侧 vb6_ComCall 的实参本来就是**打包成值**的 VARIANT,
                // 没有可回写的地址; VB6 对非左值实参(这里是 `UserControl.hwnd`)同样只给
                // 临时量 ⇒ thunk 传一枚局部临时量的地址, 回写按 VB6 语义丢弃。
                // 仍然不发: ByRef 对象/Variant/UDT/数组 (C 侧签名是 `T**` 或值传递, 临时量
                // 还原不了)。
                if (pi.isParamArray) { ok = false; break; }
                std::string vt = vbScalarOfName(pi.typeRefName);
                if (vt.empty()) vt = vbScalarOfType(pi.type);
                // Fix <vbeclipse> rev31: 对象形参 (Picture / Object / 工程类) 也发桥。
                //
                // 判据只收**这三类** (其余 Variant/UDT/数组仍不发, 理由见文件头):
                //   - `Picture` / `Object`: C 侧就是 `void*` 包装器, thunk 原样转发;
                //   - 工程类 (`As List` 等): 同样是包装器/实例指针, 同一口径。
                // 为什么现在才做 (rev26 曾试过并崩在 0xC0000374, 已回退):
                //   当时**没先确定 argv 里对象位的形态**就动手。实测生成的 C 后拿到铁证:
                //     vb6_ComCall(…, L"Add", {BSTR, BSTR, vb6_ComGetProp(…, L"Icon"), BSTR}, 4)
                //   ⇒ **对象位是 `vb6_ComGetProp` 的裸 `void*` 裸返回值, 指向一个
                //      VARIANT, 且未经 vb6_ComPackValue 包装**。形态不同 ⇒ 解包方式不同。
                //   现在按这个已验证的形态解, 不再猜。
                if (vt.empty()) {
                    std::string tn = pi.typeRefName;
                    std::transform(tn.begin(), tn.end(), tn.begin(), ::tolower);
                    const std::string tlow = Symbol::toLower(pi.typeRefName);
                    if (tlow == "picture" || tlow == "object"
                        || !projectClassNameOf(pi.typeRefName).empty()) {
                        vt = "object";
                    }
                }
                if (vt.empty() || (cTypeOfVbScalar(vt).empty() && vt != "object")) { ok = false; break; }
                // ucTreeView: ByRef 只收标量 —— 对象位的 C 签名多一层指针, 临时量还原不了
                if (!pi.isByVal && vt == "object") { ok = false; break; }
                pick.paramVb.push_back(vt);
                pick.byRef.push_back(!pi.isByVal);
                isOpt.push_back(pi.isOptional);
            }
            if (!ok) continue;
            pick.fn = "vb6_" + ctl + "_ucMeth_" + cIdent(ps->name);
            pick.retBox = retBox;
            pick.retVb = retVb717;
            // 记下 Optional 位（缺省时按 VB6 默认值补）→ 编码进 thunk 名后缀不便,
            // 改为把 optional 位写成函数尾叁 `_has_<形参>` 的显式 if（见下）。
            for (size_t i = 0; i < isOpt.size(); i++) {
                if (isOpt[i]) pick.paramVb[i] += "|opt";       // 标记, 发射时剥离
            }
            ucMeths.push_back(std::move(pick));
        }
    }
    // 按名字排序: 符号表是 unordered_map, 排序让产物稳定可比。
    std::sort(ucMeths.begin(), ucMeths.end(),
              [](const UcMethPick& a, const UcMethPick& b) {
                  return Symbol::toLower(a.name) < Symbol::toLower(b.name);
              });

    for (auto& m : ucMeths) {
        // 拆掉标记, 还原成 (类型, 是否Optional)
        std::vector<std::string> types;
        std::vector<bool> opt;
        for (std::string t : m.paramVb) {
            const size_t bar = t.rfind("|opt");
            if (bar != std::string::npos) {
                types.push_back(t.substr(0, bar));
                opt.push_back(true);
            } else {
                types.push_back(t);
                opt.push_back(false);
            }
        }
        const int32_t n = static_cast<int32_t>(types.size());

        // thunk 签名: (inst, argc, argv, outRet) -> int32_t
        c_.emitLine("static int32_t " + m.fn + "(void* inst, int32_t argc, const void* argv[], void* outRet) {");
        c_.emitLine("    (void)argc; (void)outRet;");
        c_.emitLine("    vb6_cls_" + ctl + "* me = (vb6_cls_" + ctl + "*)inst;");
        // 零参方法: 调用点发的 argv 就是 NULL (vb6_ComCall(..., NULL, 0)) ——
        // 旧护栏 `!argv ⇒ 0` 会把它们一律判成"没命中", 宿主模型随后回 438
        // (ucTreeView: `With ucScrollbar1: .TrackMouseWheelOnHwndStop`)。
        c_.emitLine("    if (!me) return 0;");
        c_.emitLine("    if (argc > 0 && !argv) return 0;");
        // 逐形参拆箱。Optional 形参: 实参没给到这一位就落 Empty Variant ——
        // 引擎 (vb6_UC_OwnMethodCall) 会把缺的尾部实参补成 Empty 再递过来,
        // 而原生函数体按下面的 `_has_` 标记落回声明缺省值。
        for (int32_t i = 0; i < n; i++) {
            // rev31: 对象形参用 `void*` (原样转发 argv[i] 这个裸指针), 不拆 VARIANT。
            const std::string cT = (types[i] == "object")
                ? std::string("void*")
                : cTypeOfVbScalar(types[i]);
            const std::string uB = (types[i] == "object")
                ? unboxObject(i)
                : unboxArg(types[i], i);
            c_.emitLine("    " + cT + " a" + std::to_string(i) + " = " + uB + ";");
        }
        std::string call = "vb6_" + ctl + "_"
            + (m.isPropGet ? propFnSegment("prop_get_", m.name) : cIdent(m.name)) + "(me";
        for (int32_t i = 0; i < n; i++) {
            // ucTreeView: ByRef 标量位传局部临时量的地址 (回写丢弃, 见上面判据处注释)
            const bool byRefI = (i < static_cast<int32_t>(m.byRef.size())) && m.byRef[i];
            call += std::string(i == 0 ? ", " : ", ")
                  + std::string(byRefI ? "&" : "") + std::string("a") + std::to_string(i);
        }
        // Fix <vbeclipse> rev33: Optional 形参的 `_has_<name>` 标记**统一追加到参数表
        // 末尾**, 不是紧跟各自的形参。
        //
        // 为什么 (这是 0xC0000005 的直接根因, 探针逐级实测):
        //   全局约定在**声明端与调用端是一致的**, 两处都追加到末尾:
        //     - 声明: cgen_decl.cpp makeParamList —— `for(params) if(optional) += ", int _has_X"`
        //     - 常规调用: cgen_expr_call_opt_pad.inc —— 同样 for(params) 追加到 argList 末
        //   rev31 的 thunk 却按"紧跟形参"插, 于是一旦 optional 形参**不在末位**,
        //   实参与形参就**错位一整段**。实测 ucTabStrip.ctl:
        //     Public Sub Add(ViewId, Caption, Optional Icon, Optional ToolTipText)
        //   rev31 发出 `Add(me, a0, a1, a2, 1, a3, 1)` —— ToolTipText 收到 Icon 位,
        //   而 `int _has_Icon` 位收到一个 BSTR (`vb6_ComIface_Picture*` 形参位置),
        //   再往后的位全部平移 ⇒ `vb6_ucTabStrip_Add` 里 `.ToolTip = ToolTipText`
        //   拿到的是被当作 Picture 的整数 ⇒ 崩在 0xC0000005。
        //   ⚠ 之前没炸是因为 **rev31 之前 optional Icon/Picture 形参一律不发桥**
        //     (rev31 同一笔才放开), 也就是说这条路径**从未被合法生成过** ——
        //     不是"改动引起的回归", 是新路径第一次真正跑到 optional 尾参。
        //   修法就是回到全局约定: 所有 `_has_` 追加到末尾, 顺序与形参顺序一致。
        //   ⚠ 标记值**不再是常量 1**: 晚绑定调用点可以省略尾部 Optional (VB6 语义,
        //   见 uc_host.c 的 vb6_UC_OwnMethodCall), 引擎把缺的位置补成 Empty 后仍按
        //   **原实参个数**递 argc 过来 ⇒ `(argc > i)` 才是"这一位调用方给了没有"。
        //   常规调用点 (早期绑定) 走的是 cgen 自己的默认值补齐, 不经过本 thunk。
        bool anyOpt = false;
        for (int32_t i = 0; i < n; i++) if (opt[i]) { anyOpt = true; break; }
        if (anyOpt) {
            for (int32_t i = 0; i < n; i++) {
                if (opt[i]) call += ", (argc > " + std::to_string(i) + ")";
            }
        }
        call += ");";
        // ucTreeView: 无类型 Function 的返回值 (VB6 默认 Variant) —— 原生函数返回
        // vb6_VARIANT, 原样写进 outRet (引擎那边是 vb6_VARIANT*; 多数调用点丢掉返回值,
        // 走的是 vb6_ComVarFree 的路径, 与真 VB6 的临时值同生命周期)。
        if (m.isFn) {
            // G3: 原生返回的不是 vb6_VARIANT 时 (工程类裸实例指针 / void*),
            // 先按对应那一档装箱再进槽 —— 直接赋值是 cl C2440 (指针 → 结构体)。
            // 装箱口径只有这两处 (vb6_VariantFromProjectInstance / vb6_VariantObject),
            // 都是 RTL 侧现成的出口, 这里不另立第三种。
            if (m.retBox == 1) {
                /* 账 (438 语义刀续): 工程类返回**也可能是 UserControl 实例** ——
                   PD pdCanvas.ctl:971 `Public Function GetZoomDropDownReference() As pdDropDown`
                   交回的是内部 pdDropDown（工程 .ctl，不是 .cls）。UC 实例不在工程类
                   coclass 表里 (vb6_FindProjectClassDesc 认不出) ⇒ 旧口径的
                   vb6_VariantFromProjectInstance 一律交 VT_EMPTY ⇒ 调用方拿到 Nothing
                   (实测本仓夹具：T=Empty)。新出口先按工程类问，认不出再按**宿主对象**
                   包一层真 IDispatch（vb6_Host_IsHostObject 的判据）；两边都认不出
                   仍照旧交 VT_EMPTY，不冒充对象。 */
                c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantFromProjectInstanceOrHost("
                            + call.substr(0, call.size() - 1) + ");");
            } else if (m.retBox == 2) {
                c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantObject("
                            + call.substr(0, call.size() - 1) + ");");
            } else if (m.retBox == 3) {
                /* 枚举返回: 原生是 int32_t, 装成 VariantLong
                   (vb6_VariantFromValue 的 _Generic 把 int 映射到 vb6_VariantLong,
                    见 vb6rtl_variant.h). 显式 (int32_t) 保证 _Generic 选中 int 而非
                    default (vb6_VariantObject) —— 后者会把整数当 IDispatch。 */
                c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantFromValue((int32_t)"
                            + call.substr(0, call.size() - 1) + ");");
            } else if (m.retBox == 4) {
                /* b717 标量返回: 装箱一律交 vb6_VariantFromValue 的 _Generic
                   (vb6rtl_variant.h) —— 那是值→Variant 的**单一权威**, 这里不另抄映射。
                   只有两型必须显式点名, 因为 _Generic 按**原生 C 类型**选档、会挑错:
                     Boolean 原生 int16_t ⇒ 落 short 档 ⇒ VT_I2, 而 VB6 要 VT_BOOL;
                     Date    原生 double  ⇒ 落 double 档 ⇒ VT_R8, 而 VB6 要 VT_DATE。
                   其余 (Integer/Long/LongPtr/Byte/Single/Double/String) _Generic 挑得对。 */
                const std::string inner717 = call.substr(0, call.size() - 1);
                if (m.retVb == "boolean") {
                    c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantBool((int16_t)"
                                + inner717 + ");");
                } else if (m.retVb == "date") {
                    c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantDate((double)"
                                + inner717 + ");");
                } else {
                    c_.emitLine("    vb6_VARIANT retMeth = vb6_VariantFromValue("
                                + inner717 + ");");
                }
            } else {
                c_.emitLine("    vb6_VARIANT retMeth = " + call);
            }
            c_.emitLine("    if (outRet) *(vb6_VARIANT*)outRet = retMeth;");
        } else {
            c_.emitLine("    " + call);
        }
        c_.emitLine("    return 1;");
        c_.emitLine("}");
    }
    if (!ucMeths.empty()) {
        c_.emitLine("static const vb6_UcMethodDesc vb6_" + ctl + "_ucMethods[] = {");
        for (auto& m : ucMeths) {
            c_.emitLine("    { L\"" + m.name + "\", "
                        + std::to_string(static_cast<int32_t>(m.paramVb.size()))
                        + ", " + m.fn + " },");
        }
        c_.emitLine("};");
    }
    ucHostMethodCount_ = static_cast<int32_t>(ucMeths.size());
}
