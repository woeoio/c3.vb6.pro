# c2197_propset 探针笔记 —— ComCtlsDemo `CoolBar.FBandPicture` 属性 Set 实参数错配（C2197）

## 症状（CI Tests vbp/compile 日志，dev 2a66d1f2 期）
`CbrBand.c(331/337/339): error C2197: ... too many arguments for call`。

- **被调定义**（CoolBar 侧，5 形参）:
  ```c
  void vb6_CoolBar_prop_set_FBandPicture(vb6_cls_CoolBar* me, int32_t ID,
                                         void** Picture, void* Value, int _has_Picture);
  ```
  源: `CoolBar.ctl:2420 Friend Property Set FBandPicture(ByVal ID As Long, Optional ByRef Picture As IPictureDisp, ByVal Value As IPictureDisp)`
- **生成调用**（CbrBand 侧，6 实参）:
  ```c
  vb6_CoolBar_prop_set_FBandPicture(vb6_CbrBand_ShadowCoolBar((void*)me),
      me->PropID, &(me->PropPicture), NULL, 1, Value);   // ← 多了 NULL,1 且 Value 落末尾
  ```
  源: `CbrBand.cls:274 Set ShadowCoolBar.FBandPicture(PropID, PropPicture) = Value`（另有 280/282 的 `Set ShadowCoolBar.FBandPicture(PropID) = …`）

即 prop_set 期望 `(Picture, Value, _has_Picture)`, 生成的是 `(&Picture, NULL, 1, Value)` —— 顺序/元数都不对（多一对占位、Value 位置错）。

## 已排除（别照这些改）
- 三版最小复现 **全部编译通过**（exit 0），未触发 C2197:
  1. 普通 `.cls` + `As Object` + 字段接收者;
  2. `.cls` + `As IPictureDisp` + 字段接收者 + RHS 属性get;
  3. `.cls` + `As IPictureDisp` + **函数接收者**（`Private Function Shadow() As Cool`）+ 两种调用形。
- 所以 **不是** "prop set with index args" 的一般缺陷; 也**不是** `&(void*){0}` 槽写法（见 b757: 那是合法的 void* 复合字面量取址）。
- 触发点更可能与 **接收者 CoolBar 是 UserControl(.ctl)** + **`Friend` 跨模块属性** + **函数接收者** 的组合相关（CbrBand 是 .cls 访问 CoolBar .ctl 的 Friend 属性）。

## 相关发射器（改动前先建能复现的靶，勿盲改）
- `src/backend/cgen_util_comwrite.cpp` — Pattern C/D2: `vb6_X_prop_get_Y(args) = value` 改写成 `prop_set_/prop_let_`。此处**沿用 prop_get 的实参表 + 末尾追加 Value**，对 getter/setter 签名不同（getter 有 out-slot/无 Value 槽）时会元数/顺序错位 → C2197。
- `src/backend/detail/expr/cgen_expr_call_arg_variant.inc` — ByRef/Optional 实参装配（`&(void*){0}`、_has_）。
- `src/backend/cgen_setlet*.cpp` / `cgen_util_classcall.cpp` — 类型化 `Set obj.Prop(args)=val` 的写方向装配（与 Pattern C/D2 是两路, 勿混）。
- 已有专门修: Fix 270（Set 动词重裁决）、rev9（值槽 ByRef 交槽地址）——**都是这条 emitter 上的旧补丁，改动务必逐项回归**。

## 建议的正解步骤（专刀）
1. 忠实复现: 把 `Cool` 做成 **UserControl(.ctl)**、`FBandPicture` 用 **Friend**、`Host` 经 **函数接收者** 访问 → emit 确认 C2197 复现（拿最小靶）。
2. 定位: 打印 prop_get 与 prop_set 两侧的实际 C 形参表, 比对生成调用的实参序, 找 Pattern C/D2 里"照搬 getter 实参 + 追加 value"未对齐 setter 签名处。
3. 小步改 + 每次过 `Tests (compile/vbp/gui)` 全回归（gui 是 continue-on-error, 红先看 workflow 总结论 + 必要时重跑, 别当判决——b757 教训）。
4. 若既有夹具发码形状因此变化 → 从 CI emit-manifest 工件 rebless（b742）。
5. ComCtlsDemo 修到 cl 过后, 再把它从 `vbp_fixtures_unregistered.txt` 迁到 `run_tests` 的 `Test-VbpBuild` 硬门禁。


## CORRECTION 2026-12-11 —— C2197 是红鲱鱼; 真阻塞是 6 个 TU

用当前 dev C3.exe 本地 emit-c 全量(15MB) + 逐 TU cl /c(不 OOM/不 CI)实测: ComCtlsDemo x64 编译阶段只有 6 个 TU 有硬错误, 且无 C2197 (arity 太多加号在本编译档只是 warning C4020, 非致命)。

| TU | 首个硬错误 | 机制 |
|---|---|---|
| MainForm.c:1970 | C2440 int32→vb6_VARIANT | `ItemIndex = vb6_VariantToLong(vb6_ListBoxW_prop_get_OLEDraggedItem(...))`: OLEDraggedItem 有两入口 (具体 `int32_t prop_get_` + variant-out dispatch 包装); 调用点选了具体 int32 getter 却套 Variant 解包 → C2440。属"UC 属性访问的装箱/解包路径选择"错。 |
| UpDown.c:2505 | C2440 vb6_VARIANT→const wchar_t* | VARIANT 结果直接赋字符串形参, 缺 unbox |
| VListBox.c:4060 | C2440 vb6_VARIANT→int16_t | VARIANT→标量 缺 unbox |
| LvwListItem.c:790/797 | C2440 vb6_VARIANT→vb6_cls_LvwGroup* | VARIANT→类指针 缺 unwrap |
| PPCoolBarBands.c:425/512 | C2440 BSTR/void*→double x4 | 属性返回/实参 double 类型混淆 |
| ListView.c/.h | C2061 `vb6_ivref_ISubclass` 未声明; C2079/C2037 `LVINSERTGROUPSORTED` | Implements 接口 ref typedef 没发 + comctl6 结构未定义 |

已排除 (三次最小复现都不触发, 均 rc=0): (1) 普通 .cls+IPictureDisp+函数接收器; (2) form 上放置单 UC `x = uc.ValLong` (直接调具体 getter); (3) 两 UC 同名 OLEDraggedItem 返回类型不同 (Long vs Variant), 仍正确。⇒ 触发比"UC+Friend+函数接收器/名冲突"更窄, 需追 emit 里"UC 属性既有具体 getter 又有 variant-out 包装"时调用点 coercion 选择那段 (MainForm 的 OLE 拖放上下文 / ItemIndex 在同 With 里又被 .Item(i) (Variant) 赋值 等)。

下一步 (专刀, 逐 bug): 从 emit 里 diff 真 MainForm.c 该段上下文定位 coercion 选择条件 → 最小 UC 复现 → 修 cgen 属性访问解包/装箱 → 每个 bug 配一条提交进回归的 Test-VbpBuild/emit 夹具 (避免"改了没测→回归不自知")。

注: b771/b772/b773 三个复现夹具因不触发已删, 未入库。


## 已用最小复现排除的假设 (2026-12-11, 均 rc=0 不触发, 别再试这些)
1. 普通 .cls + IPictureDisp + 函数接收器 (见上)。
2. form 上放置单 UC, `x As Long = uc.Prop`（`Public Property Get ... As Long`）→ 直接调具体 getter, 不包 VariantTo。
3. 两个 UC 同名属性、返回类型不同 (Long vs Variant) 同表单 → 各自正确。
4. 属性带 `Attribute P.VB_MemberFlags = "400"` + form-placed + As Long 读取 → 仍正确, 不包。

⇒ MainForm:1970 的 `vb6_VariantToLong(concrete-int32-getter)` 来自其**特定 OLE-Drag 处理上下文**（同 sub 内 ItemIndex 还被 `.Item(i)`(Variant) 赋值; DataString= 比较; 控件名链式判断），不是上面任一通用形态。
下一步技术: 不再黑盒猜复现。改为对"UC/控件属性访问返回值类型判定 + 是否套 vb6_VariantToX"那段 cgen 代码加一次性调试输出（throwaway 分支），拿真 MainForm.c:1970 触发时打印其判定输入, 定位是哪个分支把它当 Variant; 再据此起**能真正触发**的最小夹具 → 修 → 提交回归测试。


## 定位到责任代码 (2026-12-11, 白盒)
MainForm:1970 的 `vb6_VariantToLong(concrete-int32-getter)` 出自 **form 上放置的 UC 控件**属性访问的"结果解包"路径:
- `src/backend/cgen_form_uc_methods.inc` `unboxArg(vb, idx)`: `vb=="long"` → `vb6_VariantToLong(a)` (100–105 行); 356/357 `? unboxObject : unboxArg(types[i],i)`。
- `src/backend/cgen_form_uc_props.inc` `unboxUcSetter(...)` (98 行起) 同族。
即: 该路径**假定调用返回 VARIANT** 因而套 unbox; 但同一处对**具体 `int32_t prop_get_` getter** 也套了 unbox ⇒ `vb6_VariantToLong(int32)` C2440。
这解释了为何 `Dim u As New uc` (非 form 控件路径) 不触发, 而 `vb6_UC_InstanceOf(vb6_hwnd_x)` 表单控件路径触发。

## 修复方向 (需全回归; blast radius 大: 影响所有 form 上 UC 控件的属性/方法结果转换)
在 cgen_form_uc_methods/props 里: 当被调的是**具体类型 getter**(返回 int32/int16/BSTR/类指针, 非 VARIANT) 时, 不要再套 vb6_VariantToX; 只有走 **variant-out dispatch** 包装 (返回 void 填 outV / 或返回 vb6_VARIANT) 时才 unbox。判据 = 取被调 getter 的实际返回类型 (emit 已生成), 与 unboxArg 的 vb 类型一致则直接用, 不一致(目标标量 vs 返回 Variant)才 unbox。
每个 cluster 成员 (MainForm/UpDown/VListBox/LvwListItem/PPCoolBarBands) 应是同一处 `unboxArg/unboxUcSetter` 的返回类型判定; 修一处可能全解。**先做能真正触发的最小夹具** (form 上放置 UC + As Long/Integer/String 属性读取) 复现 → 注意: 前述单 UC form-placed 夹具 (b773) 竟未触发 ⇒ 还需带上真实上下文 (同 sub 内该目标变量还被 Variant 源赋值 / OLE 事件形参类型), 定位"何时进入 unboxArg 分支"。

## 会话收尾状态
本轮把 ComCtlsDemo 从"C2197 阻塞"纠正为"6 TU 编译错, 主因 = form-UC 控件属性结果 unbox 类型判定 (cgen_form_uc_methods.inc/props)", 已定位到代码点。实际修复 + 全 CI + 提交回归夹具留作**专门一刀**(blast radius 大, 且已近会话末, 不宜仓促改 cgen)。dev 未动, 探针已更新。


## 精化定位 (2026-12-11 续) — 调用点"类型视图"与"调用形态"不一致
- `cgen_form_uc_props.inc` 为 form 上放置的 UC 控件发一套**按名 VARIANT 桥** (`boxUcGetter`/`unboxUcSetter`, 见 79–107 行): 让 `控件.Prop` 走晚绑定/宿主模型时, 该属性**被当作返回/接收 VARIANT**。
- MainForm:1970 的现象: 调用点把 `ListBoxW1.OLEDraggedItem` **按 VARIANT 定性** (于是 `ItemIndex(As Long) = vb6_VariantToLong(<该表达式>)`), 但实际**发的是具体 `int32_t vb6_ListBoxW_prop_get_OLEDraggedItem(...)`** (非返回 VARIANT 的桥 thunk `vb6_ListBoxW_ucPropGet_OLEDraggedItem`)。⇒ `vb6_VariantToLong(int32)` C2440。
- 即 bug = 属性访问的**类型解析走桥(Variant)、代码生成走具体 getter(int32)**, 两者选了不同的门。修 = 二者必须同一来源: 若按具体 getter 发, 就按具体 getter 的返回类型做后续转换(不套 VariantTo); 若按桥发, 才用 Variant 视图。cluster 五处 (int16/BSTR/类指针/double/long) 都是这条"桥 vs 具体"错配, 一处对齐多半全解。
- 为何我的最小夹具 (form-placed 单 UC As Long) 不触发: 该处具体 getter 与桥的选择, 取决于**控件属性名是否同时进了 ucProps 桥表 + 调用点的解析优先级**; MainForm 里 OLEDraggedItem 同名存在于多个控件/属性上下文, 解析顺序不同。下一步须**用真 MainForm 的确切上下文** (同 sub 内 ItemIndex 亦被 `.Item(i)` 赋值、DataString 比较、多控件同名) 造能触发夹具, 或直接读调用点属性访问那段 (cgen_expr call/control-property resolve) 看"选桥还是选具体 getter + 类型记哪个"。

## 会话末结论
ComCtlsDemo 提速/build 门这条线: 已把"C2197 假因"证伪、给出**真实 6-TU 错误表**、并把主因**定位到 cgen 里 UC 控件属性访问的"桥(Variant) vs 具体 getter" 选路不一致** (cgen_form_uc_props/ + 调用点属性解析)。真正动手改属 blast radius 大的 cgen 选路, 需: 真触发夹具 + 修 + 提交回归 + 全 CI。留作专门一刀。本轮 dev 未改, 全部结论已入本探针。


## 最终机制钉死 (2026-12-11) — cgen_util_ctrl.cpp:417 getControlPropReadFn
- 该函数对**内建控件类型** (TextBox/ListBox/Label/MaskEd…) 返回 RTL 读取函数名 (vb6_GetControlText 等), **这些函数本身返回 VARIANT/BSTR** ⇒ 调用点对内建控件属性套 `vb6_VariantToX` 是**对的**。
- 但 **UserControl 上的自定控件** (FrmControlType 不是内建枚举) 在这 switch 里**无匹配 → 返回空** → 走另一路 (member_class_fallback / UC 属性路径), 发的是**具体强类型 getter** `vb6_ListBoxW_prop_get_OLEDraggedItem → int32_t`; 然而调用点**沿用了内建控件那套 "结果当 VARIANT → 套 VariantToX" 的转换**, 于是 `vb6_VariantToLong(int32)` C2440。
- cluster 五处 = 同一错配 (Long→VariantToLong / Integer→VariantToLong / String→VariantToString / Object→VariantToObjectVal / Double→VariantToDouble)。

## 精确修复点 (下一刀执行, blast radius: 所有 form 上的 UC 控件属性读)
在"UC 控件属性访问"选定**具体强类型 getter** 后, 其结果**已是目标 C 类型** (int32/int16/BSTR/类指针), **不得**再套 vb6_VariantToX; 只有走内建控件 RTL 读取函数 (真返回 VARIANT) 或走桥 thunk (真返回 VARIANT) 时才 unbox。判据 = 记住"这次访问到底发的是具体 getter 还是 Variant-returning 路径", 让后续 unbox 与之一致 (与前面"桥 vs 具体"是同一处, 现已坐实具体在调用点 coercion 分支)。

## 状态
本轮 = 诊断完成: 从"C2197"→ 证伪 → 6-TU 真表 → 钉到 cgen_util_ctrl.cpp:417 + 调用点 coercion 选路不一致。dev 未改源码 (只更探针文档), 干净。执行修复需: 能真正触发的主表单上下文夹具 (前述 4 种简化形态均不触发, 需更贴近真 MainForm 的 OLE-drag handler 语境) + 改 cgen + 提交回归夹具 + 全 CI 验产物一致。留作专门一刀。


## ★ 精确到行 + 触发条件 (2026-12-11) — 诊断收敛
错误包裹发生在 **src/backend/detail/expr/cgen_expr_call_callee_member.inc:555** (`lastExpr_ = "vb6_VariantToLong(" + aZO + ")";`, 同 488 是 VariantToDouble 同族), 由约 476 行注释所述 **"callee 结果表达式 inferExprType 未定义 → 回落 Variant"** 触发。

即: `ItemIndex(As Long) = vb6_ListBoxW_prop_get_OLEDraggedItem(...)` 里, 被调的**具体 int32 getter** 的返回类型, 在"经 `vb6_UC_InstanceOf(vb6_hwnd_ListBoxW1)` 接收的控件属性调用"上下文下 **没被 inferExprType 认到 int32, 回落成 vb6_VARIANT** ⇒ 赋给 Long 目标时套 `vb6_VariantToLong(int32)` → C2440。
最小夹具为何不触发: 那些上下文里 inferExprType 正确认到了具体 getter 的 int32 (未回落 Variant), 故不套。⇒ 触发条件 = **让这条 callee-member 具体 getter 的类型推断回落 Variant 的特定接收/上下文** (真 MainForm 的 OLE-drag handler 语境), 需在 555 处加一次性 debug 打印 callee 文本+推断类型, 用真 ComCtlsDemo emit 复现来捕获。

## 修复方案 (定向, 但影响 caller-member 转换, 需全 CI)
让该处 `VariantToX` 包裹**仅当 callee 结果确实返回 VARIANT** 时才加; 当 callee 是**具返回类型的具体 getter** (int32/int16/BSTR/类指针) 时, 直接用它、或按具体类型转换, 不套 VariantToX。等价于修 inferExprType 对"vb6_<Cls>_prop_get_<X>"的返回类型解析 (让它不回落 Variant)。
cluster 五处 (Long/Integer/String/Object/Double) = 同 476/488/555 一族按目标类型套 VariantToX。修 inferExprType/该处判据, 一处多半全解。

## 复现配方 (下一刀首步)
在 cgen_expr_call_callee_member.inc 555 上方加: `if(getenv("C3_DBG_UNBOX")) fprintf(stderr,"DBG unbox aZO=%s aZOty=%s\n", aZO.c_str(), <inferExprType(aZO)>);` → throwaway 重编 C3.exe → `C3_DBG_UNBOX=1 C3 ComCtlsDemo.vbp --emit-c` → 抓 OLEDraggedItem 那条, 看 aZO 的推断类型为何=Variant → 反推最小夹具 (大概率是接收者是 `vb6_UC_InstanceOf(...)` 而非普通类实例)。


## ⚠ 订正上一条 "★555" (我看错了函数归属)
上一条把收敛点写成 cgen_expr_call_callee_member.inc:555 —— 错。555 在 **ZOrder** handler 内 (`maZO.memberName=="zorder"`), 488 在 **ControlMove** handler 内, 都**不是** `ItemIndex = obj.Prop` 这条普通赋值。

真正套 `vb6_VariantToLong(<property-get>)` 的是**赋值侧**目标类型转换:
- `src/backend/cgen_setlet.cpp:334` (convertedValue = "vb6_VariantToLong(" + value + ")") 及 cgen_setlet.cpp:348/359
- `src/backend/detail/expr/cgen_assign_value_sem.inc:752/783/801/827/869/901` (按目标标量类型套 VariantToX)
触发前提同样是 **`isVariantSlot(value)` / `inferExprType(ast)` 把这个具体 `vb6_ListBoxW_prop_get_OLEDraggedItem(...)` 结果判成 VARIANT**。

⇒ 真正的根因面 = 为什么"经 `vb6_UC_InstanceOf(vb6_hwnd_X)` 接收的 UC 控件、其具体 getter 返回类型"在这些赋值处被判成 Variant (isVariantSlot 前缀表 / inferExprType / knownVariantVars), 而最小夹具里判成 int32。下一步照旧用 `C3_DBG_UNBOX` 在 cgen_setlet/cgen_assign_value_sem 的套壳点打印 `value` 文本 + isVariantSlot 结果 + 判定来源, 用真 ComCtlsDemo emit 捕获 (夹具仍复现不出)。


## ◆◆ 根因定论 (2026-12-11, 读 isVariantSlot 得)
`cgen_setlet.cpp:312` 的 `valueIsVariant = isVariantSlot(value, ast)` 为真, 不是因为 `vb6_ListBoxW_prop_get_OLEDraggedItem(...)` 命中前缀表 (isVariantSlot cgen_util_type.cpp:1898 的前缀表只有 vb6_VariantFrom*/DispCall 等), 而是走它**下面的 AST/inferExprType 判定**: `inferExprType(MemberAccess(UC控件, Prop))` 把 **UserControl 属性按其 dispatch 视图判成 VARIANT** —— 然而同一处 emit 的是**具体标量 getter** `int32_t vb6_..._prop_get_...`。二者对不上 ⇒ 赋值套 `vb6_VariantToLong(int32)` ⇒ C2440。
- 最小夹具 (b773/b774/b775) 不触发 = 那里的 inferExprType 把该属性判成了具体返回类型 (int32), 没走 dispatch-Variant; 差异在**控件类型如何解析 / 属性是否进 dispatch 类型视图**的上下文 (真 MainForm 把 ListBoxW1 等同类属性名用于多控件)。
- cluster 五处 (Long/Integer/String/Object/Double) = 同一 "UC 属性 dispatch-Variant 类型视图 vs 具体标量 getter" 错配。

## ◆◆ 修复方向 (明确, 但仍需全 CI + 提交回归夹具)
让 UC 控件属性访问的**类型视图与发出的调用形态一致**: 若发的是具体 `vb6_<Cls>_prop_get_<X>` (返回 int32/int16/BSTR/类指针), `isVariantSlot`/赋值侧 `convertedValue` 不得当 VARIANT 套 `vb6_VariantToX`; 只有确实返回 VARIANT (走 dispatch/桥 `vb6_..._ucPropGet_` 或真 VB6_VARIANT 前缀) 才 unbox。落点: cgen_setlet.cpp:312 与 cgen_assign_value_sem.inc 的 valueIsVariant 判定 (或在 inferExprType 的 MemberAccess-on-UC-control 分支, 让具体 getter 返回其声明类型)。
注意与 Fix 270/§B146/"两处名单一个权威" 纪律: 类型权威是 getter 的实际 C 返回类型 (emit 已知), 别再造第二份判据。

## ◆◆ 会话状态: 诊断完成, 代码未改
本轮把 ComCtlsDemo build 从"C2197"一路查到真因 (UC 控件属性的 Variant 类型视图 vs 具体 getter 错配), 全程 dev 零源码改动 (只有探针文档)。执行修复 = 需 (1) 一个能真正触发的最小夹具 (b773~775 形态不够, 要贴近真 MainForm 的属性名/类型解析上下文), (2) 改 cgen_setlet/inferExprType, (3) 提交夹具为回归测试, (4) 全 CI + emit-manifest。建议作为独立专刀推进, 勿在长会话尾部仓促改 broad cgen。

## ◆◆◆ 最终修复规格 (predicate chain 已钉死, 2026-12-11)
触发链 (非前缀表、非 variantReturnFuncs —— 因 `As Long` 有 returnType):
  cgen_setlet.cpp:312 isVariantSlot(value,ast)
    → variantOperandAST (cgen_util_type.cpp:2208)
      → isDefinitelyVariantExpr( MemberAccess(UC控件, prop) ) == true   ← 这里
UC 的 `Property Get X As Long` 在 **成员/类型视图**里被判 Variant, 但 emit 的是**具体标量 getter** `int32_t vb6_<Cls>_prop_get_X` (返回类型取自声明), 两视图分歧 → 赋值套 vb6_VariantToLong(int32) → C2440。
平行入口(若 prop.returnType 为 nullptr 才走): driver_codegen_variant_funcs.inc:36-45 的 variantReturnFuncs 登记。

**单一权威修法**: UC PropertyGet 有标量声明类型时, isDefinitelyVariantExpr / variantOperandAST 对它应返回**具体类型**而非 Variant, 与发出的 prop_get_ 返回类型一致。落点优先 isDefinitelyVariantExpr 的 MemberAccess-on-UC-control 分支 (解析该类 prop_get_ 的声明返回类型); 若该处拿不到, 退到在 emit 具体 getter 时同步登记其为"非 Variant 出口"。禁造第二份名单 (遵 §B146/Fix270)。

**执行清单** (独立专刀, 全 CI 预算):
 1. 先建**真触发夹具**: 复现 "UC 控件属性成员访问被判 Variant 但 getter 是标量" —— 关键是让该 UC 属性以控件实例放在窗体上、其类型视图走 dispatch-Variant (b773~775 未触发的差异点); 若最小夹具仍不触发, 用一次性分支插桩 isVariantSlot 三处 return-true 打印 + `--emit-c tests\ComCtlsDemo\ComCtlsDemo.vbp` (整体 emit ~3-4min, 给足 timeout, 别在 180s 截) 抓 MainForm 那条 prop_get_OLEDraggedItem 的实测判据。
 2. 落上面单一权威修法。
 3. 夹具提交为永久回归测试 (compile/vbp 门)。
 4. 全 CI (23 job) + emit-manifest 若形状变动则 rebless。
 5. 逐 TU split-compile 归零 → ComCtlsDemo 从 vbp_fixtures_unregistered.txt 提升到 Test-VbpBuild。
 6. 顺带清 ListView 两个独立项: vb6_ivref_ISubclass (Implements 接口 ref typedef 未 emit)、LVINSERTGROUPSORTED 未定义。
dev 源码零改动, 仅本探针文档; 会话建议在新线程执行修复 (用户已同意另开会话)。