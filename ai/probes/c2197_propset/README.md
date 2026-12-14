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


## ★ b778 已落地 + post-b778 ComCtlsDemo 实测清单 (2026-12-11, GA 全绿后)

**b778 (提交 `ba8b8edd` + bless `1705fd13`, github/dev, GA 22/22 全绿)**: 落 "◆◆◆ 最终修复规格" 的单一权威修法 —— `isDefinitelyVariantExpr` 的 MemberAccess-on-UC 分支 (cgen_util_type.cpp) 坠到 `lookupModule(裸成员名)` 碰撞兜底之前, 用 emit 侧同一张 `knownUserControlCtrlVars_` 解析接收者类; 仅当"接收者是 form 上 UC 控件 + 成员解析到具体 `_prop_get_` (含 `_prop_get_` 闸) + `memberReturnTypes` 确登记为非 Variant"三闸齐备才定案 false (答非 Variant), 明写 Variant 仍维持原判。**MainForm.c:1970 那簇 (`vb6_VariantToLong(int32 getter)` C2440) 实测归零**: dev 全量 emit 比对 ComCtlsDemo 仅目标 1 行变化 (-19 字节 = 删 `vb6_VariantToLong(` + 一个 `)`); 新夹具 `tests/b778_uc_prop_get_scalar_no_unbox` 实测 —— 旧编译器产坏 wrap、新编译器直传, 活靶可锁。

**post-b778 真编译实测** (`C3 ComCtlsDemo.vbp --output-dir` 全量编译, x64, 当前 .build\C3.exe 15:34): exit=1, 剩 **19 条 `: error C` / 5 个 TU**。逐 TU 精确现场 + 复现结论 (均已白盒坐实, **非一刀可合**, 每刀 = fixture+宽 cgen+全 CI+bless, 照 b778 预算):

| # | TU:现场 | 机制 (方向) | naive 最小复现结论 | 建议 |
|---|---|---|---|---|
| 1 | ListView.c/.h 首错 C2061 `vb6_ivref_ISubclass` @ ListView.h:162 (UDT `vb6_type_LVINSERTGROUPSORTED` 字段 `pvData As ISubclass`); 级联 C2079/C2037/C2065/C2223 (整 struct 解析崩) | **缺**: UDT 之前未前向声明该 Implements-接口的 ivref typedef | ✗ 2-module `.cls`+`Private Type f As Iface` **复现不出** (line 56 已正确前向声明) ⇒ 真触发 = 项目级 .h include 顺序 (ISubclass 来自别模块 + 多 `Implements` 并存) | 头文件发码顺序; 8/19 错误在此。**下一刀首选** (最机械, 但需真语料在位) |
| 2 | PPCoolBarBands.c:426/513 C2440 BSTR→double & void*→double (`vb6_IIfDouble(…, VB6_SA_AT(vb6_type_ShadowBandStruct,…).Key, NULL)`) | shadow 结构字段 `.Key` (BSTR) 被当 Double 传 IIfDouble 目标 → 类型视图混淆 | 未测 (需 With-shadow 结构) | 独立; shadow 字段类型档 vs 目标档 |
| 3 | UpDown.c:2506 C2440 `vb6_VARIANT`→`const wchar_t *` (`vb6_StrCmpL(vb6_LeftV(VarValue,2), L"0x")`) | **缺**: 返回 VARIANT 的 builtin 结果传给"收 BSTR 的实参"漏 unbox (`vb6_CStr`/`VariantToString`) | ✗ `.bas` 三版 (形参 Variant / 局部 Dim Variant / `CallByName`+`On Error`) **全部正确包** `vb6_CStr(vb6_VariantFromValue(vb6_LeftV(...)))` ⇒ 漏包只在 UC 控件上下文/类型 provenance 下发生 | 需真语料在位插桩 (b778 §"复现配方" 那技: throwaway 分支打印 coercion 判据) |
| 4 | VListBox.c:4061 C2440 `vb6_VARIANT`→`int16_t` (UC 事件 `onFindVirtualItem(…, vb6_IIfVariant(…), &Result)`) | UC 事件回调实参档: Variant 传入 header 记 int16 的槽 (事件签名 emit) | 未测 (UC 事件) | UC 事件签名族, 独立 |
| 5 | LvwListItem.c:791/798 C2440 `vb6_VARIANT`→`vb6_cls_LvwGroup *` (`vb6_LvwGroup_prop_get_Header(Value:VARIANT)`) | 对象返回属性: Variant 实参传入期望 `vb6_cls_LvwGroup*` 的 getter (缺 unwrap) | 未测 | 对象属性实参档, 独立 |

**关键判读**: #3 UpDown 与 #5 LvwListItem 是 b778 (多套 unbox) 的**反方向** —— "VARIANT 结果赋/传给具体槽却漏 unbox/unwrap"。b778 的 fix 是**窄闸** (只在具体 `_prop_get_` + memberReturnTypes 非 Variant 时改判), 故 **不影响** 这 5 处 (已实测确认)。#3/.#5 的 naive 复现翻车模式与探针此前 4 次 (b771~775) 完全一致 ⇒ **必须先能真触发再改 cgen, 勿盲改宽 coercion** (blast radius 波及全语料所有 Variant→具体实参转换)。

**推进顺序建议**: (1) ListView ivref 头序 (#1, 最机械, 8 错) → (2) PPCoolBarBands shadow 字段档 (#2) → (3) 用 b778 的在位插桩技法逐个攻 #3/#4/#5 → 每刀全绿后逐 TU split-compile 归零 → 最终 ComCtlsDemo 从 `vbp_fixtures_unregistered.txt` 升 `Test-VbpBuild`。账本行 (ai/C3_FIX_HANDOFF.md) 待各刀 GA 绿后按 账/刀号补 (b778 那刀的账本行仍待补, 见交接对话)。

## 第353刀 (b778) 已收线; 账本已补 (commit `fec568fc`, 账 #305 第353刀)

b778 四处齐备: 代码 `ba8b8edd` → bless `1705fd13` → 探针 `a20ea442` → 账本 `fec568fc`。GA 全绿。

## 第354刀 (ListView ivref 头序) 首轮尝试 = 负结果 + 落点已钉死 (2026-12-11, src 已回退, 未提交)

**已证**: UDT 字段 `pvData As ISubclass` 的类型串**确实**经 `cgen_base_type.cpp:738` 的 `ivrefCType` 分支产出 `vb6_ivref_ISubclass*` —— 在该分支把接口名登记进新集合 `usedIvrefTypes_` (加成员 + `ivrefNameOfCType(ivType)`), **集合能填上 ISubclass** (17:24 那版 exe 在头里印出了我加的 `typedef struct vb6_ivref_ISubclass ...;`)。

**但改在 epilogue 里"提到 UDT 前"无效, C2061 仍在**: 真产物 ListView.h 结构 = [顶部 include (5–11)] → [第一段 UDT 定义, `#ifndef VB6_TYPE_LVINSERTGROUPSORTED_DEFINED` @158, 字段 @162] → … → [emitIfaceContractTypedefs 的 ivref typedef @566] → [我的 ivref 前向声明块 @730] → [第二段 VB6_TYPE @733 …]。`header_.find("#ifndef VB6_TYPE_")` 命中的是 **@733**, 不是 @158 —— 因为 **第一段 UDT 定义 (12–~728) 是 driver 的 `udtDefs_` 注入的, 不在模块 h_/epilogue 可见流里**。

**根因层**: `udtDefs_` (cgen_state.inc:661, §G1b 注) = "由 **driver 汇总成工程级表, 再按依赖序注入每个 .h 的顶部**"。`emitIfaceContractTypedefs()` (cgen_base_generate_header_open.inc:63) 发的 ivref 落进 h_ (→ 566), 而 driver 的 udtDefs_ 注入落在那**之上** (→ 12) → 引用 ivref 的 UDT 早于 ivref 前向声明 → C2061。**epilogue 层够不着那段**, 所以挪锚点治不了。

**下一轮落点 (正确层, 尚未动)**:
- 甲 首选: 在 driver 把 `udtDefs_` 注入 .h 顶部那一站, 一并把"被这些 UDT 字段引用的接口的 ivref 前向声明"注入到它们**之前** (与 udtDefs_ 的依赖序同处, 找 driver 里写 .h 顶部 / 消费 udtDefs_ 的那个函数, 非 backend epilogue)。
- 乙 或在 `udtDefs_` 记录里带上"本 UDT 引用了哪些 ivref 接口名", 注入顶部时先铺 ivref typedef。
- 丙 naive 最小复现仍失败 (2-module cls `Implements`+`Private Type f As Iface` 不复现) —— 触发依赖 driver 侧 udtDefs_ 工程级汇总 + 该接口是**别的模块/命名空间** (ISubclass) + 多 Implements; 拿真 ComCtlsDemo 在位验 (emit 后直接 grep ListView.h 顺序) 比造最小靶更可靠。

**构建坑 (记进 c3-build-test-hazards 口径)**: 给 `CCodeGen` **加成员** (usedIvrefTypes_) 改变类布局 —— 只清 `vb6c3-cgen` 的 PCH 不够! 共 **4 个目标** (`c3` / `vb6c3-cgen` / `vb6c3-core` / `vb6c3-ir`) 都把 CCodeGen 编进各自 obj/PCH, 混旧/新布局 → 编译器自身 ICE (`0xC0000005`, 或 `xmemory(154) Assertion failed: invalid argument`, trivial .bas 都崩) → **必须删整个 `.build` 全量重编**才对齐。且 `.inc` 改动 ninja 未必重编宿主 `.cpp` → 保险起见 `touch cgen_base.cpp` 再 build。

## 第354刀 正解落地 (2026-12-11, 已验证) = 与 §56.41 同族、同站, 只加 `vb6_ivref_` 一族

**放弃 epilogue 层** (首轮负结果, src 已回退; 那条路要加 CCodeGen 成员 → 触发 4 目标全量重编 + ICE 风险, 且够不着预头段)。**正解 = driver `udtDefs_` 注入站** `src/driver/detail/driver_codegen_module_loop.inc`: 那里 `collectTokens(block, "vb6_cls_", ...)` (282) 与 `collectTokens(block, "vb6_ComIface_", ...)` (§56.41, 298) **已经**在为"注入块里引用的类型"补前向 typedef (`pre += "typedef struct ... ;"` → `hdr.insert(insertAt, pre + block)`, pre 先于 block)。本刀**照同一件**加第三族:
```cpp
std::set<std::string> ivrefNames;
collectTokens(block, "vb6_ivref_", ivrefNames);
for (const auto& c : ivrefNames) {
    pre += "typedef struct vb6_ivref_" + c + " vb6_ivref_" + c + ";\n";
}
```
**优势**: 只 1 文件 +13 行、**不加 CCodeGen 成员** → 无 ABI 变更 → 增量构建即可 (无 4-目标 ICE 坑)、门控窄 (只影响"UDT 块真含 vb6_ivref_"的头, 与 vb6_ComIface_ §56.41 完全同形)、C11 允许同类型 typedef 重声明 (与后端 emitIfaceContractTypedefs @566 那批不冲突)。

**真产物验证** (driver-only 修复, 重编 C3.exe, 真编 ComCtlsDemo): ListView.h ivref 前向声明落到 **@12** (在 UDT body @161 之前) → `LVINSERTGROUPSORTED` struct 正常 → **error-C 19→12**, LVINSERTGROUPSORTED 全族 7 条 (C2061/C2059h/C2079/9790/9793/9794/9797) 清除。

**剩 4 条 = 独立新缺陷 (→ 第355刀)**: `cgen_iface_vtbl.cpp:1415` `c_.emitLine("{  /* tB Interface B05: Set " + target + " (refcounted) */");` —— `target` 自带内联注释 `_vb6_with_510->pvData  /* udt objfield vb6_cls_ISubclass* */`, 其内层 `*/` **提前闭合**外层 `/* ... */` → ` (refcounted) */` 泄成代码 → C2065 `refcounted` / C2059 `/` → 连带 9792 的 `__ivold10` 声明行被带崩 → 9795 C2065 `__ivold10` + C2223 `->vt`。**修向** = B05 那几处 (`cgen_iface_vtbl.cpp:1415`, `cgen_setlet_set_prop.inc:1027/1105`, 以及所有把带注释的 expr 塞进 `/* */` 的注释拼装) 先把 expr 里的 `/* */` 剥掉 (或外层改 `//` 行注释) 再拼; 同族 §56.41 的 sibling。naive 复现同样难 (需 With+objfield+B05 释放路径), 拿真产物验。

**登记**: ComCtlsDemo 的 emit-manifest 行会随本刀变 (ListView.h 顶部多 ivref typedef → 若其计入工程级 emit 则 sha/bytes 移动) + 任何"UDT 块含 vb6_ivref_"的门内工程 → 待 push 后按 CI ci/emit-manifest `rebless_emit_manifest.ps1 -Bless` 登记 (b778 同流程)。

## 第355刀 落地 (2026-12-11, 已验证) = B05 注释嵌套: 拼进 `/* */` 的目标串先剥内层注释定界符

三处 `B05: Set` emit 全覆盖 (grep `B05: Set ` 只剩源码注释行 259, 非发码):
- `cgen_iface_vtbl.cpp` `emitIvrefRefSet` (唯一主人) @1430: 加**文件级 static** `c3cmtInner(s)` 剥 `/*` `*/`, `"{  /* tB Interface B05: Set " + c3cmtInner(target) + " (refcounted) */"`。
- `cgen_setlet_set_prop.inc` (在 `cgen_setlet.cpp` 函数体内 include) @1040/@1118: 因 .inc 起始即在函数体 (不能放文件级 static), 用**就近 lambda** `c3cmt` 同样剥 `/*` `*/`。
仅作用**注释行**; 目标在**代码行** (1417/1418/1030/1031/1108/1110 等) 仍原样发 (`x /*c*/ = y` 合法)。纯文本机械处理, 不碰类型/符号权威。

**未加 CCodeGen 成员 / 未改头文件** → 无 ABI/PCH 风险, 增量构建即可 (与 354 首轮的 backend-epilogue-加成员方案对比, 那方案已回退)。

**真产物验证** (重编 C3.exe, 真编 ComCtlsDemo): **ListView.c = 0 error** (9791/9795 的 refcounted/__ivold10/->vt 全消), ComCtlsDemo error-C **19→8** (354 清 7 + 355 清 4)。剩 8 条 = 4 TU: LvwListItem(2 VARIANT→类指针缺 unwrap) / PPCoolBarBands(4 shadow 字段 Double 混淆) / UpDown(1 VARIANT→BSTR 缺 unbox) / VListBox(1 VARIANT→int16 缺 unbox) —— 各自独立机制 (探针前表 #2/#3/#4/#5)。

**登记/护栏**: B05 注释改动只在"target 含内层 `/* */`"时移动发码 (多数工程 target 是裸标识符 → `c3cmt` 恒等 → 产物不动), 门控窄 (同 §56.41 口径)。受影响 emit-manifest 行待 push 后从 CI ci/emit-manifest `rebless_emit_manifest.ps1 -Bless` 登记。naive 最小靶难复现 (需 With+objfield+B05 释放路径且目标带内联注释), 与 354 同, 拿真 ComCtlsDemo 在位验。

**下一步 (ComCtlsDemo 提速续)**: 剩 4 TU 攻 VARIANT→具体实参/槽"缺 unbox/unwrap"那一族 (#3/#4/#5 同向, b778 反方向的补集) + PPCoolBarBands shadow 字段档 (#2)。全部绿后逐 TU split-compile 归零 → ComCtlsDemo 从 `vbp_fixtures_unregistered.txt` 升 `Test-VbpBuild`。账本行 (第354/355刀) 待 GA 全绿后补。

## 第356刀 分档 (2026-12-11, 现场已钉精确; 未动手 = 三个**不同** owner, 且 provenance 敏感)

前表把 #3/#4/#5 记成"同一族 unbox"是**不准**的 —— 取最新产物精确现场 = 三处不同 coercion 上下文, 需**分刀**:

| 现场 (精确发码) | coercion | 复现状态 |
|---|---|---|
| `UpDown.c:2506` `vb6_StrCmpL(vb6_LeftV(VarValue, 2), vb6_BSTR_FromStr(L"0x"))` | 内置 `Left(Variant,..)` 返 VARIANT → 传给收 `const wchar_t*` 的调用形参, **漏 `vb6_CStr`** | ✗ naive 全不复现: 形参 Variant / 局部 Dim Variant / `CallByName`+`On Error` 三版 `.bas` 里都**正确包** `vb6_CStr(vb6_VariantFromValue(vb6_LeftV(...)))` ⇒ 触发比"同 sub 内该目标变量被 Variant 源反复赋值 (CallByName×2) + Select Case VarType + CLng"更窄, 需 b778 式**在位插桩** (throwaway 打印 call-arg coercion 那一站 `cgen_expr_call_conv_cstr.inc` / StrCmp 参数装配的判据输入 + 用真 ComCtlsDemo emit 抓那条) |
| `LvwListItem.c:791/798` `vb6_LvwGroup_prop_get_Header(Value /* VARIANT */)` | VARIANT 传给对象返回属性 getter 的 `vb6_cls_LvwGroup*` 形参, **缺 unwrap** (Set/对象档) | 未测 (需 ShadowListSubItem + With + Header 属性链) |
| `VListBox.c:4061` `onFindVirtualItem(handler, vb6_CLng(wParam), SearchText, vb6_IIfVariant(... /*VARIANT*/), &(Result /*int16*/))` | UC 事件 sink 回调: VARIANT 结果进 int16 事件形参 (或 int16 交 VARIANT 出参) = **UC 事件签名档** | 未测 (UC 事件) |

**PPCoolBarBands.c:426/513** 独立第 4 档: `vb6_IIfDouble(…, VB6_SA_AT(vb6_type_ShadowBandStruct,…).Key /*BSTR*/, NULL)` —— shadow 结构字段 `.Key` 类型档与 Double 目标混淆 (非 VARIANT→标量, 是 BSTR/void*→double), 与上三处不同, 另刀。

**建议**: 第356刀**只攻 UpDown 那档** (内置 Variant 结果→具体调用实参的 coercion), 因它是通用路 (非 UC/事件专属), 杠杆最大; 先做**在位插桩** (`C3_DBG_UNBOX` 式一次性分支打在 call-arg 的 `vb6_CStr`/unbox 判定处) + `--emit-c tests\ComCtlsDemo\ComCtlsDemo.vbp` 抓 `StrCmpL(vb6_LeftV(...))` 那条的判定输入, 反推能真触发最小靶, 再修 —— 别拿三处硬凑一刀。会话已长, 此刀宜新线程执行 (探针既有教训: 勿在长会话尾部仓促改 broad cgen)。

**本轮 (354/355) 已交付**: 提交 `544f63aa`(354) / `00b2fcaa`(355) + 探针 `afddd245`/`c3c5dc45`/`4a15c412`, 已推 github/dev。ComCtlsDemo 19→8, ListView.c 归零。待: CI 出 `ci/emit-manifest` 后 `rebless_emit_manifest.ps1 -Bless` 登记 354/355 影响的行 (门控窄, 只动"UDT 块含 vb6_ivref_" / "B05 target 含内层注释"的发码); 账本第354/355刀行待 GA 全绿补。

## 第356刀 落地 (2026-12-11, 已验证) = UpDown 档: 字符串比较运算数「推断收窄成 String vs 发码 VARIANT 载体」不同源

**在位插桩定案** (throwaway `C3_DBG_CMPWRAP` 打在 `cgen_expr_binary.cpp` 字符串比较分支, 已删): 真 UpDown.c:2506 那条 `[CMPWRAP] lt=8 rt=8 Lcarr=1 left=vb6_LeftV(VarValue, 2)`。即 `Select Case VarType(v): Case vbString` 把局部 Variant `v` 的 `inferExprType` **收窄成 String(8)**，但 `Left(v,2)` 仍发**返回 VARIANT 的 V-重载 `vb6_LeftV`**；旧判据 `if (lt != String) wrapToBSTR(...)` 为假 ⇒ 不转 ⇒ `vb6_StrCmpL(VARIANT, BSTR)` ⇒ C2440。

**踩到的坑**: 光把判据改成 `lt != String || cExprIsVariantCarrier(left)` 再调 `wrapToBSTR` **仍不修** —— `wrapToBSTR` 对 `vb6_LeftV` 被 `isBstrReturningCall`（cgen_expr_binary_util.cpp:295）误当"BSTR 返回调用"**原样返回**（vb6_LeftV 其实返回 VARIANT）。故窄形须**显式** `vb6_CStr(...)`。

**修法**（`src/backend/expr/cgen_expr_binary.cpp` 字符串比较分支，左右各一条）：`lt==String && cExprIsVariantCarrier(left)` → `left = "vb6_CStr(" + left + ")"`（vb6_CStr 形参即 vb6_VARIANT；与"lt!=String→wrapToBSTR"及 .bas 正确产物 `vb6_CStr(vb6_VariantFromValue(vb6_LeftV))` 同形，VariantFromValue 对 VARIANT 是 _Generic identity）。门控窄：正常 BSTR 端 carrier=0 不动；真 VARIANT 端 lt!=String 走原 wrapToBSTR。**无假包**（carrier 为真即文本是 vb6_VARIANT，CStr(VARIANT)→BSTR 恒正确）。同 b778/§11.207 "类型视图 vs 发码形态同源"族。

**验证**：重编 C3.exe → 真编 ComCtlsDemo → UpDown.c 发码 `vb6_StrCmpL(vb6_CStr(vb6_LeftV(VarValue, 2)), ...)`，C2440 消失，**error-C 8→7**。**naive .bas 三版全不复现**（param/local Dim/CallByName 都正确包）⇒ 触发依赖 UC 方法里 Select Case VarType 的 provenance 收窄，与 §56.41 同（拿真语料在位验，非最小靶）。未加成员/未改头 ⇒ 增量构建。

**ComCtlsDemo 剩 3 档（各自独立 owner，待 357/358/359）**：
- 357 = `LvwListItem.c:791/798` `vb6_LvwGroup_prop_get_Header(Value /*VARIANT*/)` — VARIANT 传给**对象返回属性的 `vb6_cls_LvwGroup*` 形参**，缺 unwrap（Set/对象实参档，另一条 coercion 出口，非本比较路）。
- 358 = `VListBox.c:4061` UC 事件 sink `onFindVirtualItem(..., vb6_IIfVariant(VARIANT), &(Result /*int16*/))` — **UC 事件签名实参**档。
- 359 = `PPCoolBarBands.c:426/513` `vb6_IIfDouble(…, ShadowBandStruct.Key /*BSTR*/, NULL)` — **shadow 结构字段类型档 vs Double 目标**混淆（BSTR/void*→double，非 VARIANT 载体，另机制）。
各档同样需真语料在位插桩定位其 coercion 主人（探针旧表把它们并成"同族 unbox"不准，已订正）。全部绿后逐 TU split-compile 归零 → ComCtlsDemo 升 `Test-VbpBuild`。账本第356刀行待 GA 全绿补。

## 第357刀 开刀即订正 (2026-12-11, 未改 src, 树干净) = LvwListItem 不是"缺 unwrap"，是 **RHS 串类属性读 miscompile**（机制未明，勿盲改）

真产物精确现场（Read 确认，非乱码）：`LvwListItem.c` 函数 `vb6_LvwListItem_prop_let_FListSubItemProp(me, SubItemIndex, Entry, Value /*vb6_VARIANT*/)`：
```
789:  { vb6_VARIANT* _vtg_21 = &(VB6_SA_AT(vb6_type_ShadowListSubItemStruct, me->PropShadowListSubItems, SubItemIndex).Tag);
790:  vb6_VariantClear(_vtg_21);
791:  *_vtg_21 = vb6_VariantFromValue(vb6_LvwGroup_prop_get_Header(Value));   // ← 错
```
对应 VB 源 `LvwListItem.cls:480 Friend Property Let FListSubItemProp(..., Value As Variant)` → `Case 2: PropShadowListSubItems(SubItemIndex).Tag = Value`（`.Tag` 是 UDT `ShadowListSubItemStruct` 里的 `Tag As Variant`，line 29）。**应发 `*_vtg_21 = Value;`（或 `VariantAssign`）**，实发却把裸形参 `Value` 塞成**另一个类 `LvwGroup` 的 `Header` 属性读的接收者**（`vb6_LvwGroup_prop_get_Header(vb6_cls_LvwGroup* me)` 收到 VARIANT ⇒ C2440）。`LvwListItem.cls` 全文**无 Header**，且本函数内 Header 只出现在这 2 处（非别处 lastExpr_ 泄漏的旁证不足，需追）。

**这不是 coercion 缺包**（354/355/356 那族）——是 **RHS 表达式解析错位**：`.Tag = Value` 的右值 `Value` 被错误绑到 `LvwGroup.Header` 的属性读。疑向（**待证，别当结论**）：① 前一条 Case 或某 With 的 `pendingChainObj_`/`lastExpr_`/comMemberName_ 状态没清，串进本赋值右值；② UDT 字段访问器按名查表拿错（§G1b / MergedEntry "同名不同模块 Type 顶替" 同族），把 `.Tag` 的某处解析误配到 `LvwGroup.Header`；③ `Case 2` 前后语句与 `LvwGroup` 的 `Header` 在符号表里按名撞车。

**为何不能直接修 + 造夹具**（用户 2026-12-11 指示"每刀附能真触发夹具 + 断言"）：机制未坐实 ⇒ 无法写"改坏即红"的夹具，硬猜改宽 cgen 正是探针反复栽的坑。**下一刀首步**（新线程，勿长会话尾部仓促改）：在赋值 RHS 发码那一站 (`cgen_setlet*.cpp` / 属性读 `classMemberMethodReturnsVariant` 上游的 RHS AST) 加 `C3_DBG_RHS` throwaway，打印 `Case 2` 那条的 RHS AST 文本 + 命中的 getter + pendingChainObj_/lastExpr_ 现场，`--emit-c tests\ComCtlsDemo\ComCtlsDemo.vbp` 抓 `FListSubItemProp` 那条，反推 `Value`→`Header(Value)` 的来源，再据此起**能真触发**的最小 `.cls/.vbp` 夹具（含 Test-CodegenNote needle=`*_vtg = Value`/bad=含 `prop_get_Header`）+ 修 + 全 CI。

**本轮 (356) 已交付**: 代码 `44b816a1` + 探针 `05fbda89` + 账本 `f6afc244`，GA 全绿（用户确认，形状门零 bless）。ComCtlsDemo 剩 7 err / 3 TU（357 LvwListItem miscompile、358 VListBox UC 事件签名、359 PPCoolBar shadow 字段档）。

## 第357刀 已坐实并修复 (2026-12-11, 代码刀 068f5d92) —— 不是悬案，而是 knownClassVars_ 跨过程泄漏

上文"机制未明"已逐行 Read 钉死 (非猜测):

- **owner**: registerClassFormal (cgen_util.cpp:34) 把类形参同时写进 knownClassVars_[pLower]=cls 与 procClassFormals_。
- **复位缺口**: 三个过程入口 (cgen_decl_prop:96 / proc:114 / func:89) 都 procClassFormals_.clear() 但从不把上一过程登记的形参条目从 knownClassVars_ 擦掉; 入口只 knownClassVars_.insert(moduleClassVars_...) —— unordered_map::insert 不覆盖同名旧键。knownClassVars_ 全程不清空 (源码注释自陈)。
- **泄漏链**: LvwListItem `Property Let/Set Group(ByVal Value As LvwGroup)` 登记 knownClassVars_["value"]="LvwGroup" → 同模块后续 `FListSubItemProp` Let 的裸 Variant 形参 Value 命中 emitObjectBareVariant285 (cgen_util_ctrl.cpp:3622 `if (knownClassVars_.count(id285))`) → classDefaultMemberOf 取 LvwGroup 默认成员 Header (VB_UserMemId=0) → 发 `VariantFromValue(vb6_LvwGroup_prop_get_Header(Value))` → Value(VARIANT) 被当 me(vb6_cls_LvwGroup*) → C2440。
- **修法**: 每过程入口 clear procClassFormals_ 之前, `for(cf : procClassFormals_) knownClassVars_.erase(cf)`。只擦本过程登记的形参档; moduleClassVars_ 回灌恢复模块级类变量、me 不经 registerClassFormal 故不受影响。未加类成员 → 无 ABI → 增量构建。
- **A/B 实证 (活靶, 非空靶)**: 夹具 b779 (X357 带零参默认成员 Def; Holder357 先 `Let First(ByVal Value As X357)` 再 `Let Second(ByVal Value As Variant){ mV = Value }`)。旧编译器发 `me->mV = vb6_VariantFromValue(vb6_X357_prop_get_Def(Value))`; 新编译器发 `VariantAssign(&me->mV, _vl0)` (_vl0=VariantFromValue(Value))。Test-CodegenNote class_formal_leak_no_default_expand 锁 bad=`vb6_X357_prop_get_Def(Value)`。
- **效果**: ComCtlsDemo error-C 7 -> 5 (LvwListItem 归零; 仅余 PPCoolBarBands 4 / VListBox 1)。

**探针订正**: 前文把 357 归入 "VARIANT->具体实参缺 unbox" (356) 与后文"机制未明的 miscompile" (7f79dfa4) 都不准确 —— 它是 knownClassVars_ 形参跨过程泄漏 (状态生命周期 bug), 与多套/漏套 unbox、B05 注释嵌套、ivref 头序是不同族。这也解释为何它比 UpDown 那档更容易最小复现 (纯状态泄漏, 非 provenance 敏感 coercion)。


## 第358刀 已修复 (2026-12-11) —— UC 事件标量形参收到 VARIANT 实参未 unbox (b780)

owner: cgen_com_events.cpp visit(RaiseEventStmt&) 的 EXE 内部回调分发段。事件形参原本只做
四档收敛 (VARIANT/BSTR/vb6_cls_/vb6_ComCall)。真语料 VListBox.ctl:2097 `RaiseEvent
FindVirtualItem(..., IIf(...), Result)` —— VB6 的 IIf 恒返回 Variant，传给事件声明
(line 121) 的 `Partial As Boolean` (C int16_t)，旧发码直塞 vb6_VARIANT → VListBox.c:4061
C2440。

修法: 同 Fix 084k/228 口径, 新增 else-if 支, 闸=「形参声明为标量 Vb6Type ∧ isVariantSlot(实参)」。
那一格当前必 C2440 ⇒ 只可能坏→好。Boolean/Integer 同为 int16_t (cgen_base_type.cpp:46/30) ⇒
按 typeSys_.resolveTypeName 取声明档分派 unbox。代码刀见本刀 fix(cgen) b780 提交。

夹具 b780 (UC358: `Event Ev(a As Long, b As Boolean, ByRef c As Long)` + `RaiseEvent Ev(x,
IIf(x=2,True,False), f)`): 旧编译器发裸 `handler, x, vb6_IIfVariant(` (活靶), 新编译器发
`vb6_VariantToBool(vb6_IIfVariant(`。Test-CodegenNote uc_event_variant_scalar_param_shape。

**ComCtlsDemo 现状 (358 后)**: error-C **4** / **1 TU**: PPCoolBarBands.c (4)。
进度: post-b778 19/5TU → 354→12 → 355→8 → 356→7 → 357→5 → **358→4**。

## 第359刀 —— 唯一剩簇: PPCoolBarBands shadow 结构字段类型视图 vs Double 目标

真产物精确现场 (Read, 前几轮已取): `vb6_IIfDouble(…, <ShadowBandStruct>.Key /*BSTR 字段*/, NULL)`
之类 —— shadow 结构字段按 BSTR/void* 视图发出，但目标槽要 double (vb6_IIfDouble 实参档)。
与 356/357/358 都不同族: 不是"实参缺 unbox"也不是"状态泄漏"，是**字段类型档与目标算子档不同源**。
下轮先取 PPCoolBarBands.c 四条 error 的逐行现场 + 对应 VB 源，判是"单处选路"还是"多因"，
再决定是否需要真语料在位插桩 (前几刀证明 naive 夹具对 UC 相关形易翻车, 但纯 shadow 字段/算子档
也许能最小复现 —— 先试夹具, 不行再插桩)。


## 第359刀 已修复 (2026-12-11) —— IIf 选中支是 UDT String 字段读时误落 IIfDouble 档 (b781)

**里程碑**: ComCtlsDemo 全项目编译通过, 产出 ComCtlsDemo.exe (~4.67MB), exit=0, 零 c3-error.log。
b778 + 354 + 355 + 356 + 357 + 358 + 359 总收口 —— ComCtlsDemo 从"多簇编译阻塞"到整链打通。

owner: cgen_expr_call_builtin_pre.inc 的 IIf 档选择。isBstrResult (纯文本前缀名单, line 165) 认不出
「UDT 的 String 字段读」(发码 VB6_SA_AT(vb6_type_..., ..., i).Key, 尾随成员点 != VB6_SA_AT(BSTR,) 形),
于是 IIf(cond, <UDT串字段>, vbNullString) 两支都没判成 BSTR, 坠到 `.find('.')!=npos` 支 (把成员点
当小数点) -> vb6_IIfDouble -> BSTR 喂 double 形参 -> C2440。真语料 PPCoolBarBands.pag:608
`.Bands.Add(i, IIf(i <> CurrIndex, PropShadowBands(i).Key, vbNullString), ...)` -> c:426/513 各 2 条。

修法: 给 BSTR 判定补 AST 声明档 iifArgIsStr = inferExprType(操作数)==Vb6Type::String, 并入 iifBstrAny
与主分派。两支任一静态 String 就落 vb6_IIfBSTR (同口径更准), 未动 '.'->IIfDouble 支, 纯浮点逐字节不变。
代码刀见 fix(cgen) b781 提交。夹具 b781 (Mod781 UDT SH781{Key As String} + s=IIf(1<>2,a(1).Key,vbNullString)):
旧编译器 vb6_IIfDouble 真编 rc=1/3 C2440; 新编译器 vb6_IIfBSTR rc=0 + 运行打印 B781-K-DONE。
Test-Vbp b781_iif_udt_string_field (端到端, 既锁编过又锁运行值)。

## ComCtlsDemo 全清后的下一步 (可选)
- **bless**: 357/358/359 各带新夹具 (b779/b780/b781), emit-manifest 门会多出这些行; ComCtlsDemo.vbp 自身 emit 也变。
  按 b778 流程: 等 CI 出 ci/emit-manifest 权威清单后 scripts/rebless_emit_manifest.ps1 -Bless 登记, 视用户确认。
- **账本**: 账 #305 第357/358/359刀 行待各自 GA 全绿后补。
- **提级候选**: ComCtlsDemo 现已能整链编过 + 出 exe —— 原探针"不能提升到 Test-VbpBuild"的编译阻塞理由已消除。
  若要让 ComCtlsDemo 常驻回归门, 可评估加一条 Test-VbpBuild (注意它依赖本机注册表/控件, 可能属 env 档, 需判 hermetic)。
- 序列: post-b778 19/5TU -> 354:12 -> 355:8 -> 356:7 -> 357:5 -> 358:4 -> **359:0 (整链通过)**。

## 第367刀开局：ComCtlsDemo ListView1 图标+数据不显示（运行期，非编/emit 阻塞）

背景：354–366 后 ComCtlsDemo 能编、能出窗、能跑；用户手测：**ListView3 数据+图标可见、Toolbar 图标可见**，但 **ListView1 只有列头、表格数据与图标都不显示**。本探针记录已坐实的运行期现场与开刀方向。注意：本文件之前各节是"编译期类型/coercion"专刀；本节是**运行期宿主/通知**线，机制独立。

### 已坐实事实（throwaway SendMessageW 探针，C3_DBG_LVADD，用完即回退）
用含探针的 exe 真跑 ComCtlsDemo，按 (msg, inner-hwnd) 计数 LVM_*（LVM_FIRST=0x1000=4096）：

| 控件 | inner hwnd | 4173 INSERTITEM | 4172 SETITEM | 4241 INSERTGROUP | 4243 SETGROUPINFO | 4099 SETIMAGELIST |
|---|---|---|---|---|---|---|
| ListView1 | 00340486 | **1000** | 1000 | 4 | 2 | **0** |
| ListView3 | 0023058C | 10 | 0 | 0 | 0 | 1 |

结论：
1. **items 确实插进了 ListView1**（1000× LVM_INSERTITEMW）；item→group 关联（`Set .Group=` → FListItemGroup → LVM_SETITEM 4172，LVIF_GROUPID）也发了 1000×；4 个 group 也插了。**从 SendMessage 看数据路径是通的。**
2. **ListView1 的 inner listview 从未收到 LVM_SETIMAGELIST(4099)** → 图标列表没挂到控件 → 图标缺失实锤。

### 两条独立子问题（各自需夹具 + GA，勿并刀）
**(A) 图标：SmallIcons 没挂上（4099 缺席）**
- 路径链：design-time `MainForm.frm:227 SmallIcons="ImageList1"` → `UserControl_ReadProperties:1516 PropSmallIconsName=.ReadProperty("SmallIcons","(None)")` → 若名字非 "(None)" 则 `1571 TimerImageList.Enabled=True` → `TimerImageList_Timer:1827 Me.SmallIcons=PropSmallIconsName` → setter（`ListView.ctl:2602`）→ `vbString` 支 `2637 For Each ControlEnum In UserControl.ParentControls` → 命中 ImageList → `2642 Handle=ControlEnum.hImageList` → `2645 SendMessage(...,LVM_SETIMAGELIST,...)`。
- 4099=0 说明**这条链在 ListView1 上断在 SendMessage 之前**。三个断点候选（按概率）：
  1. **per-instance UC Timer 没触发**（C3 对 UserControl 内 `Timer` 控件数组的每实例启用/触发是否实现）——注意 ListView3 有 4099、ListView1 没有，但两者都应走同一 timer 路径，差异要点值得先看：**ListView3 的 4099 可能来自代码别处**（它 icon 用户说"可见"），需确认 timer 路对 ListView1 是否根本没 fire。
  2. `UserControl.ParentControls`（`uc_controls.c:71 vb6_UC_ParentControls`，账 #257）对 ListView1 的 UC 实例枚举是否含 ImageList1。
  3. `ControlEnum.hImageList` 的 **LongPtr 装箱**（365/366 同族）对 ImageList1 实例是否返回非零 handle（若返回 0 → Success=False → 走 2669 发 4099 清 0，但探针里 4099=0 说明连 2669 都没到 → 更支持 timer 没 fire 或 ParentControls 为空）。
- **下一步探针**：在 `TimerImageList_Timer` 与 SmallIcons setter 的 `For Each` 入口、`Handle=...hImageList` 处加 fprintf（throwaway），确认 (a) timer 是否 fire、(b) ParentControls 是否枚举到 ImageList、(c) hImageList 是否非零。

**(B) 数据文本：行存在但可能空文**
- items 用 `pszText=LPSTR_TEXTCALLBACK(-1)`（`FListItemsAdd:4076`）→ 文本靠 **LVN_GETDISPINFO(WM_NOTIFY)** 回调父窗（子类化 `UserControl.hWnd`）→ `ComCtlsSubclassProc:875 This.Message(...)` → ListView 的 `ISubclass_Message` 处理 LVN_GETDISPINFOW。
- ListView3 同样用 callback 且能显示 → **该通知路径至少对 ListView3 通**。ListView1 多 GroupView=True + Sorted=True，两种可能：
  1. GroupView 下 item 分组已发（4172/4241），文本仍应经 callback；若 callback 对 ListView1 的 LVI 取不到 shadow（`FListItemText(Index)` 依赖 LvwListItems 影子表按下标/Ptr 找），Sorted 后下标错位可能取空。
  2. 单纯图标缺失导致"看起来没数据"（report 视图无图标 + 若文本回调也空 = 整行空白）。
- **判据**：先做 (A) 的 timer/ParentControls 探针；若 items 其实有文本、只是没图标，那 (B) 不成立，"数据没加载"是图标缺失的观感。需要区分。

### 建议开刀顺序
1. 先 (A) 图标线（4099 缺席最确定）：timer → ParentControls → hImageList 三站 throwaway 定位断点 → 造**最小 vbp**（一个 form 放 ImageList + ListView，design-time SmallIcons="ImageList1"，运行后查 inner listview 是否收到 LVM_SETIMAGELIST，可用 `LVM_GETIMAGELIST` 回读断言）→ 按定位补 cgen/RTL → 夹具锁 → bless → GA → 账本 第367刀。
2. 再 (B) 若 (A) 修完文本仍缺，专攻 LVN_GETDISPINFO + Sorted/GroupView 下标。

### 纪律提醒
- 这是**运行期**线，不同于 354–366 的编译期类型线。别把 SendMessage/通知类改动塞进"类型 oracle"专刀。
- 任何宽改动前先拿真触发靶（ComCtlsDemo 现场 + 最小 vbp 双验），按 AGENTS.md 五步闭环走。
- 本探针用到的 SendMessageW fprintf 探针是 throwaway，已 `git checkout src/rtl/core/di/vb6_di_user32_stubs.c` 回退，**未提交任何 src 改动**。

### 【订正 + 定性完成 · 第367刀】不是渲染/结构 bug，是 For Each O(n²) 性能病

上文"(A) 4099=0"是**把进程在 7s 就 kill 造成的计时假象**——1000 项循环 + 排序 + LVN 回调极慢，7s 时根本没跑完、timer 也还没 fire。延长到 45s 复验（同 C3_DBG_LVADD 探针）：

- INSERTITEMW(4173) = **1000**（全部 ret=有效下标 0..999，无 -1）→ items **全部成功插入**。
- INSERTGROUP(4241) = 4（ret=0..3 成功）、SETITEM(4172)=1000、SETIMAGELIST(4099) 对 ListView1 也 **fire=1**。
- 即：**数据/分组/图标消息全都发了、全都成功**，只是整轮要 ~40s。用户"只看到列头"= 正常等待时长内还没填充完，不是不填。

**真正的根因（代码坐实）**：`vb6_UC_ControlsEnumNext`（`uc_controls.c:299-318`）**每取一个元素就重跑一次 `vb6_uc_collectChildren`**（line 305）。而 `collectChildren` 每次都要遍历全局 `vb6_ucHo` 宿主表（整窗所有 UC）+ `GetWindow` 枚举子窗 + `OcxHost_CollectWindowless`。于是：
- 单次 `For Each x In UserControl.ParentControls` = **O(N²)**（N 子控件，每步重建整表）。
- 探针实测 `vb6_UC_ParentControls` getter 被调 **304,487 次**（ListView 逐 item 的通知/属性链反复进入这个 For Each 族）。
- VB6 的集合枚举器在建 enum 时**快照一次**元素列表；C3 每步重算 → 慢到 1000 项要 40s。

**修复方向（局部、语义安全，blast radius 中）**：把子控件列表在 `vb6_UC_ControlsEnumInit` 时**快照进枚举器**（现在枚举器只有 `[coll, index]` 两格，扩成存 kids[] 数组 + count），`EnumNext` 变成 O(1) 递增。风险点：快照后循环中若增删子控件不会反映——但 VB6 的 IEnumVARIANT 同样是一次快照语义，且这些 For Each 都只读不改集合，安全。

**开刀前置（别在长会话尾直接改）**：
1. 造**可计时的回归夹具**：一个 .frm 放 ~40 个控件 + 一个 UC 里 `For Each In UserControl.ParentControls`，Test-Vbp 里用 `Timer` 前后夹一段并断言"完成/未超时"，或直接断言枚举器快照行为（`check_*_authority` 式静态检：`ControlsEnumNext` body 里**不得**再调 `collectChildren`）。
2. A/B：旧 = O(n²)（大数据集超时/静态检红），新 = 快照（秒级/绿）。
3. 静态检优先（最廉价的回归锁，不依赖计时抖动）：钉死"EnumInit 里做快照、EnumNext 不再 collectChildren"。

**注意**：这是运行期性能线，独立于 354–366 编译期类型线；`For Each Controls` 被多工程使用（CheckBoxW/StatusBar/ucTabStrip 等），改动要全 CI 兜。

### 【第368刀开局 · 未定因】367 后 ListView1 仍全空 —— 渲染在 WM_NOTIFY/绘制层，非 populate 层

367 (O(N²) 快照) 实测**确实修好了填充速度**：用修复版 exe 跑到完成，INSITEM=1010、SETITEM=1000、INSGRP=4 全部发出（不再卡 45s）。且 Vista 结构体**布局正确**（throwaway 探针按原始字节偏移读，用完回退）：
- LVM_INSERTGROUP(4241) lParam：`cbSize=56`（= x64 LVGROUPW sizeof，对齐无误）、`mask=0x19`、`pszHeader` 非空指针 → 分组头**内容正确**。
- LVM_SETITEMW(4172) lParam（FListItemGroup 的 LVITEM_V60）：`mask=0x100`(=LVIF_GROUPID)、`iGroupId` 字段在偏移 52 读到值 → item→group 关联**结构正确**。
- LVM_INSERTITEMW(4173)：`mask=0x17`(TEXT|IMAGE|PARAM|INDENT) ✓。

即：**数据/分组/图标的消息全都发了、结构全对**，但用户看到的仍是"只有列头、一条数据没有、连 Group A 分隔线都没有"。→ 断点在**渲染层**，不在 populate 层。最可疑两处（本探针工具还够不到）：

1. **文本走回调**：`FListItemsAdd` 用 `pszText=LPSTR_TEXTCALLBACK`，文字/图标索引由 ListView 发 **WM_NOTIFY(LVN_GETDISPINFOW)** 向父窗索取。VB 侧确有处理（`ListView.ctl:8777 Case LVN_GETDISPINFO`，在 `8354 Case WM_NOTIFY` 内）。需验 C3 运行期：listview 的 WM_NOTIFY 是否经 `ComCtlsSubclassProc`→`This.Message(ISubclass)` 落到这段。若这条**通知派发**断（或 LVN_GETDISPINFOW 的 NMLVDISPINFO 结构在 x64 偏移错），则所有行文本为空 + GroupView 下未取到 item 文本/分组 → 整块空白。**下一步探针**：在 `ComCtlsSubclassProc` 入口（生成的 `vb6_ComCtlsBase_ComCtlsSubclassProc`，或 RTL 侧 subclass thunk）throwaway 打 `wMsg==WM_NOTIFY(0x4E)` + NMHDR.code，确认 LVN_GETDISPINFOW 有没有到达、次数≈行数否。

2. **GroupView 绘制**：即使 notify 通，GroupView=True 时若 `LVM_SETGROUPVIEW`/`LVS_EX_...` 未真正生效或 theme 不支持，items 可能整体不绘。需确认 4231 那次是不是真 setgroupview。

### 纪律
- **别从"消息发了+结构对了"直接猜修法**——这正是 367 首轮踩的（短超时 kill 误判）。渲染层必须先拿到 WM_NOTIFY 到达证据再定 368。
- 367 已单独成立（真 O(N²) 慢 + 静态门锁 + GA 绿 + 账本），不回退；368 是**独立的运行期通知/绘制**问题。
- 建议**新会话**做 368：subclass 通知派发探针（throwaway，等 notify 到达计数与行数对齐后再定性），最可能的修复族是 `NMLVDISPINFO` / `NMHDR` 的 x64 结构布局，或 subclass→ISubclass.Message 的 WM_NOTIFY 转发缺失。

### 【第368刀 · 通知派发已排除】throwaway iimpl probe 实测：WM_NOTIFY **到达** 15247 次

方法：throwaway 在 `cgen_iface_vtbl.cpp` 的 ISubclass `message` iimpl thunk 注入 `vb6_NotifyProbe(wMsg)`（RTL `vb6com.c` 加 env-gated fprintf，`C3_DBG_NOTIFY=1`），编 ComCtlsDemo 跑 20s 计数。**用完即回退（src 已 clean，未提交任何探针改动）。**

结果（20s 窗口、进程仍活）：`[NOTIFY]` 总计 69392；按 wMsg 分布 top：
- **wMsg=78 (WM_NOTIFY) = 15247** → **通知派发链路完好**：comctl → `aoThunk_ComCtlsSubclassProc` → `This->vt->message` → `vb6_ListView_ISubclass_Message` → `Case WM_NOTIFY` → `Case LVN_GETDISPINFOW(-177)` 全程走到。
- 另有 4171/4179/4211/4212/4615 等 = 其它 UC 经 ISubclass.message 分发的 LVM_* 转发（非主因）。

**推论（结合前两步静态核对）**：
- 通知**到达**、且 `NMHDR`(hWndFrom/idFrom LongPtr/code) 与 `NMLVDISPINFO`(hdr+Item) 的 x64 偏移经核对与真 SDK 一致（idFrom 本就是 UINT_PTR=8B）、handler 的 `RtlMoveMemory(&NMLVDI,lParam,sizeof)` + 回写 `NMLVDI.Item.pszText` 模式正确 → **"派发断" 与 "结构偏移错" 两假设均被证伪。**
- 367 已证 populate 全发（items1000/groups4/grouplink1000）。所以 ListView1 空 = **handler 运行了但取到/回写的文本或图标索引为空/错**，且**只在 ListView1（GroupView+Sorted）出现、ListView3 正常**。

**下一步（真正的 368 候选根因，需再一轮 target probe）**——按嫌疑排序：
1. **Sorted=True 与 shadow↔LV 下标映射**：`LvwListItems.Add:82/87` 用 `ComCtlsImlListImageIndex` 解析 Icon/SmallIcon，排序后 LV 位置 ≠ shadow 序号；LVN_GETDISPINFO 用 `Item.iItem`(排序后位置) 去 shadow 取文本可能错位/取空。→ probe 在 handler 里打 `iItem / iSubItem / Mask / 取到的 CallbackText 前几字`。
2. **GroupView 下 item iGroupId vs 已插 group ID 不匹配** → item 落空组被隐藏。前面 raw-byte probe 见 `groupId=0`，需确认插进去的 4 个组的真实 ID 是否含 0、item 是否命中。→ probe 打 LVM_INSERTGROUP 返回的 group id + LVM_SETITEM 的 iGroupId 对齐比较。
3. 文本回写缓冲区：`RtlMoveMemory(pszText, StrPtr(CallbackText), LenB)` 若 `cchTextMax`/缓冲区语义与 comctl 预期不符 → 空。

**纪律**：本步已按用户指定方法拿到"到达次数"这一硬数据、证否了派发假设，**没有**据此瞎改产品代码（探针全回退）。368 正式修复应锁定上面 1/2 之一，先做对应 target probe 再动，配静态门/端到端夹具。属运行期渲染/索引线，独立于编译期类型线。

### 【第368刀 · handler target probe 结果】文本回调其实**是对的** —— 断点在更后面

方法：throwaway（iimpl message thunk 在调用 impl 后注入 `vb6_NotifyProbe(wMsg,(void*)lParam)`，按 x64 偏移解析 NMLVDISPINFO 回读 pszText 缓冲区；另 SendMessageW 探针打 LVM_INSERTGROUP ret + LVGROUP.iGroupId）。跑 ComCtlsDemo 15s。**用完全回退，src clean，未提交探针。**

**确定结论（读的是实际缓冲区，无歧义）**：
- LVN_GETDISPINFO handler 运行 **11684 次**，回写的文本**全对且非空**：`iItem=0→txt="item1"`、`iItem=1→txt="item2"`、`iItem=2→txt="item3"`… 11684/11684 非空。
- → **文本回调路径完全正常**。之前"Sorted 排序导致 shadow↔下标错位取空"的假设**被证伪**：handler 拿 iItem 取到的文本是对的。
- LVM_INSERTGROUP 发 4 次：请求 iGroupId_in=1,2,3,4（demo 自己的 1 基 ID），header 指针均非空，**返回 ret=0,1,2,3**。

**不确定 / 我的探针瑕疵**：
- SETGRPID 我读 `LVM_SETITEM` 的 iGroupId 全 =0，**很可能是我自己的偏移读错**：demo 的 `LVITEM_V60 { LVI As LVITEM; iGroupId As Long; ...}`，内嵌 `LVI`（含 4 个 LongPtr）在 x64 按 8 对齐会 pad 到 **56**，故 `iGroupId` 在**偏移 56 (u[14])**，而我读了 **52 (u[13])**=padding=0。**不能据此断言"组 ID 全 0"**。要重测必须用 u[14]。

**真正的剩余谜团（下一步 target probe）**：文本对、items 插入对、组也插了 —— 那"啥都不显示"来自**更后面**。首要嫌疑：**`ListView1.Sorted = True`（line 539）在 populate 之后触发 `SortListItems`/重建**，把已插的项删除重排；若这条重建链在 C3 运行期有缺陷（删了没加回、或重建后回调索引错位），最终就是空的。其次：GroupView 下组头绘制、以及"文本回调对了但 LV 没 invalidate/重绘"。

**下一步（368 真正的定位 probe，别急着改）**：
1. 修探针偏移（iGroupId 用 u[14]/偏移56 重读，确认 item→group 到底是不是 0/是否命中已插组 id）。
2. 在 `SortListItems` / `FListItemsSetSorted` 处 throwaway 打：Sorted=True 时对 LV 发的 LVM_DELETEALLITEMS/LVM_INSERTITEM 次数、结束后 `LVM_GETITEMCOUNT` 真实值。→ 判断"填充后又被排序清空/损坏"。
3. 若 itemcount 最终 >0 却不显示 → 转 GroupView 绘制/失效重绘线。

**纪律**：这轮又印证 367 教训——我**差点**拿"iGroupId=0"当结论，自查发现是探针偏移错，及时标为不确定。凡"计数为 0 / 值为 0"先怀疑探针口径，别直接定性。文本回调"对"这条因为读的是真实缓冲区内容、且逐条 item↔文本自洽，才敢定。

### 【第368刀 · Sorted-wipe 假设被证伪 + 范围大幅收窄】

用户指定 probe 结果（ListView1 = hwnd 000C05F4）：
- `[COUNT] ret=1000` 在 SORT 时刻 → **populate 后 1000 项都在**。
- `[SORT]` LVM_SORTITEMSEX 发 1 次（`SortListItems` 用**就地排序**，非 delete+reinsert）。
- ListView1 **没有** DELALL（有 DELALL 的是别的 hwnd C061E/1D061A，count 0/1）。
- **→ "Sorted=True 把项重建清空" 假设被证伪。**

`iGroupId` 用修正偏移 u[14]（`LVITEM_V60` 内嵌 LVI 在 x64 pad 到 56，iGroupId@56）重读：items 分到 **1,2,3,4 各 250** —— 分组关联**正确**（前一轮 u[13]=0 确系我偏移读错 padding，已澄清）。

**静态核对**：emit 的 `vb6_type_LVGROUP` 字段布局 = 真 `LVGROUPW` x64（cbSize0 Mask4 pszHeader8 cchHeader16 pszFooter24 cchFooter32 iGroupId36 stateMask40 state44 uAlign48），MSVC 对 `intptr_t` 自动 8 对齐无误 → **不是 UDT 布局 bug**（354 那一族的坑这里不复发）。且 INSGRP 探针实证 demo 传入 `iGroupId=1,2,3,4` + `mask=0x19`(含 LVGF_GROUPID)。

**唯一残留异常**：LVM_INSERTGROUP **返回 0,1,2,3**，而 item 引用 **1,2,3,4**。若 ret 真是"组 ID"→ item 引用的组与实插组错位 → GroupView 下无匹配组的 item 被隐藏（Vista groupview 语义）。但 LVM_INSERTGROUP 返回值语义本身存疑（部分 comctl 版返回插入索引而非 id；若如此则 id 仍是 1,2,3,4、无错位）。**不能据 ret 断定**。

**已排除清单**（都有硬证据）：通知派发断? 否(15247 到达)。结构偏移错? 否(LVGROUP/LVITEM 布局正确)。文本回调错? 否(回读缓冲区逐条自洽)。Sorted 清空? 否(count 仍 1000、无 DELALL)。

**下一步（换角度，别再在 SendMessage 计数上打转）**：items 存在、文本对、组也插了却不显示 → 需查
1. **GroupView 到底开没开 + 组头为何不绘**：probe `LVM_SETGROUPVIEW(4231)`/`LVM_HASGROUP` 与 `LVM_GETGROUPCOUNT` 真实值；确认 4 组真进了 comctl 的组表（若 LVM_INSERTGROUP 其实失败/被忽略，则 GroupView=True + 无可见组 = 全部 item 藏起来）。
2. **ListView1 内层子窗可见性/尺寸/重绘**：`Redraw=True` 后有没有 Invalidate；内层 SysListView32 的 GetWindowRect/IsWindowVisible。
3. 判别实验（最快）：**把 demo 的 `ListView1.Sorted=True` 或 `GroupView=True` 临时去掉**看数据是否出现 —— 若去掉 GroupView 就显示，坐实是组可见性规则；若仍不显示，则是子窗绘制/命中问题。判别实验可用一个改过的临时 .frm，不必动主夹具。

**纪律**：本轮再次只拿数据、不瞎改；"iGroupId=0"及时纠正为探针偏移误读。Sorted-wipe 证伪省掉一条错误修复路。属运行期渲染/组可见线，独立于编译期类型线。

### 【第368刀 · A 判别实验定论 + 机制落点锁定】GroupView OFF 一切正常 / ON 全隐藏

用户在干净 366/367 C3 下跑 `ComCtlsDemo_NOGroupView.exe`（临时把 ListView1 design-time `GroupView=True`→`False`，MainForm.frm 已回退未提交）：**数据 + 图标全部正常显示，一切正常。**

→ **唯一触发点 = GroupView 路径。** 非 GroupView 时 items 照常画（回调文本对、图标对），证实前面所有"派发/文本/偏移"排除是对的，问题只在 groupview 的组归属。

**确切机制（读源码 + 探针数据合起来）**：
`ListView.ctl:5162 FGroupsAdd`:
- `.Mask = LVGF_HEADER Or LVGF_GROUPID Or LVGF_ALIGN`（含 GROUPID），`.iGroupId = NextGroupID()`（5171），`NewGroup.ID = .iGroupId`（5172）—— demo **用自己 NextGroupID() 的返回值当组 ID，不采用 LVM_INSERTGROUP 的返回值**。
- 5199 `If This Is Nothing Then SendMessage LVM_INSERTGROUP ...`；**else 走 5207 `LVM_INSERTGROUPSORTED`**（`LVINSERTGROUPSORTED` 内嵌 `LVG` via `LSet` + `pvData As ISubclass`——**正是 354 那族结构**，ListView 有 ISubclass 故走这条）。
- 探针实测：`LVM_INSERTGROUP` ret=**0,1,2,3**，item 经 `FListItemGroup`→LVM_SETITEM(LVIF_GROUPID) 引用 **1,2,3,4**。

**根因（两条候选，需正式刀验证）**：
1. **INSERTGROUPSORTED 路径**：`LSet .LVG = LVG` 把 LVGROUP 拷进 LVINSERTGROUPSORTED 时，若 C3 对 `LVINSERTGROUPSORTED`/`LVGROUP` 的 x64 布局或 `LSet` 语义有偏差，comctl 收到的 iGroupId 落到错误偏移/为 0 → comctl 按 0 基自动分配 0,1,2,3，与 demo 自认的 1,2,3,4 错开 → groupview 隐藏所有 item（item 引用的组不存在）。
2. 或 **LVM_INSERTGROUP/INSERTGROUPSORTED 根本没成功建组**（返回 0,1,2,3 若实为"成功但 id 与传入不同"），且 demo 忽略返回值 → id 体系不一致。

**正式 368 修法方向（新派生线程做，别在本超长会话尾改）**：
- 先 **B 探针**：`LVM_INSERTGROUPSORTED(4255)` 也打点，dump 送进去的 `LVINSERTGROUPSORTED` 字节（尤其内嵌 LVG.iGroupId 落在哪个偏移、`pvData` 是否有效），并打 `LVM_GETGROUPCOUNT`/`LVM_GETGROUPINFO` 回读 comctl 真实登记的组 id。→ 判定是"LSet/结构 x64 布局错"还是"comctl 没采纳 id"。
- 若布局错（最可能，同 354 族）：修 `vb6_type_LVINSERTGROUPSORTED` 的 x64 布局（`LVINSERTGROUPSORTED { LVGROUP grp; ...  }` grp 需 56 字节 + 后续 ptr 对齐）与 `LSet` 拷贝宽度。
- 配夹具：最小 .vbp（ListView + Groups.Add + GroupView + Set .Group + LPSTR_TEXTCALLBACK），Test-Vbp 断言"LVM_GETGROUPCOUNT>0 且 item 引用组 id ∈ 已登记组"，或端到端 groupview 出组头。

**已彻底排除（硬证据）**：通知派发 · LVGROUP/LVITEM 结构偏移（emit 布局=真 LVGROUPW）· 文本回调 · Sorted 清空（count 仍 1000）。**A 实验正面确认 GroupView 是唯一切换点。**

**状态**：MainForm.frm throwaway 改动已 `git checkout` 回退；src clean；`ComCtlsDemo_NOGroupView.exe` 留在工作区根（*.exe 已 gitignore）备查，可删。

## 第369刀 RichTextBox Demo 点击崩溃（初步定性，待专攻）

### 现象
MainForm 点击 "RichTextBox Demo" 按钮 → `New RichTextBoxForm` → exe 崩溃退出。

### 崩溃码
- 进程退出码 = `0xC0000409`（`__fastfail` / MSVC `/GS` 栈保护触发）
- 实际 AV = 读 `0xFFFFFFFFFFFFFFFF`（-1 指针，即 `NULL_PTR` 在 `LongPtr` 里的无符号展开）
- 帧 #0 rva=`0x2e3d5f`（exe 内），后续帧在 ntdll/kernel（__fastfail 路径）

### 触发路径（throwaway auto-show 探针坐实，已回退）
`New RichTextBoxForm` 时 C3 UC 生命周期：
1. `UserControl_Initialize` → `Call RtfLoadRichedMod` → `LoadLibrary("Msftedit.dll")` — **成功**
2. UC 子窗创建 → `CreateWindowEx(RichEdit50W)` — **成功**
3. `UserControl_ReadProperties(Bag)` → 大量 `Bag.ReadProperty "XXX", Default` 调用
4. trace 显示：`ComCall 'ReadProperty' rcv=<PropBag ptr> host=0 cls=` × N 次 → 中间穿插 `ComGetProp 'hFont' rcv=<font obj> isFont=1`
5. 最后一次 `ComCall 'ReadProperty'` → **AV 读 -1 → crash**

### 关键线索
- `rcv=... host=0 cls=""` = PropBag 对象的 IDispatch 解析走 fallback 路径
- 大量 ReadProperty 调用后某一次拿到 -1 = PropBag 内部存储结构越界/空指针
- RichTextBox 有 **极多** ReadProperty 调用（244KB .ctl, 设计期属性 ~80+ 个）
- 崩溃不在第一个 ReadProperty 也不在前几个（trace 有 ~10+ 次成功的 ReadProperty 后才崩）

### RichTextBoxForm 结构
- 含 UC: CoolBar1, ToolBar1, FontCombo1, FontCombo2, **RichTextBox1**(244KB .ctl)
- Form_Load: `SetupVisualStylesFixes(Me)` + `New CommonDialog` × 3 + `GetLocaleInfo`
- 设计期数据: `RichTextBoxForm.frx` (2090 bytes: InitBands + InitButtons + TextRTF)

### 建议下一步（第369刀正式）
1. **定位崩点**：symbolize rva `0x2e3d5f` via `ComCtlsDemo.map`（需 `C3_COM_TRACE=1` + `--verbose` 产出 map），或在 VB 源码 `UserControl_ReadProperties` 逐段 `Debug.Print`/`Open For Output` 二分确定哪条 `ReadProperty` 触发
2. **查 PropBag 实现**：`vb6_bag_read()` / `Vb6Bag_Find()` / 数组边界 — 检查 C3 PropBag 是否对大量条目有容量限制、或某类型（`VT_DISPATCH`=StdPicture 引用型如 Font/Picture/OLE）的读取路径产 -1
3. **查 hFont 路径**：`GetProp 'hFont'` 返回 `isFont=1` 对象 — 这个 font handle 作为 `Set Me.Font = ...` 的一部分，如果 hFont 返回的 VARIANT 是 VT_DISPATCH(9) 且 pdisp=-1 → 后续 vtable call 崩
4. **A/B 隔离**：最小复现——一个 UC 有 `UserControl_ReadProperties` 里连续 50+ 个 `Bag.ReadProperty`，含一个 `ReadProperty "Font", Nothing` → 看是否触发同样 crash

### 状态
- src 干净，无改动
- throwaway 探针（Startup.bas auto-show）已回退
- 本轮确认：**不是** C3 编译期 bug，是运行期 PropBag/UC init 路径的指针安全问题

## 第373刀 CoolBar1 里 Command4/CheckBoxW1 不显示（诊断完成，修法留给下轮）

### 现象
ComCtlsDemo MainForm 里 `CoolBar1` 有 3 个 band：ImageCombo1 / CheckBoxW1 / Command4。运行只 ImageCombo1 出现，其它 2 个不显示。

### 关键 trace（throwaway file-log，已回退）
在 `CbrBand.Property Get Child`（`CbrBand.cls:121` 的 `Case vbString` 分支）里加日志显示：
```
Get Child for name=[CheckBoxW1] iter ProperName=[]        ← 空, 集合返回 1 项空
Get Child for name=[ImageCombo1] iter ProperName=[]      ← 空
Get Child for name=[Command4] iter ProperName=[]         ← 空
```
但**同一次运行**里别的地方（TimerImageList_Timer 等）看到 `Command4 => Command4`, `CheckBoxW1 => CheckBoxW1`, `ImageCombo1 => ImageCombo1` 的匹配 — 意味着 ContainedControls 集合本身能装这 3 个控件，问题在**归属窗口取错**。

### 根因（架构层）
`src/rtl/core/vb6forms/uc/uc_controls.c:36`：
```c
void* vb6_UserControl_ContainedControls = (void*)&g_uc_controls_singleton;
```
是进程级单例。`vb6_uc_controlsForm(coll)` (line 38) 在 `coll->formHwnd == 0` 时回落到 `vb6_ucCurrent->hwnd`。

`vb6_ucCurrent` 由 `vb6_UC_PushInstance(me)` 维护（uc_hostmodel_getprop 等入口 push）。但 **`ShadowCoolBar.ContainedControls` 是跨对象属性访问**：调用点在 `CbrBand`（一个 class）里，`vb6_ucCurrent` 未必是 `ShadowCoolBar`。所以 CoolBar1 的 ContainedControls 拿的是**别的** UC 的 formHwnd 集合 → 找不到目标控件。

### 修向（不是快刀，是新一层）
1. **cgen 层**：`SomeUCObj.ContainedControls` / `.Controls` / `.ParentControls` 这类"集合类属性访问"，emit 时把**接收者的实例指针**传给 accessor，让 `vb6_uc_controlsForm` 用 `SomeUCObj->hwnd` 而不是 `vb6_ucCurrent`。
2. **RTL 层**：`vb6_UC_Controls(me)` / `vb6_UC_ContainedControls(me)` 接受一个 `void* self` 参数（现在是 void 返回全局指针）；集合的 formHwnd 由 self 派生。
3. **回归锁**：跨 UC 集合属性 fixture — vbp 里一个 UC 内部持有另一个 UC，通过 class 方法访问后者 `ContainedControls`。断言集合 size 与被访问 UC 的 child 数一致。

### 现状
- src/tests clean（throwaway 已 `git checkout --` 回退）
- CoolBar 布局作为**已知限制**：不影响其他 UC 使用（ImageCombo1 恰好被 singleton 认到是因为它当前是 `vb6_ucCurrent` 或者别的巧合）
- 用户报告 "CheckBoxW1 和 Command4 都不显示" 的根源在此
- **建议下一轮专攻**：架构层"跨 UC 集合属性绑定"

### 相关但独立的既有修复
- 367 `ControlsEnumInit 快照 O(1)` 修的是 `For Each` 里 `EnumNext` 反复 collectChildren 的性能
- 368 `NextGroupID 0-based` 修的是 ListView GroupView
- 370 `DrawPanel On Error` 修的是 StatusBar 文本被 RenderPicture 吞
- 371 revert `make_picture icon-first` 修的是 ImageList 全线图标回归

373（本条）**是新一层的接收者绑定 bug**，不是上面任何一条的重演。


## 第373刀 已修复 (b789, 账 #305 第373刀) —— ContainedControls 绑接收者, 不再回落 vb6_ucCurrent

**诊断到落地只动两处 + 一个活靶 + 一道静态门** (上一节"修向"三条全部兑现):

| 半 | 文件 | 形状 |
|---|---|---|
| 发码 | `src/backend/cgen_util_com.cpp` `hostPseudoRtlSymbol` (全仓宿主伪成员符号的**唯一装配点**) | 表里 `UserControl/containedcontrols` 那一行改答 `vb6_UC_ContainedControls((void*)me)` —— 把**接收者**递进 RTL。其余行一字未动 |
| RTL | `src/rtl/core/vb6forms/uc/uc_controls.c` | 新增 `void* vb6_UC_ContainedControls(void* self)`: 归属窗口 = `vb6_UC_HwndOf(self)` (实例→宿主窗口), 无窗宿主用记录里的 `parent`, **self 给不出窗口时**才回落 `vb6_ucCurrent` (与改前逐字相同的老口径)。旧全局 `vb6_UserControl_ContainedControls` 保留为兼容别名, 只是不再被发码引用 |
| 声明 | `vb6forms_controls.h` / `vb6forms_uc_internal.h` | 生成代码经 `vb6forms.h` 伞头看见它 (缺声明 = C4013 隐式 int = x64 截断指针) |
| 活靶 | `tests/b789_uc_contained_controls/` | Uc789Outer 里嵌 Uc789Inner (Inner 装两枚 Uc789Leaf); `Cls789.Target As Uc789Inner` + `For Each c In Target.ContainedControls` = CbrBand.Child 的原形 (early-bound 直调 `vb6_Uc789Inner_prop_get_ContainedControls(me->Target)`, 过程头把 **Outer** push 成 vb6_ucCurrent) |
| 静态门 | `scripts/check_uc_contained_controls_authority.ps1` ([STATIC] uc_contained_controls_authority) | RTL 定义/派生/兜底形状 + 公开头声明 + 装配点唯一 + 非 RTL 代码不许再点名旧单例 + 夹具在位 |
| 形状针 | `Test-CodegenNote uc_contained_controls_receiver_bound_shape` | 必须有 `vb6_UC_ContainedControls((void*)me)`; 不许有 `vb6_UserControl_ContainedControls` |

**A/B 实证 (同一份夹具, 两台编译器, x64 与 x86 都跑)**:

| 编译器 | 输出 |
|---|---|
| 改前 (源码 `git stash` 后重编) | `B789-INNER=1` ← 枚举到**外层**窗口的孩子 (只有 Inner1 这一枚) |
| 改后 | `B789-INNER=2` / `B789-OWN=2` (`For Each` 直用 `UserControl.ContainedControls` 那一形也一并锁住) |

**发码实测 (ComCtlsDemo, 改前→改后)**:
- `CoolBar.c` 的 `vb6_CoolBar_prop_get_ContainedControls` 体: `vb6_ret_ContainedControls = vb6_UserControl_ContainedControls;` → `vb6_UC_ContainedControls((void*)me)`
- `FrameW.c:2564` 的 `For Each ControlEnum In UserControl.ContainedControls` 同形改道 (同一装配点)
- `CbrBand.c:139` 的调用点**一字未动** (`vb6_CoolBar_prop_get_ContainedControls(vb6_CbrBand_ShadowCoolBar((void*)me))`) —— 绑定发生在 getter 体内, 所以每个跨对象调用点自动拿到正确实例

**为什么绑在 getter 而不是调用点**: 四份 .ctl 的 getter 体都是 `Set ContainedControls = UserControl.ContainedControls`, 而 `UserControl.<成员>` 在整个仓里只有 `hostPseudoRtlSymbol` 一个装配点 (§B120 定的)。改这一处 = 同时覆盖 getter 体与 .ctl 内直接 `For Each` 那一形, 不必给每个 `SomeUC.ContainedControls` 调用点各写一遍接收者。

**已知边界 (不在本刀内)**: 单例的 `formHwnd` 每次取用现算, 与 `vb6_UC_ParentControls` 同形 —— 消费点都是"取到即用"。若要长期持有这枚集合指针并跨实例复用, 得另立一账 (VB6 是每实例一枚真集合)。
**另一格 (既有, 与本刀无关)**: `.ctl` 里的**标准控件孙辈** (孙辈 = 容器子控件内再嵌的那一层) 不创建 (`emitNestedUcKids` 只补工程 UC) —— 本刀夹具因此用"内层 UC 装两枚工程 UC"而不是两枚 CommandButton。


## 第374刀 已修复 (b790, 账 #305 第374刀) —— PropertyBag 图片项交给 oleaut32 判型; HIMAGELIST 不许折 32 位

**用户读数**: ComCtlsDemo 左下 StatusBar 的面板图标应当是黄色小图标, 实际是"带灰的、且不透明"。

### 根因 (两条, 第二条是 371 那次"图标全线丢"的真正原因)

1. `vb6_bag_make_picture` (uc_propbag.c) 自己重造图: 把 StdPicture 流按 "24bpp DIB + 1bpp AND 掩码"
   解出来, 把掩码为 1 的格**涂成 &HC0C0C0 银灰**再包成 `PICTYPE_BITMAP`。
   ⇒ (a) "透明"变成画上去的颜色, 面板底色不是银灰时就是灰方块;
      (b) `.Type` 答 1, Common.bas `RenderPicture` 走 `.Render` (StretchBlt) 而不是 `DrawIconEx`,
          掩码根本不参与;
      (c) 图标**自带的**银灰像素 (16 色调色板 index 7) 与烘进去的透明同色, 分不开。
2. `vb6_di_ImageList_AddIcon` / `vb6_di_ImageList_ReplaceIcon` 把 **hImageList 也 zero-extend 成 32 位**
   (那两条 `(uintptr_t)(uint32_t)` 是从 `AddMasked` 抄错的参数位)。HIMAGELIST 不是内核句柄,
   是 comctl32 堆上的指针 (x64 实测 0x1F7_00D8A790) —— 截断后 `ImageList_ReplaceIcon` 对**任何**
   icon 都返 -1。364 刀那条"句柄都在低 4GB"只对 HBITMAP/HICON 成立。
   ⇒ 371 当时"连 IDI_APPLICATION 都拒"的结论是错的: 拒的不是图标, 是我们自己折过的清单句柄。

### 判型权威 = oleaut32 (VB6 用的就是它)

throwaway 探针 (`.temp/picprobe.c` / `picprobe2.c`, 喂 MainForm.frx 里 7 枚 StdPicture 流):

```
clsid@0x158 : OleLoadPicture(从 'lt' 起) -> Type=3 (PICTYPE_ICON), Handle=真 HICON
              GetIconInfo: 16x16 color+mask;  Width=423 himetric
              ImageList_ReplaceIcon(himl, -1, that HICON) = 0, GetImageCount=1
```

即 oleaut32 把这些块**认成图标**, 而且那枚 HICON 直接被 comctl32 收下。所以修法是把字节原样
交给 `OleLoadPicture` (IID_IPictureDisp —— 下游 `.Type`/`.Handle`/`.Width` 都是晚绑定, 请求
IPicture 会拿到非 disp 的 vtable), 手搓那份只留作 fallback。

**流长度只认头里那个 cbSize** (`'lt'` 后面 4 字节), 不信调用方给的 n —— 那个 n 是
`lnext - 12 - nbytes`, 遇到头里 lnext 写坏的项会远大于真实长度, 照它 memcpy 就是越界读
(实测 ComCtlsDemo 启动期 ImageList.ReadProperties 的 nested bag 上 av read 0x158e7ed7ff4;
栈: vb6_bag_ole_picture -> memmove)。

### 判据

| 面 | 旧 | 新 |
|---|---|---|
| `Picture.Type` | 1 (bitmap) | **3 (icon)** |
| `ImageList_ReplaceIcon` 收不收 | 0 张 (拒) | **1 张** |
| 洋红底上 DrawIconEx 后"还是洋红"的像素 | 256 (一枚没画) | **119** (0<n<256 = 掩码生效) |
| StatusBar 面板底色 | 银灰方块 | 面板自己的 240,240,240 (只留图标自带银灰 29 格) |

活靶 `tests/b790_bag_picture_icon` 的 XF790.frx = 从 MainForm.frx 原样搬来的 1564 字节 InitPanels bag
(第 1 个面板的 Picture 就是那枚 16x16/4bpp 图标)。A/B 同一份夹具两台编译器:
旧 `TYPE=1 / IML=0 / TRANSP=bad(256)`, 新 `TYPE=3 / IML=1 / TRANSP=ok(119)`。

静态门 `scripts/check_bag_picture_ole_authority.ps1` ([STATIC] bag_picture_ole_authority):
oleaut32 先于手搓 / cbSize 定长且夹边界 / IID 是 Disp / fallback 仍在 / DI 两个 ImageList 桩
不许再折 hImageList / hIcon 的 zero-extend 仍在 / 夹具在位。

### 现场读数 (ComCtlsDemo, PrintWindow 抓状态栏左侧 40x23)

改后: `240,240,240 x704`(面板底色) + `255,255,0 x36`(黄) + `0,0,0 x84`(黑描边) +
`192,192,192 x29`(图标自带银灰) —— 没有整块银灰方块了。

### 已知边界 (本刀不碰)
- `.ctl` 里跨模块的 `Private Declare` 看不见 ⇒ 发码走**隐式 int**, `ImageList_Create` 的返回值被
  截成 32 位。夹具第一版就栽在这 (Declare 必须写进调用它的那个 .ctl, 与语料 ImageList.ctl 同口径)。
  这是 cgen/Declare 的另一笔账, 不在本刀。
- 值形态 `x = DeclareFn(a, pic.Handle)` 的实参**不做** VARIANT→LongPtr 拆箱 (语句形态会)。
  语料用的都是语句形态, 故本刀不扩大。
