# BSNOWCALC (SnowCombo/SnowCalcBox) x86 编译 triage / 接手起点

工程：`C:\Users\Administrator\Desktop\BSnowComboCalc\SnowCalcBox.vbp`（Type=Exe，Startup=frmMain，x86；
引 stdole2.tlb）。组成：UserControl `Source\SnowCalcBox.ctl` / `Source\SnowCalcButton.ctl`、Form
`Test\frmMain.frm` / `Source\frmCalculator.frm` / `Source\frmSnowCalcButtonAbout.frm`、Module
`Source\basSnowCalcBox.bas`。参考 exe：`SnowCalcBox.exe`（909KB，32 位）。

首轮 `--arch x86` 编译：**exit=1，24 个 C 错误**，无 exe。分 **3 个独立根因簇**（各是一处 C3 能力缺口，
本 session 建议按 B→A→C 逐簇修，每簇单独验证、别一把梭）：

## 簇 B（最大，12 错：C2065 me 未声明 + C2223 ->events）— Form 自定义事件
- 现象：`frmCalculator.c(16656/16657/16666/16667/16675/16676)` 发 `me->events->onpCancel/onpOk(...)`，
  但这些过程是 `static void vb6_frmCalculator_cmdCancel_Click(void)`（**Form 事件过程，没有 `me`**）。
- 源码：`frmCalculator.frm:1397-1398` 声明 `Event pOk()` / `Event pCancel()`，`1670/1675/1679`
  在 `cmdCancel_Click` / `cmdOk_Click` / `Form_Deactivate` 里 `RaiseEvent pCancel/pOk`。
  VB6 里 **窗体也能声明自定义 Event + RaiseEvent**（窗体本质是类，外部可 `WithEvents` 接）。
- 根因：`src/backend/module/cgen_com_events.cpp:113` `visit(RaiseEventStmt&)` 写死
  `c_.emitLine("if (me->events && me->events->" + callbackName + ")")` + 116 同样 `me->events->...`。
  只支持 UC/Class（其过程带实例 `me`）；Form 的过程是静态无 `me`，且 Form 没有 UC 那套 `->events` sink 容器。
- 修法方向：
  1. 判定 `currentModule_` 是 Form（非 UC/Class）时，RaiseEvent 的实例基址不能用 `me`——要用该 Form 的
     **全局默认实例**（C3 里 Form 单例；查 `vb6_form_*` / 默认实例指针怎么拿，与 `vb6_form_hwnd_<F>` 同源或
     另找 form instance 对象符号）。
  2. 确认 Form 是否也生成了 `->events` sink 表（`emitEventSink` / events 容器）。若 Form 没建 sink 容器，
     需要给声明了 Event 的 Form 也建（否则 `->events` 仍无从属）。
  3. 保持 UC/Class 那一路不变（`ucLane47` 已区分 isUserControlDoc）。加反钉门防回归。

## 簇 A（C2440 变体↔整型，7 错：frmMain.c 3525-3539 + SnowCalcBox.c 1088）— 控制数组下标/循环变量
- 现象：`frmMain.c(3525/3527/3528/3536/3538/3539)` `无法从 vb6_VARIANT 转换为 int`：`vb6_CtrlArr_GetAt(&vb6_arr_cmdList, i)`
  与 `vb6_GetControlText(vb6_CtrlArr_GetAt(&vb6_arr_Frame, i))` 里下标 `i` 是 **Variant**（源码 `Test\frmMain.frm:942`
  `For i = 0 To Me.Frame.Count - 1`，`i` 未显式定型 → Variant），`vb6_CtrlArr_GetAt` 收 int32_t → 没做 `vb6_VariantToLong(i)`。
- `SnowCalcBox.c(1088)` 是反方向 `无法从 int 转换为 vb6_VARIANT`（某 Variant 槽被 int 直接初始化）。
- 根因：控制数组下标（以及可能 For 循环变量当 Variant）传进按 int 取元素的 `vb6_CtrlArr_GetAt` 时未把
  Variant 实参转 long。
- 修法方向：控制数组下标发射处，若下标表达式类型是 Variant，包 `vb6_VariantToLong(...)`。定位
  `vb6_CtrlArr_GetAt` 的生成点（grep 后端 `CtrlArr_GetAt`），在实参处加装箱。SnowCalcBox.c:1088 的
  int→VARIANT 初始化单独看（应是某处把标量赋给 Variant 槽没走 VariantFromValue）。

## 簇 C（C2440/C2110/C2198，frmCalculator 16693/16695/16908 + 16693）— 控件文本 String↔Double
- 现象：`16908` `(double)vb6_GetControlText(...)`（把 BSTR 强转 double，非法 C2110 + C2198 参数太多）；
  `16693/16695` `vb6_CStrDbl(vb6_Val(...))`→double 又传给 `vb6_Clipboard_SetText(BSTR)`（double→BSTR）。
- 源码：`frmCalculator.frm` 里 `lbL.Caption = Val(lbL.Caption) / 100`、`Clipboard.SetText Val(...)` 这类——
  VB6 里控件文本(String)进数值上下文隐式 `Val`、数值结果赋给 String 属性隐式 `CStr`。C3 把控件属性读当成
  已是 double / 或漏了 CStr 包装。
- 根因：String 属性读用于算术 / 数值结果写入 String 属性时，缺 `vb6_Val` / `vb6_CStr` 隐式转换。
- 修法方向：二元运算/赋值目标类型与实际表达式类型不符时（String↔数值），按 VB6 隐式转换口径插入 Val/CStr。
  定位算术与属性写的类型闸。

## Form 事件覆盖审计（2026-12-20，本 session）
C3 已派发标准 Form 事件（`cgen_form_wndproc_dispatch.inc` + `create.inc`，19 个）：
`Initialize Load Activate Deactivate Resize Paint QueryUnload Unload GotFocus LostFocus
Click DblClick MouseDown MouseUp MouseMove KeyDown KeyUp KeyPress Terminate`。

**缺口 1 — 原生拖放事件 `DragDrop` / `DragOver`**：未派发。源码里 frmMain 等没用；但作为 Form/Control
事件族是缺的。只有 OLE 那套（`cgen_form_wndproc_dispatch.inc` P20-44 撤销 OLEDrop 目标、
`cgen_form_ctrl_style_apply.inc`/`cgen_form_show.inc` 的 `_nOver/_nDrop` = OLEDragOver/OLEDrop）。
补：`DragMode=vbAutomatic`/`Control.Drag vbDragRaise/vbDragPoint/vbDragCancel` + 目标收 `_DragOver/
_DragDrop`（WM_ 拖放或 mouse 序列驱动）。属独立小刀。

**缺口 2 — Form 作为自定义事件源（= 簇 B，本项目真用）**：
- 证据：`frmCalculator.frm:1397-1398` `Event pOk/pCancel` + `1670/1675/1679` `RaiseEvent`;
  `SnowCalcBox.ctl:637` `Private WithEvents wCalc As frmCalculator` + `894/898 wCalc_pCancel/wCalc_pOk`。
  VB6 合法：窗体是类，可声明 Event/RaiseEvent，宿主可 `WithEvents` 订阅。
- C3 现状：`cgen_com_events.cpp:92 visit(RaiseEventStmt&)` **无条件** `me->events->onX`（113/116），
  无 UC/Class/Form 分支；Form 事件过程是 `static void vb6_<form>_X_Click(void)`（无 `me`）→ C2065。
  且没有给 Form 建 `->events` sink 容器、`WithEvents X As <Form>` 的连接也未支持。
- 补起来要三件事一起做:
  1. 给声明了自定义 Event 的 **Form** 建事件 sink 容器（对齐 UC/Class 那套 `->events`，宿主 `WithEvents` 挂上）。
  2. `visit(RaiseEventStmt)` 按当前模块种类选实例基址：UC/Class 用 `me`；**Form 用其默认实例**
     （查 Form 单例/默认对象符号；或给 Form 的每个事件过程加实例形参）。
  3. `WithEvents wCalc As frmCalculator` 订阅侧:确认 C3 能解析「形参类型是某 Form」并接其事件源
     （现有 `WithEvents` 只认类/UC? 需验）。
  → 这是一条独立能力刀（form 事件源 + 宿主订阅），别和 A/C 的局部装箱混在一次改里。

## 验证 / 收尾
- 每簇改完：`check_stale_build.ps1 -Fix -Build` 全量重编（改后端共享处必做，且核对 C3.exe mtime 真的更新了——
  本机 ninja 对共享头/类头标脏不可靠，见 memory），再编 SnowCalcBox x86 看该簇错误清零、无新错。
- 全绿后与参考 `SnowCalcBox.exe` 比运行（计算器主流程：输入、运算、pOk/pCancel 回传、按钮控件数组布局）。
- 各簇落地后照惯例上 emit-shape / 静态门防回归（尤其簇 B 的 Form 事件是新增能力，值得钉 `Test-EmitcShape`）。
- 参考 exe 909KB 且能跑，说明 VB6 接受 Form 自定义事件 → 簇 B 是真需求，不是工程写错。

## 关键调研 (2026-12-20): 簇 B 是"窗体对象模型"大特性, 非小修
实测生成码 (session 99668111675500_12952):
- frmCalculator **没有** `vb6_cls_frmCalculator` 类 struct; 事件过程全是 `static void vb6_frmCalculator_cmdCancel_Click(void)` (无实例)。
- 窗体在 C3 里是 **HWND 单例** (`vb6_hwnd_frmCalculator` + 全局量), 不是带 `->events` 的对象实例。
- `WithEvents wCalc As frmCalculator` 因此**无对象可挂 sink**; `visit(RaiseEventStmt)` 硬发 `me->events` 也就无处寻 `me`。
→ 结论: 簇 B ≠ 换个实例指针。要做的是给**声明 Event 的 Form 造 COM 对象 + events sink 容器 + 默认实例 + `WithEvents X As Form` 宿主连接**, 属改共享 cgen_form 窗体模型的**独立能力刀** (回归面 = 所有 GUI 工程, 且无本机像素测可验)。

**据此调整顺序建议**: 先 A (控制数组下标 Variant→int) + C (String↔Double 隐式转换) 两个**局部装箱闸** (低风险、立刻降错误、让编译逼近 link 可 `--emit-c`/真跑验证); 簇 B (Form 事件源) 与 DragDrop/DragOver 各自作为**独立刀**专门设计+分片跑 GA。之前"OK→B先"是在以为 B 小的前提下; 现证据显示 B 是模型级特性, 故回退到先 A/C。

## 簇 A ✅ 完成 (2026-12-20)
控件数组 `vb6_CtrlArr_GetAt(&vb6_arr_X, idx)` 的 `idx` 在 5 处发射点直接透传, Variant 下标 (如 `For i` 隐式 Variant 变量) 撞 int 形参 → C2440 VARIANT→int。
修法: 复用既有 blessed helper `CCodeGen::ctrlIndexIntArg(Expr&)` (账 #305 第381刀, cgen_util_ctrl.cpp:2899) —— 确为 Variant 标量才包 `vb6_VariantToLong`, 真 int/字面量原样交, **既有工程 emit 逐字节不变 → 零漂移**。
改动点 (全部把 `emitExpr(*positional[0]); idx=lastExpr_` 换成 `idx=ctrlIndexIntArg(*positional[0])`):
1. `cgen_expr_call.cpp:104` — 裸 `cmdList(i)` 调用形态 (默认成员/值)。
2. `cgen_expr_member_precheck.inc:445` — `cmdList(i).Move`/`.Caption` 等**成员访问接收者** (本簇主力, frmMain 3525/3528/3536/3539)。
3. `cgen_setlet.cpp:122` — 属性写 `cmdList(i).Visible=`。
4. `cgen_assign_stmt_special.inc:270` — 默认成员写。
5. `cgen_assign_stmt_special.inc:522` — 具名属性写。
证据: SnowCalcBox x86 24→22→**18** C 错; frmMain 4 处 C2440 全消。余 18 = 簇 C (5) + 簇 B (12, me->events) + SnowCalcBox.c:1088 (1, 归 C)。

## 簇 C 现状 (比 triage 散, 4+ 种不同表现, 待逐个设计)
- `SnowCalcBox.c:1088` `me->m_Style = <long>` → 赋 long 给 Variant 字段, 缺 `VariantFrom*` 装箱。
- `frmCalculator.c:16693` `_ag4(double) = vb6_CStrDbl(vb6_Val(text))` → `Val` 结果被误再包 CStrDbl (BSTR→double)。
- `frmCalculator.c:16695` `SetText(_ag4<double>)` → 数值传字符串形参, 缺 `CStr`。
- `frmCalculator.c:16810` `vb6_CStr(str + str)` → **两字符串当 C `+` 指针加** (C2110) + CStr 参数太少 (C2198); 应发 `vb6_StrCat`/`&`。
- `frmCalculator.c:16908` `(double)(vb6_GetControlText(...))` → **BSTR 直接强转 double**, 应经 `vb6_Val`。
→ 至少 3 类共享 codegen 闸: (i) 字符串入数值上下文→`Val`; (ii) 数值入字符串上下文→`CStr`; (iii) 字符串 `+`/`&`→`StrCat`。均触共享二元/实参打包码, 回归面大, 靠 GA 全语料验。
