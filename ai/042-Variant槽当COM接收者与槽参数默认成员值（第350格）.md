# 第 350 格：Variant 槽当 COM 接收者 / 槽(参数) 的默认成员值

承第 349 格（`ai/041`）。本格先修用户报告的**启动白屏 15 秒**，再收两个仍开着的缺口
（RS2/RS3 探针）。三件都在本格收口，CI `46879548266`（head `e1d6f4cc`）**23/23 绿**。

## 一、启动延迟：ParamArray 形参的 For Each 发成了 COM 枚举

现象：`.temp/k349/out/Project1.exe` 窗口出现前白屏 15.7s / 14.5s，VB6 原版 35ms。

定位链（每一步都留了可复用探针）：

1. `vb6_timeMark`（`C3_TIME_TRACE=1`）证明 `vb6_ShowForm` 自身 62–64ms、`Form_Load` 0.2ms
   ⇒ 十几秒全在 **ShowForm 之前**（建控件 / `UserControl_Initialize`）。
2. `C3_MEMOBJ_TRACE=1` 看到 `[MOBJ] new obj kind=9` 之后 `ComSetProp 'ForeColor'` 循环到 idx=20530。
3. `[LVSET]` 探针落在 `ucFilterList.AddItem` 的 `For Each si In subItems`：把 ListItem 一路写到
   32767 个子项（`SetItemSub idx=12 sub=65..32767`）。
4. 根因在 `src/backend/stmt/cgen_control.cpp`：ParamArray 的 `isPA092q` 分支只写在
   `if (isCollArray)` 里，而 ParamArray 形参既不在 `knownArrays_`、也不在符号表
   （`isArray=false`）⇒ 掉进 COM 枚举分支，发成 `vb6_ForEach_InitVariant(&subItems)`
   —— 把 `SAFEARRAY**` 当 `VARIANT*` 解，枚举不终止。
5. 修法：`isPA092q` 判定之后补 `if (isPA092q && !isCollArray)`，强制走数组路径。

修后冷启动 63 / 73 / 84 / 86 / 87 / 98 / 101 ms（VB6 原版 35ms）。夹具
`tests/b618_paramarray_foreach` 四档盖住「多实参 / 少实参 / 零实参 / 循环体自增下标」。

顺带记一条教训：这个缺陷**非确定性**（首跑 15s，快跑 379ms 不触发），单次计时不足以判绿。

## 二、缺口 2（RS3）：Variant 形参的成员链 → C2172

`Sub Dump(ByRef rs As Variant)` 里 `rs.Fields.Count` / `rs.EOF` / `rs.MoveNext`：C 侧 `rs`
是整只 `vb6_VARIANT`，而 `vb6_ComGetIntProp` / `vb6_ComCallObject` / `vb6_ComGetProp` /
`vb6_ComCall` 收的都是 `IDispatch*` ⇒ 每个站点一个 C2172。

新增**唯一口径** `CCodeGen::variantReceiverToObject`（`src/backend/cgen_util_com.cpp`，
声明在 `detail/util/cgen_helpers.inc`）：认裸名 / `(*x)` / `me->x`，命中则包
`vb6_VariantToObjectVal(...)`。接入三处：`resolveComValue` 旁、`resolveComMarkerForPack`
（`cgen_expr_call_com_bind.inc:305` 附近）、`cgen_call.cpp` 的无括号方法站。

**判据的关键一条**（第一版漏了，CI 打回六格）：接口/类视槽不是 Variant 槽。
`Private m_iv As IK3138`（k3138）、`Dim mv As K165Iface`（k165）在 C 侧分别是
`vb6_ivref_*` 与结构体，被包成 Variant 之后取 `.vt` 就是 C2440/C2223。最终判据：

```
符号表 Variable && type==Variant && variableTypeName 空 && srcTypeName 空
&& (sourceModule 空 || 与本模块同名)
```

符号表查不到时才退回发码簿记 `knownVariantVars_` —— 它是**扁平名字表**，这次撞名正是它。

## 三、缺口 1（RS2 / `v(k)`）：默认成员的值是标量时静默答空

`槽(参数)` 由 RTL `vb6_VariantSlotIndexGet` 运行期判档：持对象 ⇒ 默认成员；否则数组读。
对象那一支原先借 `vb6_ComGetDefaultValue(vb6_ComCallObjectDefault(...))`，而
`vb6_ComCallObjectDefault` **只答「调用结果本身是对象」**那一档：`Dictionary.Item("k")`
这种返回标量的默认成员一律答 NULL，再套一次**无参** `DISPID_VALUE` 就交回 Empty
—— 读数空串、`Err=0`，不报错也不对。

修法：新增 `vb6_ComCallDefaultVariant(disp, args, argc)`（`vb6com_invoke.c`，保留
`ComCallObjectDefault` 那套 dispid 归约：默认成员 → 按名问 `Item` → `DISPID_VALUE`），
对象支改走它。

同一格里还钉死一个真坑：`vb6rtl_com.c` **不 include `vb6com.h`**（两模块不互相 include 头），
缺原型在 C 里是「隐式 int」⇒ 64 位返回值被截成低 32 位 ⇒ `IntoSlot` 读到垃圾 `vt`、
`default` 支把 `llVal` 当数组指针去 `ChangeType` ⇒ **av read 0xC0000005**。
就地 `extern` 那一行不是风格问题，是必需项（注释里写明了）。

夹具 `tests/b619_variant_recv_com`（用 `Scripting.Dictionary` 代替 `ADODB.Recordset`：
本机 ADO 的 server 游标 + 无连接 `Open` 自己就报 `0x80040154`，与编译器无关）：

```
619-a=1  619-b=True  619-c=1  619-d=2  619-e=0  619-f=0  619-g=1  619-h=7
```

x64 与 x86 逐字相同；八档分别盖住成员读 / 带实参成员调用 / 默认成员（参数 + 局部两形）/
写穿透 / 无括号方法。

## 四、本格留下的口径与坑

- **RS2/RS3 的运行期验收仍卡在本机 ADO 环境**：`rs.Open`（server 游标 + 无连接）必报
  `0x80040154`，`rs.CursorLocation = 3` 在 C3 侧发码未生效，改不动。编译器侧两处断点
  （C2172 / 静默默认成员）已收口并用 Dictionary 形状钉住；ADO 那台的验收口径待定。
- 发码形状：本格改了 30 份存量语料的发码（都是 Variant 接收者那一句），已按 CI 回传清单
  `-Bless` 登记两次（第一次登记后因接口视槽判据修正又变了一次）。
- 登记顺序照旧：代码 → 夹具 → rebless（CI 回传）→ 清单提交 → CI 绿 → 本条记录（`[skip ci]`）。