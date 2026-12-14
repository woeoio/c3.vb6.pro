# 第383格：Set 语句的非左值目标、类字段的 `As New`、限定调用丢形参表

## 撞见

VBMAN ActiveX DLL 修完第 382 格后余 24 条（`C2440` 10、`C2106` 6、`C2065` 5、
`C2198` 2、`C2102` 1）。逐条看，源码侧只有四种形状，却横跨四个站：

```vb
Set Dic(key) = Nothing          ' ① 目标文本是 vb6_X_prop_get_Y(...) —— 属性 Get 不是左值
Set d.Item("k") = o             ' ② 目标被包一层 vb6_VariantFromComResult(vb6_ComCall(...))
Private m_Fso As New FileSystemObject   ' ③ 类模块字段 As New（类模块的模块初始化函数里没有 me）
Common.Version(HostApp)         ' ④ 类里也有同名 Version；限定调用拿到的是类成员
```

## 诊断

**① `C2102` 1 + `C2106` 4 + `C2440` 4。** `Set <集合元素> = Nothing` 的赋值侧只看
「目标是不是变量」，`vb6_X_prop_get_Y(...)` 这种调用文本被当左值取址 →「左操作数必须为左值」。

**② `C2440` 5 里的晚绑定那档。** 目标写成
`vb6_VariantFromComResult(vb6_ComCall(d, L"Item", ...))`，`tryRewriteCOMLvalue` 认不出壳，
既不改写属性集，也不肯当 COM 左值 —— 两头落空。

**③ `C2065` 5。** `As New <COM 类>` 的字段在**类模块**里也会被塞进模块初始化函数
（`vb6_mod_<类>_init`），那里没有 `me`，字段裸名无从落脚。

**④ `C2198` 2。** `Common.Version(HostApp)`：全表查找先命中本类自己的 `Version`
（非 external）→ `cgen_expr_call_callee_params.inc` 按老规矩「借到别家同名过程就丢形参表」，
于是 `Optional HostApp As Object` 的 `_has_HostApp` 尾标记一枚不发 → 参数太少。

## 修法

1. `cgen_setlet_set_prop.inc`：`Set <目标> = Nothing` 且目标文本以
   `vb6_<X>_prop_get_<Y>(` 开头时，先问 `findClassMemberWriteParams(cls, mem, isSet=true)`；
   命中就 `tryRewriteCOMLvalue(target, "NULL", nullptr, true)` —— 走 Pattern C/D2，
   发 `prop_set_Y(..., NULL)`。`Nothing` 在 C 侧本来就是 `NULL`，语义不需要另造。
2. `cgen_util_comwrite.cpp` `tryRewriteCOMLvalue`：目标以
   `vb6_VariantFromComResult(<inner>)` 起头且 `<inner>` 是 `vb6_ComCall(` /
   `vb6_ComCallByDispid(` 时，**递归进 inner**。剥掉那层壳，晚绑定 Set 左值就回到
   「对象 + 成员名」的形状，落到既有的 `vb6_ComSetPropArg`。
3. `cgen_decl_var.cpp`：`As New <ComClass>` 的模块初始化语句整条包进
   `if (!isClassModule_)`。类模块字段的惰性实例化由**用点**的 `knownNewVars_` 判据负责
   （每处引用前发 `if (!me->F) me->F = <new>;`），初始化函数里那句话本来就是错的。
4. `driver_crossmod.cpp`：`qualifiedProcSyms` 原来只在**两边都是标准模块**时登记
   `<mod>$x$<proc>`。改成各边独立登记（非类模块那侧就登记），标准模块过程撞上类成员时
   也有了自己的限定键。
5. `cgen_expr_call_callee_params.inc`：
   - `ownQualifier383`：`funcSym->sourceModule` 的小写 == 限定符时**不许丢**形参表
     （`Common.Version(HostApp)` 正是这一档）；
   - 真要丢时，先 `symTab_.lookupQualifiedProc(qual, member)` 重取，再退回
     `findModuleQualifiedFunction(*node.callee)`，两边都空才维持改前的「丢表」。
6. `driver_crossmod.cpp` 注入站：裸键被**本模块的类成员**占着时（`localSym` 非空），
   标准模块那一份仍按 `<modLower>$x$<key>` 落一份（带形参表 + `sourceModule`）。类成员那侧
   不新增键，裸键行为逐字不变。

## 读数

- VBMAN x86 编译错误：**24 → 7**。
  `C2102` 1 → 0、`C2106` 6 → 2、`C2065` 5 → 0、`C2198` 2 → 0、`C2440` 10 → 5。
  残 7 条：`cTlsReMaster.c(498)`、`cLang.c(70)`、`cWebSocketClient.c(726)`、
  `cWebSocketServerClient.c(165)`、`Demo.c(867)` 的 `C2440`，
  `ToolsTlsThunks.c(9578)(9582)` 的 `C2106`（下一刀的靶子）。
- 新夹具 `tests/b626_setnothing_qualopt/`（工程名 `B626Proj`，模块 `B626`）：
  - ① `B626Bag.Item` 的 Get/Set 是一对，`Set bag(1) = it` / `Set bag(1) = Nothing`
    都落在访问器上，`Sets` 从 1 涨到 2；
  - ② `Set d.Item("k") = d`（`d As Object` 取 `Scripting.Dictionary`）走剥壳后的
    `vb6_ComSetPropArg`，随后 `d.Item("k").Count` / `d.Count` 都答 1；
  - ③ `B626Inner` 的 `Private m_Col As New Collection` 由用点惰性实例化，`Count` 答 2；
  - ④ `B626Inner.Version(Optional HostApp)` 转发 `B626Common.Version(HostApp)`，
    `it.Version(it)` 答 `common-given`、`it.Version` 答 `common-missing`
    （形参是对象时按 `HostApp Is Nothing` 判缺席 —— 见下面「顺带记下」）。
  - 真机读数（`.temp\b626vb6`，VB6Mini `/run` 写文件）：
    `2 / common-given / common-missing / 1 / 2 / 1/1 / DONE`；
    C3 x64 与 x86 逐字相同，exit 0。
- 两个架构都入册（`b626_setnothing_qualopt` / `_x86`）。

## 账

- 夹具 census：475 个 / 入册 466 / 基线挂账 9 / 两头不靠 0。
- `tests/run_tests.ps1 -Category compile`：PASS=161 FAIL=1 SKIP=0 TOTAL=162 ——
  唯一的红是 `manifest_coverage`（新夹具 3 份输入未登记，不是发码回归：1160 行里
  相同 1156 / 硬判 0）。
- GA `47169756154`（`dd497871`）只红 `Tests (compile #1)`（同一个 manifest 门）；
  CI 按 `[bless-emit]` 自己把清单写回 `ci/emit-manifest`，本地用它的清单 bless
  （新增 3 行、改写 0 行）落成 `d245b639`；GA `47172871275`（`70d159d0`）**23/23 全绿**。

## 顺带记下（未开刀）

- **`IsMissing` 对定型 Optional 恒假。** 夹具原先写 `If IsMissing(HostApp)`，
  真 VB6（`Optional HostApp As Object`）一律答「有」，因为手册口径是 IsMissing 只认
  Variant 形参。C3 现在按「真缺席」答 —— 与 VB6 分歧，夹具改用 `Is Nothing` 绕开。
- **`Dim d As Variant` 上的 `Set d = CreateObject(...)`** 发 `void* _vref0 = ...` 赋给
  VARIANT 槽 → `C2440`（夹具改用 `As Object`）。
- **`Set d.Item("k") = <工程类实例>`**：右值发 `vb6_ComPackValue(it)`，把裸实例指针
  当标量装进 VARIANT（`d.Add` 那一站用的是 `vb6_ComPackVB6InstanceBorrowed`）→ 运行期 AV。
  这是「COM 属性赋值右值的装箱腿」，与第 382 格的实参腿同族，另开一刀。