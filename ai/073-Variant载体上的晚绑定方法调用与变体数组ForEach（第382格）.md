# 第382格：Variant 载体上的晚绑定方法调用、变体数组的 For Each、对象位的 Variant 实参

## 撞见

VBMAN ActiveX DLL 修完第 381 格后剩 39 条错误，最大一簇是 `C2172` 15 条
「实参不是指针」：`vb6_ComCall` / `vb6_ComPackObject` / `vb6_ForEach_Init` 的首槽拿到的是
**整只 `vb6_VARIANT`**。三处源码形状：

```vb
Dic(k).Remove v                       ' Collection/Dictionary 默认成员交回 Variant，再调方法
For Each k In Dic(section).Keys       ' 晚绑定读交回一枚变体数组
Columns.Add , , , HeadTitleWidth(ii)  ' 对象位收到工程类 Property Get 的 Variant
json.Root("Result")("VerifyCode")     ' 拆开的 callee 本身是 Variant 值
```

## 诊断

三簇错落在三站，而「Variant 接收者要取对象指针」这件事本来只有一位主人：
`variantReceiverToObject`（`cgen_util_com.cpp`）。它只认**槽**（裸名 / `me->x` / `(*x)`），
已经算好的**值**文本原样穿过，于是值那一档整族漏网。

探针（`C3_DBG382`）打出 `Dic(k).Remove v` 的实际发码：

```
vb6_ComCall(vb6_VariantFromComResult(vb6_ComGetProp(...)), L"Remove", ...)
  → 再套一层 L"Item" 索引
```

两层错：C2172（整只 VARIANT 当指针）+ 语义错（`Remove` 被当成**属性读**）。
根因在 `cgen_expr_member_class_fallback.inc` 的两处 variant-carrier 分支：它们一律按
「读属性」发码，没有区分「本节点是外层调用的 callee」。

## 修法

四处，全部把口径收回到既有主人，不另立名单：

1. `cgen_util_com.cpp` `variantReceiverToObject`：接收者文本以
   `vb6_VariantFromComResult(` / `vb6_VariantFromStackVARIANT(` 开头（= 已算好的值）时，
   返回 `vb6_VariantToObjectVal(...)`。
2. 同文件 `packArgValue`：`packFn == "vb6_ComPackObject"` 且实参是变体槽
   （`isVarValue || isVariantSlot(expr)`）时，发
   `vb6_ComPackObject(vb6_VariantToObjectVal(<expr>))`。
3. `cgen_expr_member_class_fallback.inc`：`asCallCallee_` 为真时**不发属性读**，
   立晚绑定标记（`comObjExpr_/comMemberName_/isComMarker_`），实参交给外层 com_bind
   那一发 `vb6_ComCall` —— `Dic(k).Remove v` 从此是方法调用。
4. `cgen_expr_call_com_bind.inc`：`innerIsChainedObj` 拆开 callee 后过一遍
   `variantReceiverToObject`（`json.Root(...)(...)` 族）。
5. `cgen_control.cpp` `For Each`：集合表达式是现造的 VARIANT 值时，落一枚**循环作用域**
   临时量 `vb6_VARIANT _fe_coll_N = <collExpr>;`，改发
   `vb6_ForEach_InitVariant(&_fe_coll_N)`，`vb6_ForEach_Release` 之后再
   `vb6_VariantClear(&_fe_coll_N)`。
   - 不能直接撤掉 `VariantToObjectVal`：`Dictionary.Keys` 交回的正是 SafeArray，
     VB6 就是逐个元素遍历，取对象指针会把这一档丢掉。
   - 不能用语句级回收：语句末清掉临时量，就把枚举器还握着的数组本体带走了。

## 读数

- VBMAN x86 编译错误：**39 → 24**，`C2172` **15 → 0**。
  残：`C2440` 10、`C2106` 6、`C2065` 5、`C2198` 2、`C2102` 1（下一刀的靶子）。
- 新夹具 `tests/b625_variant_carrier_call/`：`B625Bag.Item` 是**返回 Variant 的默认成员**，
  元素 `B625Inner` 带 `Remove` 方法与返回变体数组的 `Keys`。
  - 真 VB6（VB6Mini `/make` 出的 32 位 exe 直接运行）：
    `A1=alpha|7`、`A2=[alpha|7][k2]`、`A3=alpha|7`、`A4=True`、`DONE`。
  - C3 x64 与 x86：逐字相同，exit 0。
- 两个架构都入册（`b625_variant_carrier_call` / `_x86`）。
- CI 那台对 1157 行既有输入复算：**发码变了 0 行**，清单只新增本夹具那 2 行 ——
  这四处判据只在“接收者是值”的形状上生效，既有发码逐字节未动。

## 账

- 夹具 census：474 个 / 入册 465 / 基线 9 / 两头不靠 0。
- `check_variant_slot_store.ps1`、`check_select_carrier_authority.ps1` 均 PASS；
  `tests/run_tests.ps1` 语法解析 0 错。
- GA `47144234305`（`49e499c0`）只红在 `Emit manifest` / `manifest_coverage`（新夹具 2 个
  输入未登记）；按 CI 自己的清单 bless（新增 2 行、改写 0 行）后，
  GA `47146848598`（`0e4eaf8e`）**23/23 全绿**。

## 顺带记下（未开刀）

- 夹具踩到一处 VB6 硬约束：工程名与标准模块同名（`Name="B625"` + `Module=B625`）会被
  真 VB6 判「名称已存在的模块、过程或对象冲突」，`/make` 直接失败。夹具工程名改用
  `B625Proj`。C3 不报这个冲突 —— 记在这里，暂不修。
- 同族待办：`AssignMoveIfOk(&ret, vb6_ComCall(...))` 的 BSTR 返回、`cgen_assign_value_sem.inc`
  里 `valueIsBareComResult` 的 15-vs-16 比较、`Collection.Add` 的数组打包、
  晚绑定数组返回的编组。