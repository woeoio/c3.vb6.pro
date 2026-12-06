# b646_list_additem_variant —— 裸控件 ListBox.AddItem 的 Variant 实参

第 406 格的夹具，对应 `ai/101-裸控件ListBox.AddItem的Variant实参折BSTR（第406格）.md`。

- `CJ.cls`：`Public Function Item(...) As Variant`，`Attribute Item.VB_UserMemId = 0`
  —— 复刻「默认成员返回 Variant 值」的形状（json3 的 `x("planCode")`）。
- `B646.frm`：`Form_Load` 里四条 `AddItem`（Variant 无索引 / 带索引 / 数值 / 字符串拼接）。

## 复现与判据

修前（`cgen_expr_call_callee_withm.inc` 的裸控件分支原样拼 `itemArg`）：

```
Form1.c(141): error C2172: “vb6_AddItemAt”: 实参不是指针: 参数 2
Form1.c(144): error C2172: ...（带索引那处）
```

修后：x64 / x86 均 rc=0。登记在 `tests/run_tests.ps1` 的 `Test-Compile`（真编译，不跑 GUI）。