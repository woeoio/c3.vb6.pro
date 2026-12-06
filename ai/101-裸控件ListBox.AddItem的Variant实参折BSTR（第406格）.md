# 第 406 格：裸控件 ListBox.AddItem 的 Variant 实参折 BSTR

## 1. 现象

CI 全量矩阵（`ci_vbman.yml`）里两个 demo 编译失败：

```
demos\Json\vbman-json-demo3\Form1.c(204): error C2172: “vb6_AddItemAt”: 实参不是指针: 参数 2
demos\Json\vbman-json-demo5\json1.vbp    同样一条
```

源码（`vbman-json-demo3\Form1.frm:55`）：

```vb
Dim x As Variant
...
List1.AddItem x("planCode")
List1.AddItem .Item("planCode")      ' With 块里那一处本来就没事
```

`x("planCode")` 是**默认成员读**，返回 `Variant` 值。

## 2. 根因

RTL 形参是 `void* bstrItem`（`src/rtl/core/vb6forms/vb6forms_prop_ctrl.h:27`）。两条
`AddItem` 发码路径口径不一致：

| 路径 | 位置 | 实参处理 |
|---|---|---|
| With 块内 `List1.AddItem` | `cgen_expr_call_callee_withm.inc:191` | 已走 `wrapToBSTR(item152, …)` |
| **裸控件** `List1.AddItem` | 同文件 AddItem 分支 | **原样拼 `itemArg`** ← 缺陷 |

`Variant` 值在 C 里是 `vb6_VARIANT` 结构体（不是指针），直接当 `void*` 传 ⇒ C2172。

## 3. 修复

裸控件分支与 With 分支同口径，并且只在**确实有实参**时折（无实参保持空项 `"0"`）：

```cpp
std::string itemBs = itemArg;
if (!node.positional.empty()) itemBs = wrapToBSTR(itemArg, *node.positional[0]);
c_.emitLine("vb6_AddItemAt((void*)vb6_hwnd_" + ctrlName + ", "
          + itemBs + ", " + idxArg + ");  /* ListBox.AddItem */");
```

即：Variant 实参先按 VB6 的隐式转换折成 `BSTR` 再进 RTL；String 直通、数值走 `Str` 折算，
与 With 路径逐字一致。

## 4. 夹具

`tests/b646_list_additem_variant`：

- `B646.vbp`（Exe，`Form=B646.frm` + `Class=CJ.cls`）
- `CJ.cls`：默认成员 `Public Function Item(ByVal k As String) As Variant`
  （`Attribute Item.VB_UserMemId = 0`）—— 复刻「默认成员返回 Variant 值」这一形状
- `B646.frm`：`Form_Load` 里四条 `AddItem`
  1. `List1.AddItem x("k")` —— Variant 值、无索引（本缺陷）
  2. `List1.AddItem x("k"), 0` —— 带插入位置
  3. `List1.AddItem 42` —— 数值仍走 `Str` 折算
  4. `List1.AddItem "n=" & x("k")` —— 字符串直通

登记：`tests/run_tests.ps1` 的 `Test-Compile 'b646_list_additem_variant'`
（真编译、不跑 GUI 产物）。

**修前 / 修后**（本机 x86，同一份源码）：

```
修前: Form1.c(141): error C2172: “vb6_AddItemAt”: 实参不是指针: 参数 2
      Form1.c(144): error C2172: ...（带索引那处）
修后: rc=0（x64 / x86 双发）
```

## 5. 验证

- 夹具：`B646.vbp` x64 / x86 均 rc=0；
- 两个失败 demo：`vbman_demo_json.vbp`、`json1.vbp` 修复后 x86 rc=0，exe 产物存在；
- 全量矩阵与其余回归交 CI（`ci_vbman.yml` 的 vbman 编译 + demo 矩阵两步）。

## 6. 未闭合

基线里剩下的工程按格继续收：`vb6_FileAttr` 参数过多、`'Test' 不是函数`、
`LNK2019 _main`、`Access`/`ListView1`/`TokenCache` 未声明等。
