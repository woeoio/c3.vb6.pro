# 059 IIf 的条件是 `Expression As Boolean`（第 368 格）

## 一、真机表（VB6Mini，`.temp/probe_iifobj`）

上一格留下的最后一条待办是「`IIf` 的条件实参是对象时的口径未验」。这一格把它连同相邻几档一起量了：

| 写法 | 真 VB6 | 修前 C3 |
|---|---|---|
| `IIf(Label1, 1, 2)` | 错误 **13** | 1，err 0 |
| `IIf(Label1.Font, 1, 2)` | 错误 **13** | **进程直接崩**（只剩 `start` 一行） |
| `IIf(Label1.Caption, 1, 2)`（Caption="L"） | 错误 **13** | 1，err 0 |
| `IIf(Nothing, 1, 2)` | 错误 **91** | 2，err 0 |
| `IIf("123", 1, 2)` | **1**（真） | 1 ✓ |
| `IIf("True", 1, 2)` | **1** | 1 ✓ |
| `IIf(Null, 1, 2)` | **2**（假） | 2 ✓ |
| `IIf(5, 1, 2)` | 1 | 1 ✓ |
| `Dim s As String: s = "L": IIf(s, 1, 2)` | 13 | 13（本格新档） |

结论：VB6 的 `IIf` 条件形参声明是 **`Expression As Boolean`**，按**静态类型**转换：
对象 → 13（空引用 91），字符串按整串数值/`True`/`False` 解析、解析不了 → 13，Variant 里的 Null → 假。

这与 `If v Then` 的真假站**不是同一档**：§11.276 有真机证据说对象进 `If` 是「True + 91/450」。
所以不能把 `vb6_VariantToBool` 改严，只能给 IIf 单开出口。

## 二、修法

### 1. IIf 独用的三枚出口（`vb6rtl_com.c`）

```c
int16_t vb6_IIfCondObj(void* p);                 /* 空 → 91，非空 → 13 */
int16_t vb6_IIfCondStr(const wchar_t* s);        /* True/False 文本，否则整串数值，解析不了 → 13 */
int16_t vb6_IIfCondVar(void* variant_ptr);       /* 运行时值分档：对象 13/91、BSTR 整串解析、Null 假 */
```

`vb6_IIfCondVar` 吃的是 `vb6_ComGetProp` 交回的堆上 VARIANT，按值分档后 `vb6_VariantClear` 收回 ——
与 `vb6_ComResultToBool` 同一套读法。

### 2. cgen（`cgen_expr_call_builtin_pre.inc`）

- COM 标记的条件位：不再猜标量类型取 `ComGetIntProp`，改发
  `vb6_IIfCondVar(vb6_ComGetProp(obj, L"成员"))`。这一条同时收掉了 `Label1.Font` 的**崩溃**
  （旧形状把字体对象当 int32 读）。
- 静态类型 String → `vb6_IIfCondStr(...)`（`s` / 字符串函数结果）。
- 静态类型 Object → `vb6_IIfCondObj(...)`（裸控件默认属性读也是非空 ⇒ 13，与真机同答）。
- `Nothing` 字面量 → `vb6_IIfCondObj((void*)NULL)` ⇒ 91。
- 窗体控件文本属性（`vb6_GetControlText` / `vb6_GetSelText` / `vb6_MaskEd_GetText` /
  `vb6_MaskEd_GetClipText`）→ `vb6_IIfCondStr(...)`。

`Null` 档维持 §11.256 的既有口径（当假），本格真机复核一致。

## 三、验收

同一组探针在修后 C3 上逐条复跑，九条全部与真机同答：

```
obj=13  font=13  cap=13  nothing=91  num=1  "123"=1  "True"=1  Null=2  svar=13
```

## 四、门禁与登记

- `ucslider_px`：`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781` **PASS**
- `check_com_latebind_guard.ps1` **PASS**
- GA `47035902334`（`cddcbb48`）只红 `Tests (compile #2)`，两条静态门：
  - `variant_i8_coverage`：新 vt 表 `vb6_IIfCondVar` 的 I8 / Decimal / I1 / UI2 四档没登记。
    逐档写了豁免理由（落 default = `vb6_VariantToBool`，条件只要真值，不保子类型）。
  - `condition_truth_authority`：「取堆块」从 2 处变 3 处 —— 第三枚出口是 IIf 条件位，同步登记。
- GA `47037651343`（`2146cda4`，门禁登记后 push 自动触发）**23/23 success**

## 五、仍未结

- 对象条件的 `Expression As Boolean` 口径已齐；`Select Case` 的同类分档未验。
- `IIf` 的**值位**（真/假支）若本身是对象，仍是 `ComGetObjectProp` 的借用语义，未单独立档。