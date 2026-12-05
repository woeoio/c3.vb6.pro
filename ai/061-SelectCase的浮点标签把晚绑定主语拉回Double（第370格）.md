# 061 Select Case 的浮点标签把晚绑定主语拉回 Double（第 370 格）

## 一、病

探针 `.temp/probe_selfloat`（`Label1.Font.Size` = 8.25）：

```vb
Select Case Label1.Font.Size
Case 8.25: r = "hit"
Case Else: r = "miss"
End Select
```

| | 读数 |
|---|---|
| 真 VB6 | `fs=8.25 r=hit` |
| 修前 C3 | `fs=8.25 r=miss` |

发码把值先截断再比：

```c
int32_t _vb6_select_0 = vb6_ComGetIntProp(_rrv1, L"Size");
if ((_vb6_select_0 == 8.25)) { ... }      /* 8 == 8.25 —— 永不命中 */
```

## 二、根因

`inferExprType(Label1.Font.Size)` 对晚绑定成员不答 Double，承载档就落 `int32_t`，
`resolveComValue("Long")` 于是发 `vb6_ComGetIntProp` —— **读的时候就截断了**，
后面怎么比都救不回来。而 VB6 的 `Select Case` 是主语与标签按数值提升比较，8.25 就是 8.25。

## 三、修

`cgen_select.cpp`：扫一遍标签，只要有浮点档，且主语静态类型看不出来（`Variant` / `Object`），
承载档改 `isFloatSelect`。这样那条既有的分支机构会做两件事：`resolveComValue("Double")`
（读口变 `ComGetDoubleProp`）与 float 承载 + 标签 cast。

```cpp
bool floatLabelPresent370 = false;
/* 遍历 cc->values 的 value / toValue，命 TypeSystem::isFloat 即置真 */
if (!isStringSelect && !isFloatSelect && !isDateSelect && floatLabelPresent370
    && (testType == Vb6Type::Variant || testType == Vb6Type::Object)) {
    isFloatSelect = true;
}
```

整数主语不受影响：`1` 进 Double 与浮点标签 `1.0` 仍然命中，读数不变。

## 四、验收

```
真机: fs=8.25 r=hit
C3  : fs=8.25 r=hit
```

发码：

```c
float _vb6_select_0 = vb6_ComGetDoubleProp(_rrv1, L"Size");
if (((float)_vb6_select_0 == (float)(8.25))) { ... }
```

## 五、门禁

- `select_carrier_authority` **PASS**（`flip=1`，承载翻档仍只有那一处形状）
- `ctrl_prop_type_authority` **PASS**
- `ucslider_px`：`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781` **PASS**
- `check_com_latebind_guard.ps1` **PASS**
- GA `47045613567`（`baaac373`，push 自动触发）**23/23 success**

## 六、仍未结

- `Select Case` 主语是**对象成员**（`Select Case Me` / `Select Case obj.Prop`）的默认属性档未验。
- `IIf` 值位本身是对象时的借用语义未单独立档。