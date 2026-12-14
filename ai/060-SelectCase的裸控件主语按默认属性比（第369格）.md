# 060 Select Case 的裸控件主语按默认属性比（第 369 格）

## 一、真机与旧答案

探针 `.temp/probe_selcase`（Caption = "L"）：

```vb
Select Case Label1.Caption : Case "L" ...   ' 命中
Select Case "L"            : Case "L" ...   ' 命中
Select Case Label1         : Case "L" ...   ' 命中 ← 关键格
```

| 主语 | 真 VB6 | 修前 C3 |
|---|---|---|
| `Label1.Caption` | 命中 | 命中 ✓ |
| `"L"` | 命中 | 命中 ✓ |
| `Label1`（裸控件名） | 命中 | **Case Else** |

## 二、根因

发码把主语承载错了：

```c
int32_t _vb6_select_2 = vb6_GetControlText(vb6_hwnd_Label1)  /* default prop: .Caption */;
if ((_vb6_select_2 == vb6_BSTR_FromStr(L"L"))) { ... }
```

`vb6_GetControlText` 交的是 `wchar_t*`，却被塞进 `int32_t`（C 模式只警告），
再拿整数与 BSTR 指针比 —— **恒假**，于是永远落 Case Else。

原因在 `visit(SelectCaseStmt)` 的类型入口：`inferExprType(Label1)` 对裸控件名不答 String，
承载档就默认落到 `int32_t`。而 VB6 对裸控件主语用的是**默认属性**（`.Caption`），是串档。

## 三、修

在 `cgen_select.cpp` 里，`testType` 推出来之后、判定承载档之前，把裸控件的默认属性档折进来：

```cpp
if (node.testExpr && node.testExpr->kind == ASTNodeKind::IdentifierExpr) {
    const auto& sid369 = static_cast<const IdentifierExpr&>(*node.testExpr);
    const std::string sl369 = Symbol::toLower(sid369.name);
    if (!knownLocalVars_.count(sl369)) {
        CtrlDefaultProp fold369 = ctrlDefaultPropOf(sl369);
        if (fold369.folds && !fold369.isWithEvents
            && TypeSystem::isString(fold369.valueType)) {
            testType = Vb6Type::String;
        }
    }
}
```

判据只问既有出口 `ctrlDefaultPropOf`（不另抄默认属性表）。随后的 `isStringSelect` 仍由
**唯一那一处**翻转（`select_carrier_authority` 的 R2 钉的就是它），没有第二个翻档点。

修后发码：

```c
BSTR _vb6_select_2 = vb6_GetControlText(vb6_hwnd_Label1)  /* default prop: .Caption */;
if ((vb6_StrCmpL(_vb6_select_2, vb6_BSTR_FromStr(L"L")) == 0)) { ... }
```

## 四、验收

探针三格 `s1=hit s2=hit s3=hit` 全对（修前 `s3=miss`）。

## 五、门禁与登记

- `ucslider_px`：`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781` **PASS**
- `check_com_latebind_guard.ps1` **PASS**
- 两次静态门红，都是「登记」而不是放宽：
  - `select_carrier_authority` R2：第一版另开了一枚 `isStringSelect = true`，门要求全文件恰 1 处
    且守卫形状固定 ⇒ 改成「只折 `testType`」，翻档点原样不动，门 PASS。
  - `ctrl_prop_type_authority` A7：新增 `cgen_select.cpp` 是第 8 处 `ctrlDefaultPropOf` 消费点
    ⇒ 在门的 `$want7` 表里登记（7→8），并在头注释写明这一处的理由。
- GA `47039627352`（`860912a3`）红 `Tests (compile #1/#2)` —— 上面两条门；
  GA `47041701738`（`a589f75d`）红 `Tests (compile #2)` —— A7 未登记；
  GA `47043015739`（`ca792fa1`，登记后 push 自动触发）**23/23 success**

## 六、仍未结

- `Select Case` 的**对象成员**（`Select Case Me`、`Select Case obj.Prop`）与浮点默认属性的承载档未验。
- `IIf` 值位本身是对象时的借用语义未单独立档。