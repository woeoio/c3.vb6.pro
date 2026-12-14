# 064 窗体自有的 Sub/Function：`Form1.X` 与 `With Me: .X`（第 373 格）

修 `ai/063` 第五节记下的那两条。

## 一、病

`.temp/probe_subarg2`（窗体模块，`Public Sub P1(ByVal v As Long)` 写 `n1`）：

```vb
n1 = 0: Me.P1 (2 + 3) \ 2      ' 真机 2，修前 C3 也是 2（Me 那支早就对）
n1 = 0: Form1.P1 (2 + 3) \ 2   ' 真机 2，修前 C3 → 438（C3_HOST_438 site=GetProp name="P1"）
n1 = 0: With Me: .P1 (2 + 3) \ 2: End With
                               ' 真机 2，修前 C3 → 438（C3_HOST_438 site=Call name="P1"）
```

发码（修前）：

```c
vb6_ComGetObjectProp(vb6_hwnd_Form1, L"P1") ...     /* Form1.P1  */
vb6_ComCall(_vb6_with_3, L"P1", (void*[]){...}, 1); /* With Me: .P1 */
```

宿主属性/方法表里只有控件与内建成员，**没有用户自己写的窗体过程** ⇒ 438。

## 二、`Me.P1` 为什么一直是对的

`cgen_expr_member_form_builtin.inc` 里 `Me.` 那一支有一条「本窗体过程」判据：
`Me` 是 `MeExpr`，就按模块作用域符号表查同名 Sub/Function，命中就发
`cProcName(...)`（与裸名调用同一枚名字出口）。另外两条路的**主语形态**不同，
进不了这一支：`Form1` 是 `IdentifierExpr`，`With Me` 的 `.P1` 是 `WithMemberExpr`。

## 三、修（三处）

1. **`cgen_expr_member_form_builtin.inc`**：把那一支的判据从「必须是 `MeExpr`」
   放宽成「`MeExpr` 或**本窗体自己的名字**」（`moduleName_` / `knownFormName_`；
   类模块不放宽 —— 类里类名不是默认实例）。底下整段（控件槽 / 自有过程 / 窗口属性 /
   COM 兜底）原样共用，`Form1.X` 与 `Me.X` 从此同一套。

2. **`cgen_state.inc`**：`WithObjInfo` 加一 bool `selfFormSubject`。

3. **`cgen_with.cpp`**：窗体模块的 `With Me`（`MeExpr` 且 `isFormModule_`）置这一位。
   **只立标记，kind/tempType 不动** —— `.Caption` / `.ScaleWidth` 这些还必须走原来的
   窗口属性与 COM 兜底。

   **`cgen_expr_call_callee_withm.inc`**：callee 解完之后（此时标记已被置成
   `comObjExpr_=_vb6_with_N / memberName=Proc`），若这一帧 `selfFormSubject` 且成员
   是本模块的 Sub/Function，就换回 `cProcName(...)` 并把 COM 标记清掉 ——
   实参由下游按形参表打包，与 `Me.P1` 同一条路。

## 四、验收

```
真机: b1=2 b2=2 b3=2
C3  : b1=2 b2=2 b3=2      （exit=0）
```

发码三条现在都是：

```c
if (_eg0 == vb6_ErrSerial()) { _ag1 = vb6_ChkInt(vb6_IntDiv(ChkInt(2+3), 2)); }
vb6_P1(_ag1);
```

工程类那一形（`.temp/probe_subarg3`：`With c: .SetV (2 + 3) \ 2`）不受影响，
仍 `c1=2`、`exit=0`。

## 五、门禁

- `ucslider_px` **PASS**（`A1.bg=0.899 A2.knobPngBlue=1135 B.slider4PureBlack=0 D.dragGreen=1781->1781`）
- `check_com_latebind_guard.ps1` **PASS**
- `check_select_carrier_authority.ps1` **PASS**
- `check_class_refcount_authority.ps1` **OK**
- GA `47057957561`（`72f31092`，push 自动触发）**23/23 success** —— 判据放宽动的是
  `Form1.X` 这种写法的全语料读法，形状门这次是判据。

## 六、还剩

- 账本 §56.50 第七节第一处：`Rnd -1` 被绑成中缀减法（不挡编译，语义错）。
- `ai/062` 第五节两处：`s = <字体代理>` 的默认成员、`Select Case <对象主语>` 不换算。