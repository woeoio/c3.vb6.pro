# 第380格：String 数组元素收到晚绑定读交回的 BSTR

## 撞见

VBMAN（真实 VB6 ActiveX DLL，`archive\vbman`）在修完第 379 格后剩 63 条编译错误，
`C2440` 14 条里有 4 条是同形：

```
cCollection.c(582): error C2440: “函数”: 无法从“wchar_t *”转换为“vb6_VARIANT”
    vb6_BSTR_AssignFromVariant(&VB6_SA_AT(BSTR, KeyArray, (i - 1)),
                               vb6_ComCallBSTR(me->m_Keys, L"Item", ...));
```

对应源码 `archive\vbman\src\Collection\cCollection.cls`：

```vb
Private m_Keys As New Collection
...
ReDim KeyArray(0 To N - 1)
For i = 1 To N
    KeyArray(i - 1) = m_Keys.Item(i)
Next i
```

## 诊断

读口与写侧对同一枚右值的判断不一致：

- **读口**：目标是 String 数组元素，表达式按目标档发成 `vb6_ComCallBSTR(...)`，
  返回 `wchar_t*`；`vb6_ComUnpackBSTR` 已经复制过内容，**所有权在调用方**。
- **写侧**：`emitBstrSlotStore` 的 §11.255「右值可能是 Null」那道闸把右值原样
  当成整只 `vb6_VARIANT` 交给 `vb6_BSTR_AssignFromVariant`，那枚形参要的是
  `vb6_VARIANT` ⇒ `C2440`。

第一次把判据写在 `valueIsVariant` 分支里没生效——那条闸在这之前就 `return` 了；
第二、三次挪到函数入口仍未生效，逐层打点后才看清根因：
`std::string::compare(pos, n, "...")` 的 `n` 必须**恰好等于**字面量长度。
`"vb6_ComCallBSTR("` 是 16 个字符，判据写 15 永远为假（同形误用还留在
`cgen_assign_value_sem.inc` 的 `valueIsBareComResult`，另记）。

## 修法

在 `emitBstrSlotStore` 入口收成一条：目标形如 `VB6_SA_AT(BSTR, …)` /
`VB6_SA_ND_AT2(BSTR, …)`、右值文本是 `vb6_ComCallBSTR(` / `vb6_ComGetStringProp(`
开头、且不是定长串目标时，发

```c
vb6_BSTR_AssignMove(&<target>, <value>);
```

- 只用 `AssignMove`，不用 `Assign`：串是 Unpack 现造的自有块，再拷一遍就是纯漏。
- 只收**数组元素**这一形：变量/字段目标今天的发码已被形状针钉住，不一并挪。
- 定长串目标不在此列（那一档另有 fit 形状）。

## 读数

VBMAN x86 编译错误：**63 → 59**，`C2440` **14 → 10**（cCollection 四条消失）。

新夹具 `tests/b623_bstr_slot_latecom/`（`B623.vbp` + `B623.bas` + `B623Box.cls`）：
类字段 `Private m_Keys As New Collection`，逐项读进 `String()` 再拼回。

- 真 VB6 `/run`（同形最小探针）：`A1=alpha`、`A2=beta`。
- C3 x64 / x86：`C3ProbeB623-A1=alpha|beta`、`C3ProbeB623-DONE`，exit 0。
- 两个架构都入册（`b623_bstr_slot_latecom` / `_x86`）。

## 顺带发现（未修，另立）

1. `Public Function KeyAt(idx) As String: KeyAt = m_Keys.Item(idx)` ——
   晚绑定读进入 **BSTR 返回变量**时走的是 `lateBstrCom99_` 那一支，发成
   `vb6_BSTR_AssignMoveIfOk(&vb6_ret_KeyAt, vb6_ComCall(...), _e0)`；`vb6_ComCall`
   给的是 `void*`（`VARIANT*`），C 里能隐式转成 `BSTR` 所以编得过，运行期
   `Debug.Print` 访问违例（x64 实测 0xC0000005）。夹具因此只保留已修好的
   数组元素形态，A2 留给下一格。
2. `cgen_assign_value_sem.inc` 的 `valueIsBareComResult` 同样用
   `compare(0, 15, "vb6_ComCallBSTR(")`（应为 16），该前缀至今从未命中。

## 账

- 夹具 census：472 个 / 入册 463 / 基线 9 / 两头不靠 0。
- `check_select_carrier_authority.ps1`：PASS（`unwraps=Long2/Str1/Dbl2`）。
- `tests/run_tests.ps1` 语法解析 0 错。
- 静态门 `check_variant_slot_store.ps1` R7：`cgen_util_ctrl.cpp` 的手写 BSTR 槽写入点
  由 3 登记为 4（本条新增的数组元素出口），门里写了理由；改后本机 PASS。
  GA `47121450263` 红的唯一一格就是这条 R7 —— 不是发码回归。
- GA：`47118509615`（带 `[bless-emit]` 的 `03a83bea`）红在 `Emit manifest` 与
  `compile #1` 的 `manifest_coverage`，红因是 b623 两个输入还没登记；按 CI 自己交的清单
  bless（新增 2 行、发码变 0 行）后 `75fa44ce` 复算逐行相同。
- `c60d4765` → GA `47123885217` **23/23 全绿**。