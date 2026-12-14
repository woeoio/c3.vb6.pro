# 外部 COM `As New` 字段的普通右值惰性构造（第 401 格）

## 起因

第 398 格只补了 `With <对象>.<外部 COM As New 字段>` 的接收者守卫；
`x = h.Dic` / `h.Dic.Count` 这类**普通右值读点**仍发裸取值 `h->Dic`，
首次读到 NULL 时 COM 分发直接 424 / not found。VB6 的 `As New` 在**每个读点**惰性构造。

## 改动

- `classFieldReadExpr()` 的 `lazyAsNew` 分支原来只问 `classFieldNewTarget()`（工程类）；
  新增第二档：问第 398 格的 `classComNewFieldTarget()`，命中则发
  `(h->Dic ? h->Dic : (h->Dic = <comNewObjectExpr>))`；
- 建对象仍走 `comNewObjectExpr()` 的三档（工程类实现 / coclass CLSID / ProgID）；
- `comNewExprFor()` / `comNewObjectExpr()` 加 `const`（`classFieldReadExpr` 是 const 成员）；
- 三元尾注带 ` voidptr`，让外层成员访问继续走 COM dispatch，而不是把 `->Count`
  拼到整个条件式后面（首版实测 `C2223`）；
- 夹具 `tests/b638_with_receiver_asnew/B638.bas` 加 `Debug.Print "B638L=[" & h.Dic.Count & "]"`，
  `run_tests.ps1` 的 b638 针脚表加 `B638L=[1]`。

## 读数

`tests\b638_with_receiver_asnew`（x64 与 x86 各跑一遍）：

```
B638A=[11] B638B=[22] B638C=[44] B638D=[33] B638E=[55] B638F=[0]
B638G=[66] B638H=[0] B638I=[1] B638L=[1] B638J=[99] B638K=[1] B638-DONE
```

`B638F/H=[0]` 仍钉住“没有误放手”，`B638L=[1]` 是新读点：不经过 With 接收者也能拿到
已构造的 `Dictionary` 并读出 `Count=1`。

## 仍未收敛

- `Private` / 外部 COM 的 As New 字段在**左值**写点（`Set h.Dic = ...`）保持裸字段，
  与 VB6 的 `As New` 左值语义相同（构造归读点，写点不自造）；
- 裸 `Enum` 默认可见性仍缺真 VB6 环境（VB6Mini 不能编类模块）。
