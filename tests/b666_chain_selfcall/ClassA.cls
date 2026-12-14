Attribute VB_Name = "ClassA"
Option Explicit
' §56.64 (C2197 桶): 同类 Friend 方法经**链式接收者**调用 (`Holder.GetA.LockIn`) 时,
' P6.6 的自动 `me` 不能再生效 —— 否则实参变成 me + 接收者两枚 ⇒ C2197 参数太多
' (pdSelection.c:787 `vb6_pdSelection_LockIn`)。

Friend Sub LockIn()
End Sub

Public Sub Run()
    Holder.GetA.LockIn
End Sub
