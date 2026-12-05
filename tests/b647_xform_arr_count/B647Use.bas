Attribute VB_Name = "B647Use"
' 账 §56.57（C2198 族）：跨窗体控件数组的**整体成员** Count。
'
'   XCountForm.btn.Count
'
' VB6 里 `arr.Count` 问的是数组本身，不是某一枚控件。同一模块内这条路
' （cgen_expr_member_form_builtin 的 knownControlArrays_ 分支）早就接住；
' 跨窗体时内层 `XCountForm.btn` 落 form_builtin 的外部控件臂，无条件拼
' `vb6_form_ctrl_XCountForm_btn()` —— 而数组访问器原型是 (int32_t idx)
' ⇒ C2198 "too few arguments for call"（PhotoDemon 实测 30 条）。
' 本例同时核对运行期值：Load 之后数组里有 3 枚。
Option Explicit

Public Sub Main()
    Dim n As Long
    Load XCountForm
    n = XCountForm.btn.Count
    Debug.Print "B647-COUNT=" & n
    Unload XCountForm
    Debug.Print "B647-DONE"
End Sub
