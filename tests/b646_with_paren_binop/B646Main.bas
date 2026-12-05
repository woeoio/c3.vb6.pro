Attribute VB_Name = "B646Main"
' 账 §56.40（崩溃收口）：With 块里「前导点成员 + 括号实参 + 二元后缀」的语句级折叠。
'
'   With c
'       .Add (2 + 3) \ 2
'   End With
'
' VB6 语句级没有「表达式语句」，所以整句只能是「以 (2+3)\2 为唯一实参的 .Add 调用」
' （运行期 2）。C3 在 110y/第三百七十二刀的折叠里把 WithMemberExpr 也纳入了判据，
' 但紧跟的 Debug.Print 识别无条件 static_cast 到 MemberAccessExpr 再读 .object
' —— 两个节点平级、布局不同 ⇒ 越界读，PD 整编在 parseLabelOrAssignmentOrCall 里
' 0xC0000005（探针 run 47525956053，W2/W3/W4 三形均复现）。
'
' 本夹具行走该形状并核对运行期值：Add 的实参 = (2+3)\2 = 2。
Option Explicit

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    Dim c As Collection
    Set c = New Collection
    With c
        .Add (2 + 3) \ 2
    End With
    Say "B646-1=" & c(1)
    Say "B646-COUNT=" & c.Count
    Say "B646Main-DONE"
End Sub
