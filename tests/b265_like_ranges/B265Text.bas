Option Explicit
Option Compare Text

' §11.242 的文本档（真机 P392 W1..W8）：退化区间与空组在 Option Compare Text 下同口径 ——
' 空组仍零宽（W1 = True）、区间端点按折叠后比较（W2/W6）、反向区间照样 Err 93（W3/W4）、
' 取反的空组谁也不匹配（W5）。
' ⚠ `Like` 的比较档跟**语句所在模块**走：这里必须自带 LKT，不能借主模块的 LK
' （借来就在二进制档里求值 —— 本夹具第一版实测 T2/T8 就是这么错的）。
Public Sub RunText()
    Debug.Print "T1|" & LKT("", "[]")
    Debug.Print "T2|" & LKT("B", "[a-c]")
    Debug.Print "T3|" & LKT("b", "[c-a]")
    Debug.Print "T4|" & LKT("B", "[c-a]")
    Debug.Print "T5|" & LKT("", "[!]")
    Debug.Print "T6|" & LKT("B", "[A-]")
    Debug.Print "T7|" & LKT("z", "[A-c]")
    Debug.Print "T8|" & LKT("Z", "[A-c]")
End Sub

' T / F / E<number>（本模块内求值 ⇒ 走 Option Compare Text）
Private Function LKT(ByVal s As String, ByVal p As String) As String
    On Error Resume Next
    Dim r As Boolean
    Err.Clear
    r = (s Like p)
    If Err.Number <> 0 Then
        LKT = "E" & CStr(Err.Number)
    ElseIf r Then
        LKT = "T"
    Else
        LKT = "F"
    End If
    On Error GoTo 0
End Function