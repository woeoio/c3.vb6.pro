Option Explicit
Option Compare Text

' §11.243 的文本档（真机 P397 W1..W14）：`Option Compare Text` 下组内 `?`/`*`/`#` 仍字面
' （W1 T / W2 F / W3 NUL 也 F）、区间端点照样按折叠后比较（W8/W9）、反向 `[a-?]` 仍 Err 93（W10）、
' `!` 非首位与 `^` 仍字面（W11/W12）。
' ⚠ `Like` 的比较档跟**语句所在模块**走，所以这里自带 LKT —— 借主模块的 LK 会按二进制档比。
Public Sub RunText()
    Debug.Print "W1|" & LKT("?", "[?]")
    Debug.Print "W2|" & LKT("X", "[?]")
    Debug.Print "W3|" & LKT(Chr$(0), "[?]")
    Debug.Print "W4|" & LKT("*", "[*]")
    Debug.Print "W5|" & LKT("X", "[*]")
    Debug.Print "W6|" & LKT("#", "[#]")
    Debug.Print "W7|" & LKT("5", "[#]")
    Debug.Print "W8|" & LKT("@", "[?-a]")
    Debug.Print "W9|" & LKT("Z", "[#-?]")
    Debug.Print "W10|" & LKT("A", "[a-?]")
    Debug.Print "W11|" & LKT("!", "[A!]")
    Debug.Print "W12|" & LKT("^", "[^]")
    Debug.Print "W13|" & LKT("X", "[!?]")
    Debug.Print "W14|" & LKT("?", "[!?]")
End Sub

' T / F / E<number>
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