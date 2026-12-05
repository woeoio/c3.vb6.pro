Option Explicit
Option Compare Text

' §11.237 (第二百五十五刀): 搜索面的文本档 —— compare=1 与模块级 Option Compare Text
' 在含内嵌 NUL 的串上怎么走。真机 P376（14 格）的口径：
'   NUL 不剔（`InStr("a" & Chr$(0), Chr$(0))` = 2, 位置照实报），
'   大小写折叠照常（K1/K4/K7/K8/K10/K14），binary 档（compare=0）仍区分大小写（K5 = 0）。
' 与比较面 §11.234 的差别就在这：比较剔 NUL，搜索不剔。
Public Sub Main()
    Dim z As String
    z = Chr(0)

    ' 模块级 Option Compare Text 的默认档
    Debug.Print "K1|" & CStr(InStr("ABC", "b"))
    Debug.Print "K2|" & CStr(InStr("a" & z, "a"))
    Debug.Print "K3|" & CStr(InStr("a" & z, z))

    ' 显式 compare 形参
    Debug.Print "K4|" & CStr(InStr(1, "A" & z, "a", 1))
    Debug.Print "K5|" & CStr(InStr(1, "a" & z, "A", 0))
    Debug.Print "K6|" & CStr(InStr(1, "a" & z, z, 1))
    Debug.Print "K7|" & CStr(InStr(1, "a" & z & "B", "b", 1))
    Debug.Print "K8|" & CStr(InStr(1, "ABC", "b", 1))
    Debug.Print "K9|" & CStr(InStr(1, "", z, 1))
    Debug.Print "K10|" & CStr(InStrRev("a" & z & "B", "b", -1, 1))
    Debug.Print "K11|" & CStr(InStrRev("a" & z & "B", z, -1, 1))
    Debug.Print "K12|" & CStr(InStr(1, "a" & z & z & "b", "b", 1))
    Debug.Print "K13|" & CStr(InStr(z, "A"))
    Debug.Print "K14|" & CStr(InStr(1, "a" & z, "A", 1))
End Sub