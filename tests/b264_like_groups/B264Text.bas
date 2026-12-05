Option Explicit
Option Compare Text

' §11.241 的 L 段：字符组在 `Option Compare Text` 模块下的大小写折叠。
' 真机 P386（14 格）：`"B" Like "[abc]"` = True（组内成员也折叠）、
' `"B" Like "[a-c]"` = True、`Chr$(0) Like "[!A-C]"` = True；
' `[]-a]` 这一族与二进制档一致 —— 仍是空组（L11/L12/L14 = False）。
Public Sub RunText()
    Dim z As String
    z = Chr(0)

    Debug.Print "L1|" & CStr(("B" Like "[abc]"))
    Debug.Print "L2|" & CStr(("B" Like "[A-C]"))
    Debug.Print "L3|" & CStr(("b" Like "[!A-C]"))
    Debug.Print "L4|" & CStr((z Like "[abc]"))
    Debug.Print "L5|" & CStr(("]" Like "[]]"))
    Debug.Print "L6|" & CStr(("]" Like "[!]]"))
    Debug.Print "L7|" & CStr(("B" Like "[a-c]"))
    Debug.Print "L8|" & CStr(("b" Like "[A-C]"))
    Debug.Print "L9|" & CStr((z Like "[!A-C]"))
    Debug.Print "L10|" & CStr(("abc" Like "[A-C][A-C][A-C]"))
    Debug.Print "L11|" & CStr(("]" Like "[]-a]"))
    Debug.Print "L12|" & CStr(("b" Like "[]-a]"))
    Debug.Print "L13|" & CStr(("-" Like "[-a]"))
    Debug.Print "L14|" & CStr(("a" Like "[]-a]"))
End Sub