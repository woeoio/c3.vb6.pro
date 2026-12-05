Option Explicit

' §11.241 (第二百五十九刀): Like 的字符组面 —— [abc] / [!abc] / [a-c] / `]` 的两种身份。
' 真机 P385（17 格，二进制默认档）+ P387（14 格，`]` 解析边界）；L 段见 B264Text.bas。
' 口径:
'   ① 组内 NUL 是普通成员（`Chr$(0) Like "[abc]"` = False、`"a" Like "[" & z & "]"` = False，
'      `Chr$(0) Like "[!a-c]"` = True）。
'   ② `]` 紧跟 `[`/`[!` 且后面还有一个 `]` 时是**字面成员**（`"]" Like "[]]"` = True）；
'      其余情况 `]` 收组，`[]a]` / `[]-a]` / `[]` 是**空组，不匹配任何字符**（取反也不匹配）。
Public Sub Main()
    Dim z As String
    z = Chr(0)

    Debug.Print "K1|" & CStr(("b" Like "[abc]"))
    Debug.Print "K2|" & CStr((z Like "[abc]"))
    Debug.Print "K3|" & CStr((z Like "[!abc]"))
    Debug.Print "K4|" & CStr(("b" Like "[a-c]"))
    Debug.Print "K5|" & CStr(("d" Like "[a-c]"))
    Debug.Print "K6|" & CStr(("a" & z Like "[a-c]*"))
    Debug.Print "K7|" & CStr(("]" Like "[]]"))
    Debug.Print "K8|" & CStr(("B" Like "[abc]"))
    Debug.Print "K9|" & CStr(("B" Like "[A-C]"))
    Debug.Print "K10|" & CStr(("b" Like "[!a-c]"))
    Debug.Print "K11|" & CStr(("ab" Like "[ab][ab]"))
    Debug.Print "K12|" & CStr(("a" Like "[" & z & "]"))
    Debug.Print "K13|" & CStr(("x" Like "[!a-c]"))
    Debug.Print "K14|" & CStr((z Like "[!" & z & "]"))
    Debug.Print "K15|" & CStr(("abc" Like "[a-c][a-c][a-c]"))
    Debug.Print "K16|" & CStr(("1" Like "[0-9]"))
    Debug.Print "K17|" & CStr((z Like "[!a-c]"))

    Debug.Print "M1|" & CStr(("]" Like "[]a]"))
    Debug.Print "M2|" & CStr(("a" Like "[]a]"))
    Debug.Print "M3|" & CStr(("]" Like "[]-a]"))
    Debug.Print "M4|" & CStr(("-" Like "[]-a]"))
    Debug.Print "M5|" & CStr(("a" Like "[]-a]"))
    Debug.Print "M6|" & CStr(("-" Like "[-a]"))
    Debug.Print "M7|" & CStr(("a" Like "[-a]"))
    Debug.Print "M8|" & CStr(("]" Like "[!]a]"))
    Debug.Print "M9|" & CStr(("a" Like "[!]a]"))
    Debug.Print "M10|" & CStr(("]" Like "[a]]"))
    Debug.Print "M11|" & CStr(("a" Like "[a]]"))
    Debug.Print "M12|" & CStr(("]" Like "[]"))
    Debug.Print "M13|" & CStr(("a" Like "[]"))
    Debug.Print "M14|" & CStr(("]" Like "[[]"))

    RunText
End Sub