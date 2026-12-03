Option Explicit

' §11.243 (第二百六十一刀): 字符组内部 `?` / `*` / `#` 的身份, 以及组内多个 `-` 的解析口径。
' 真机读数: .temp/k243p 的 P395 (37 格) / P396 (31 格) / P397 (文本档 14 格)。
' 本刀**没有代码改动** —— 现有 likeMatchSpan 的"先认 x-y 区间、再认单成员"左到右扫描
' 与真机逐格一致; 夹具与门禁 S45 是把这一族钉住, 防以后有人把组内的 `?` 改成通配符。
'
'   ① 组内的 `?` / `*` / `#` 都是**字面成员**: `("x" Like "[?]")` = False、
'      `(Chr$(0) Like "[?]")` = False（若当通配符这一格就是 True —— 决定性读数）、
'      `("ab" Like "[*]")` = False、`("5" Like "[#]")` = False。
'   ② `!` 只在紧跟 `[` 时是取反; 其余位置是字面成员（`("!" Like "[a!]")` = True）,
'      `^` 也是字面成员（`("^" Like "[^]")` = True, `("a" Like "[^a]")` = True）。
'   ③ 区间端点可以是通配符字符, 按字符码比: `[#-?]` = 0x23..0x3F、`[?-a]` = 0x3F..0x61、
'      `[*-a]` = 0x2A..0x61、`[--a]` = 0x2D..0x61；反向的 `[a-?]` / `[a-*]` / `[a--b]` 仍 Err 93。
'   ④ 多个 `-` 左到右读: `[a-c-e]` = {a..c, -, e}、`[---]` = {'-'}、`[--]` = {'-'}。
Public Sub Main()
    ' --- 组内的 ? / * / #
    Debug.Print "A1|" & LK("?", "[?]")
    Debug.Print "A2|" & LK("x", "[?]")
    Debug.Print "A3|" & LK(Chr$(0), "[?]")
    Debug.Print "A4|" & LK("a", "[a?]")
    Debug.Print "A5|" & LK("?", "[a?]")
    Debug.Print "A6|" & LK("x", "[a?b]")
    Debug.Print "A7|" & LK("?", "[a?b]")

    Debug.Print "B1|" & LK("*", "[*]")
    Debug.Print "B2|" & LK("x", "[*]")
    Debug.Print "B3|" & LK(Chr$(0), "[*]")
    Debug.Print "B4|" & LK("ab", "[*]")
    Debug.Print "B5|" & LK("a*", "[a][*]")

    Debug.Print "C1|" & LK("#", "[#]")
    Debug.Print "C2|" & LK("a", "[#]")
    Debug.Print "C3|" & LK("5", "[#]")
    Debug.Print "C4|" & LK(Chr$(0), "[#]")
    Debug.Print "C5|" & LK("?", "[?#]")
    Debug.Print "C6|" & LK("#", "[?#]")

    ' --- 端点是通配符字符的区间
    Debug.Print "D1|" & LK("1", "[#-?]")
    Debug.Print "D2|" & LK("@", "[#-?]")
    Debug.Print "D3|" & LK("A", "[#-?]")
    Debug.Print "D4|" & LK("@", "[?-a]")
    Debug.Print "D5|" & LK("b", "[?-a]")
    Debug.Print "D6|" & LK("a", "[a-?]")

    ' --- ! 非首位 / ^ / 取反里的 ? 
    Debug.Print "E1|" & LK("!", "[a!]")
    Debug.Print "E2|" & LK("b", "[a!]")
    Debug.Print "E3|" & LK("a", "[!a!]")
    Debug.Print "E4|" & LK("!", "[!a!]")
    Debug.Print "E5|" & LK("^", "[^]")
    Debug.Print "E6|" & LK("a", "[^]")
    Debug.Print "E7|" & LK("a", "[^a]")

    Debug.Print "F1|" & LK(Chr$(0), "[!?]")
    Debug.Print "F2|" & LK("x", "[!?]")
    Debug.Print "F3|" & LK("?", "[!?]")
    Debug.Print "F4|" & LK("ab", "[?][?]")
    Debug.Print "F5|" & LK(Chr$(0), "[!a?]")
    Debug.Print "F6|" & LK("a?", "[a][?]")

    ' --- 组内多个 `-` 左到右读
    Debug.Print "G1|" & LK("a", "[a-c-e]")
    Debug.Print "G2|" & LK("b", "[a-c-e]")
    Debug.Print "G3|" & LK("-", "[a-c-e]")
    Debug.Print "G4|" & LK("e", "[a-c-e]")
    Debug.Print "G5|" & LK("d", "[a-c-e]")

    Debug.Print "H1|" & LK("-", "[a-c-]")
    Debug.Print "H2|" & LK("b", "[a-c-]")
    Debug.Print "H3|" & LK("d", "[a-c-]")
    Debug.Print "H4|" & LK("-", "[-a-c]")
    Debug.Print "H5|" & LK("b", "[-a-c]")
    Debug.Print "H6|" & LK("d", "[-a-c]")

    Debug.Print "I1|" & LK("-", "[--]")
    Debug.Print "I2|" & LK("a", "[--]")
    Debug.Print "I3|" & LK("-", "[---]")
    Debug.Print "I4|" & LK("0", "[--a]")
    Debug.Print "I5|" & LK("Z", "[--a]")
    Debug.Print "I6|" & LK("b", "[--a]")
    Debug.Print "I7|" & LK("a", "[a--]")
    Debug.Print "I8|" & LK("-", "[a--]")

    Debug.Print "J1|" & LK("a", "[a--b]")
    Debug.Print "J2|" & LK("-", "[a--b]")
    Debug.Print "J3|" & LK("@", "[*-a]")
    Debug.Print "J4|" & LK("+", "[*-a]")
    Debug.Print "J5|" & LK("b", "[*-a]")
    Debug.Print "J6|" & LK("a", "[a-*]")

    Debug.Print "K1|" & LK("a", "[!-]")
    Debug.Print "K2|" & LK("-", "[!-]")
    Debug.Print "K3|" & LK("-", "[!-a]")
    Debug.Print "K4|" & LK("b", "[!-a]")
    Debug.Print "K5|" & LK("-", "[-!]")
    Debug.Print "K6|" & LK("a", "[-!]")

    RunText
End Sub

' T / F / E<number>
Private Function LK(ByVal s As String, ByVal p As String) As String
    On Error Resume Next
    Dim r As Boolean
    Err.Clear
    r = (s Like p)
    If Err.Number <> 0 Then
        LK = "E" & CStr(Err.Number)
    ElseIf r Then
        LK = "T"
    Else
        LK = "F"
    End If
    On Error GoTo 0
End Function