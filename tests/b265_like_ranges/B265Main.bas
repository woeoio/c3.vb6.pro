Option Explicit

' §11.242 (第二百六十刀): Like 的退化区间与不可解析模式。
' 真机读数: .temp/k242p 的 P388 (44 格) / P389 (24) / P390 (27) / P391 (12) / P393 (5 格 Err 面)。
'   ① 组尾/组首的 `-` 是字面成员（`[a-]` = {a,-}、`[-a]` = {-,a}），不是空区间；
'   ② 反向区间 `[c-a]` / `[a-9]` / `[a--]` 在真机上是 **Err 93 (Invalid pattern string)**，
'      不是"恒假"；抛点在组被求值那一刻 —— 前面的字面量先失配、或输入已尽时不抛；
'   ③ 未闭合组 `[abc` / `[a-` / `[!` 也是 Err 93，但取反组在**已命中**时先答不匹配
'      （`("a" Like "[!abc")` = False，`("b" Like "[!abc")` = Err 93）；
'   ④ 空组 `[]` 是**零宽**成功（`("" Like "[]")` = True、`("ab" Like "a[]b")` = True），
'      取反的空组 `[!]` 谁也不匹配（空串与单字符都 False）。
Public Sub Main()
    Dim z As String
    z = Chr(0)

    ' A. 组尾的 `-`
    Debug.Print "A1|" & LK("a", "[a-]")
    Debug.Print "A2|" & LK("-", "[a-]")
    Debug.Print "A3|" & LK("b", "[a-]")

    ' B. 只有 `-`
    Debug.Print "B1|" & LK("-", "[-]")
    Debug.Print "B2|" & LK("a", "[-]")
    Debug.Print "B3|" & LK("]", "[-]")

    ' C. 取反的组尾 `-`
    Debug.Print "C1|" & LK("-", "[!-]")
    Debug.Print "C2|" & LK("a", "[!-]")

    ' D. 组首的 `-`
    Debug.Print "D1|" & LK("-", "[-a]")
    Debug.Print "D2|" & LK("a", "[-a]")
    Debug.Print "D3|" & LK("b", "[-a]")

    ' E. 正常区间对照
    Debug.Print "E1|" & LK("b", "[a-c]")
    Debug.Print "E2|" & LK("d", "[a-c]")

    ' F. 反向区间 —— 93
    Debug.Print "F1|" & LK("c", "[c-a]")
    Debug.Print "F2|" & LK("a", "[c-a]")
    Debug.Print "F3|" & LK("b", "[c-a]")
    Debug.Print "F4|" & LK("-", "[c-a]")

    ' G. 未闭合组 —— 93
    Debug.Print "G1|" & LK("a", "[a-")
    Debug.Print "G2|" & LK("-", "[a-")
    Debug.Print "G3|" & LK("[", "[a-")

    ' H. 组后跟一个字符
    Debug.Print "H1|" & LK("ab", "[a-]b")
    Debug.Print "H2|" & LK("-b", "[a-]b")
    Debug.Print "H3|" & LK("abb", "[a-]b")

    ' I. `-` 到 `/` 的区间
    Debug.Print "I1|" & LK("-", "[--/]")
    Debug.Print "I2|" & LK(".", "[--/]")
    Debug.Print "I3|" & LK("/", "[--/]")
    Debug.Print "I4|" & LK("0", "[--/]")

    ' J. 取反 + 组尾 `-`
    Debug.Print "J1|" & LK("a", "[!a-]")
    Debug.Print "J2|" & LK("-", "[!a-]")
    Debug.Print "J3|" & LK("b", "[!a-]")

    ' K. 组后跟字面量 `]`
    Debug.Print "K1|" & LK("a]", "[a-]]")
    Debug.Print "K2|" & LK("-]", "[a-]]")
    Debug.Print "K3|" & LK("]", "[a-]]")

    ' L. 反向且跨档 —— 93
    Debug.Print "L1|" & LK("a", "[a-9]")
    Debug.Print "L2|" & LK("9", "[a-9]")
    Debug.Print "L3|" & LK("b", "[a-9]")

    ' M. 大小写（二进制档）
    Debug.Print "M1|" & LK("A", "[A-]")
    Debug.Print "M2|" & LK("a", "[A-]")

    ' N. NUL 当组员 / 区间端点
    Debug.Print "N1|" & LK(z, "[a-]")
    Debug.Print "N2|" & LK("a", "[" & z & "-]")
    Debug.Print "N3|" & LK("-", "[" & z & "-]")
    Debug.Print "N4|" & LK("a", "[" & z & "-a]")

    ' O. 多个 `-` 的解析
    Debug.Print "O1|" & LK("a", "[a--]")
    Debug.Print "O2|" & LK("5", "[a-b-c]")
    Debug.Print "O3|" & LK("-", "[a-b-c]")
    Debug.Print "O4|" & LK("-", "[---]")

    ' P. 空组零宽
    Debug.Print "P1|" & LK("", "[]")
    Debug.Print "P2|" & LK("ab", "a[]b")
    Debug.Print "P3|" & LK("ab", "a[]")
    Debug.Print "P4|" & LK("", "[]]")

    ' Q. 取反的空组
    Debug.Print "Q1|" & LK("a", "[!]")
    Debug.Print "Q2|" & LK("", "[!]")

    ' R. 未闭合的取反组: 已命中先答 False, 否则 93
    Debug.Print "R1|" & LK("a", "[!abc")
    Debug.Print "R2|" & LK("b", "[!abc")
    Debug.Print "R3|" & LK("b", "[!a-c")

    ' S. 抛错的时机: 前面失配 / 输入已尽都不抛
    Debug.Print "S1|" & LK("x", "y[c-a]")
    Debug.Print "S2|" & LK("", "[c-a]")
    Debug.Print "S3|" & LK("", "[abc")

    ' U. Err 三格 (号/描述/来源由工程名播种)
    Dim r As Boolean
    On Error Resume Next
    Err.Clear
    r = ("a" Like "[z-a]")
    Debug.Print "U1|" & CStr(Err.Number) & "|" & Err.Description

    Err.Clear
    Err.Raise 5, , "prev"
    r = ("a" Like "[abc")
    Debug.Print "U2|" & CStr(Err.Number) & "|" & Err.Description

    RunText
End Sub

' T / F / E<number>
Public Function LK(ByVal s As String, ByVal p As String) As String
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