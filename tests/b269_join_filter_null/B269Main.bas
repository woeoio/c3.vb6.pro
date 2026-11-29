Option Explicit

' §11.246 (第二百六十四刀): Join / Filter / UBound 的源、分隔符、元素三档口径。
' 真机读数: .temp/k246p 的 P407 (31 格) / P408 (18) / P409 (8) / P410 (8) / P411 (8)，本夹具取 28 格代表。
'
'   ① 源不是数组（标量字面量 / 变量 / Null / Empty）⇒ **13**（运行期，不是编译期 ——
'      `Join("abc", ",")` 在 VB6 里编得过）。
'   ② 源是多维数组 ⇒ Join **5**、Filter **13**（两边不一样）。
'   ③ 空数组先于分隔符：`Join(Array(), Null)` = ""（不报错）。
'   ④ Null 分隔符 / Null 匹配串 / Null 元素 ⇒ **94**。
'   ⑤ 元素又是数组 ⇒ 13；元素是 Empty ⇒ 文本 ""。
' 输出格式: 标号=值/Err.Number
Public Sub Main()
    Dim r As String, n As Long, e As Variant
    On Error Resume Next

    ' ---- Join: 源 ----
    Err.Clear: r = "": r = CStr(Join(Null, ",")): Debug.Print "J01=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Empty, ",")): Debug.Print "J02=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join("abc", ",")): Debug.Print "J03=" & r & "/" & CStr(Err.Number)
    Err.Clear: e = Null: r = "": r = CStr(Join(e, ",")): Debug.Print "J04=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array(), ",")): Debug.Print "J05=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array("a", "b"), "")): Debug.Print "J06=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array(1, 2, 3), "|")): Debug.Print "J07=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array("a", "b"))): Debug.Print "J08=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array("a", Empty), ",")): Debug.Print "J09=" & r & "/" & CStr(Err.Number)

    ' ---- Join: 分隔符 ----
    Err.Clear: r = "": r = CStr(Join(Array("a", "b"), Null)): Debug.Print "J10=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array(), Null)): Debug.Print "J11=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array("a", "b"), 5)): Debug.Print "J12=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array("a", "b"), Empty)): Debug.Print "J13=" & r & "/" & CStr(Err.Number)

    ' ---- Join: 元素 / 源形状 ----
    Err.Clear: r = "": r = CStr(Join(Array("a", Null), ",")): Debug.Print "J14=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array(Null), ",")): Debug.Print "J15=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(Array(Array(1)), ",")): Debug.Print "J16=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(T269Mat(), ",")): Debug.Print "J17=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(T269Mat(), Null)): Debug.Print "J18=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = CStr(Join(vbNull, ",")): Debug.Print "J19=" & r & "/" & CStr(Err.Number)

    ' ---- UBound / LBound 的标量源 ----
    Err.Clear: e = Null: n = 0: n = UBound(e): Debug.Print "U01=" & CStr(n) & "/" & CStr(Err.Number)
    Err.Clear: e = "abc": n = 0: n = LBound(e): Debug.Print "U02=" & CStr(n) & "/" & CStr(Err.Number)

    ' ---- Filter ----
    Err.Clear: r = "": r = T269Describe(Filter(Null, "x")): Debug.Print "F01=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(5, "x")): Debug.Print "F02=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array("a", "b"), Null)): Debug.Print "F03=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array(Null), "x")): Debug.Print "F04=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array(Null), "")): Debug.Print "F05=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array(1, 2), "1")): Debug.Print "F06=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array("a", "b"), "")): Debug.Print "F07=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array("ab", "cd"), "AB", True, 1)): Debug.Print "F08=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(T269Mat(), "a")): Debug.Print "F09=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(5, Null)): Debug.Print "F10=" & r & "/" & CStr(Err.Number)
    Err.Clear: r = "": r = T269Describe(Filter(Array(Array(1)), "1")): Debug.Print "F11=" & r & "/" & CStr(Err.Number)

    On Error GoTo 0
End Sub

Private Function T269Mat() As Variant
    Dim g(1, 1) As Variant
    g(0, 0) = "a": g(1, 1) = "d"
    T269Mat = g
End Function

Private Function T269Describe(ByVal v As Variant) As String
    On Error Resume Next
    Dim s As String
    s = "UB=" & CStr(UBound(v)) & "|LB=" & CStr(LBound(v))
    Dim i As Long
    For i = LBound(v) To UBound(v)
        s = s & "|[" & CStr(v(i)) & "]"
    Next i
    T269Describe = s
End Function