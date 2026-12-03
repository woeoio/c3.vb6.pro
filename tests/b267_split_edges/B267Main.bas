Option Explicit

' §11.244 (第二百六十二刀): Split 的边界参数。
' 真机读数: .temp/k244p 的 P398 (34 格) / P400 (15 格) / P402 (4 格)。
'   ① limit < -1 ⇒ Err 5（号 5 / 来源 = 工程名 / 描述 "Invalid procedure call or argument"）；
'   ② limit = 0 ⇒ **空数组**（UBound = -1），不是"按 -1 全切"；
'   ③ 分隔符是空串 ⇒ **不切**，整体一个元素（且**优先于 limit**：`Split("abc","",0)` = ["abc"]）；
'   ④ 表达式是空串且分隔符非空 ⇒ **空数组**（不是 [""]）；
'   ⑤ Null 作表达式或分隔符 ⇒ Err 94；
'   ⑥ compare 参数真的生效（vbTextCompare 下大小写不敏感）。
' ⚠ 夹具写法：这些格都是 `Debug.Print "…" & helper(…)` 的形状。若把 helper 的结果**赋给变量**再打印，
'   本仓当前会把那条赋值语句整条吞掉（见 P403/P404 的 V1/V4/V5/V6/V10 与账 §11.245 待办）——
'   那是错误帧的另一个口径问题，不是 Split 的语义，别混进来。
Public Sub Main()
    ' --- limit：-1 / 0 / 1 / 2 / 3 / 99 / -2
    Debug.Print "A1|" & T267P("a,b,c", ",")
    Debug.Print "A2|" & T267P3("a,b,c", ",", -1)
    Debug.Print "A3|" & T267P3("a,b,c", ",", 0)
    Debug.Print "A4|" & T267P3("a,b,c", ",", 1)
    Debug.Print "A5|" & T267P3("a,b,c", ",", 2)
    Debug.Print "A6|" & T267P3("a,b,c", ",", 3)
    Debug.Print "A7|" & T267P3("a,b,c", ",", 99)
    Debug.Print "A8|" & T267P3("a,b,c", ",", -2)

    ' --- 空表达式 / 空分隔符
    Debug.Print "B1|" & T267P("", ",")
    Debug.Print "B2|" & T267P("abc", "")
    Debug.Print "B3|" & T267P("", "")
    Debug.Print "B4|" & T267P3("a,b", "", 2)

    ' --- 空元素
    Debug.Print "C1|" & T267P(",", ",")
    Debug.Print "C2|" & T267P("a,,b", ",")
    Debug.Print "C3|" & T267P("a,b,", ",")
    Debug.Print "C4|" & T267P(",,,", ",")

    ' --- Null / Empty
    Debug.Print "D1|" & T267Parts(Null, ",", -1, 0)
    Debug.Print "D2|" & T267PV(Empty, ",")
    Debug.Print "D3|" & T267PV("a,b", Empty)
    Debug.Print "D4|" & T267Parts("a,b", Null, -1, 0)

    ' --- compare（0 = Binary / 1 = Text）
    Debug.Print "E1|" & T267PC("aXbXc", "x", -1, 0)
    Debug.Print "E2|" & T267PC("aXbXc", "x", -1, 1)
    Debug.Print "E3|" & T267PC("aXb", "x", 2, 1)

    ' --- Join 回转
    Debug.Print "G1|" & T267JN(Split("a,b,c", ","), "-")
    Debug.Print "G2|" & T267JN(Split("", ","), "-")

    ' --- limit 的负值族：一律 Err 5
    Debug.Print "L1|" & T267P3("a,b,c", ",", -2)
    Debug.Print "L2|" & T267P3("a,b,c", ",", -3)
    Debug.Print "L3|" & T267P3("a,b,c", ",", -99)

    ' --- 空表达式 × limit
    Debug.Print "M1|" & T267P3("", ",", 1)
    Debug.Print "M2|" & T267P3("", ",", 2)
    Debug.Print "M3|" & T267P3("", ",", 0)
    Debug.Print "M4|" & T267P3("", "", 1)

    ' --- 单元素 × limit
    Debug.Print "P1|" & T267P3("a", ",", 1)
    Debug.Print "P2|" & T267P3("a", ",", 2)
    Debug.Print "P3|" & T267P3("a", ",", 0)

    ' --- 空分隔符优先于 limit
    Debug.Print "Q1|" & T267P3("abc", "", 1)
    Debug.Print "Q2|" & T267P3("abc", "", 2)
    Debug.Print "Q3|" & T267P3("abc", "", 0)

    ' --- Err 三格：limit = -2 的号 / 来源(工程名) / 描述
    Dim a() As String
    On Error Resume Next
    Err.Clear
    a = Split("a,b,c", ",", -2)
    Debug.Print "S1|" & CStr(Err.Number) & "|" & Err.Source & "|" & Err.Description
    Err.Clear
    a = Split("a,b,c", ",", 0)
    Debug.Print "S2|" & CStr(Err.Number) & "|UB=" & CStr(UBound(a))
    On Error GoTo 0
End Sub

' "UB=n|LB=m|[e]|[e]..." / "E<number>"
Private Function T267Parts(ByVal s As Variant, ByVal d As Variant, ByVal lim As Variant, ByVal cm As Variant) As String
    On Error Resume Next
    Dim a() As String, r As String, i As Long
    Err.Clear
    a = Split(s, d, lim, cm)
    If Err.Number <> 0 Then
        T267Parts = "E" & CStr(Err.Number)
        Exit Function
    End If
    r = "UB=" & CStr(UBound(a)) & "|LB=" & CStr(LBound(a))
    For i = LBound(a) To UBound(a)
        r = r & "|[" & a(i) & "]"
    Next
    T267Parts = r
End Function

Private Function T267P(ByVal s As String, ByVal d As String) As String
    T267P = T267Parts(s, d, -1, 0)
End Function

Private Function T267P3(ByVal s As String, ByVal d As String, ByVal lim As Long) As String
    T267P3 = T267Parts(s, d, lim, 0)
End Function

Private Function T267PV(ByVal s As Variant, ByVal d As Variant) As String
    T267PV = T267Parts(s, d, -1, 0)
End Function

Private Function T267PC(ByVal s As String, ByVal d As String, ByVal lim As Long, ByVal cm As Long) As String
    T267PC = T267Parts(s, d, lim, cm)
End Function

Private Function T267JN(ByVal a As Variant, ByVal d As String) As String
    On Error Resume Next
    Dim r As String
    Err.Clear
    r = Join(a, d)
    If Err.Number <> 0 Then
        T267JN = "E" & CStr(Err.Number)
    Else
        T267JN = "[" & r & "]"
    End If
End Function