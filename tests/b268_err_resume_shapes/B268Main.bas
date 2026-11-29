Option Explicit

' §11.245 (第二百六十三刀): 错误帧的口径 —— callee 里被 `On Error Resume Next` 接住的错误，
' **调用方那条语句照常完成**；callee 自己那一条语句仍然中止。
' 真机读数: .temp/k245p 的 P405 (14 格) / P406 (8 格)。
'
'   ① 被接住的错误不改调用方语句：赋值拿到返回值（A2 = E94，改前是 OLD）、
'      Print 照印（B1 改前整行空白）、两层调用也照旧（B1/B2）、If/Select Case/参数位都照旧。
'   ② callee 内部自己的语句仍按"报错即中止"走：D1/D2 里 `a = Split(Null…)` 报 94 之后
'      `n = n + 1` 照跑，但 a 不动；同一层的 D5/D6 目标值保持不变（7 / 8）。
'   ③ 一条语句里两次调用、两次都被吃掉 ⇒ 整句完成（D7/D8）；
'      先吃掉一个、再来一个本层没人接 ⇒ 整句中止、目标不动（D9 = OLD|13）。
'   ④ 被吃掉的错误**不清 Err**：C4 读回 94。
Public Sub Main()
    Dim r As String

    ' ① 1 层 helper 的四种语句形状
    Debug.Print "A1|" & T268H1(Null)
    r = "OLD"
    r = T268H1(Null)
    Debug.Print "A2|" & r
    Debug.Print "A3|" & CStr(T268H1(Null))
    Debug.Print "A4|" & Len(T268H1(Null))
    If T268H1(Null) = "E94" Then
        Debug.Print "A5|T"
    Else
        Debug.Print "A5|F"
    End If
    Select Case T268H1(Null)
        Case "E94"
            Debug.Print "A6|E94"
        Case Else
            Debug.Print "A6|other"
    End Select
    Call T268S1(Null, "A7")

    ' ② 两层调用
    Debug.Print "B1|" & T268G1(Null)
    r = "OLD"
    r = T268G1(Null)
    Debug.Print "B2|" & r
    Call T268SG(Null)

    ' ③ 对照：不报错
    Debug.Print "C1|" & T268H1("a,b")
    r = "OLD"
    r = T268H1("a,b")
    Debug.Print "C2|" & r

    ' ④ 被吃掉的错误不清 Err
    Err.Clear
    Debug.Print "C3|" & T268H1(Null)
    Debug.Print "C4|" & CStr(Err.Number)

    ' ⑤ callee 自己那条语句仍中止
    Debug.Print "D1|" & T268H2(Null)
    r = "OLD"
    r = T268H2(Null)
    Debug.Print "D2|" & r
    Call T268S2(Null)

    ' ⑥ 本层自己的语句级中止
    Dim x As Long
    On Error Resume Next
    x = 7
    x = CLng("z")
    Debug.Print "D5|" & CStr(x) & "|" & CStr(Err.Number)
    x = 8
    x = 1 / 0
    Debug.Print "D6|" & CStr(x) & "|" & CStr(Err.Number)
    On Error GoTo 0

    ' ⑦ 一条语句里两次调用
    Debug.Print "D7|" & T268H1(Null) & "|" & T268H1("a,b")
    r = "OLD"
    r = T268H1(Null) & "|" & T268H1(Null)
    Debug.Print "D8|" & r

    ' ⑧ 先吃掉一个、再来一个本层没人接
    On Error Resume Next
    Err.Clear
    r = "OLD"
    r = T268H1(Null) & CStr(CLng("z"))
    Debug.Print "D9|" & r & "|" & CStr(Err.Number)
    On Error GoTo 0
End Sub

' 1 层：自己吃掉 94 并返回 E94
Private Function T268H1(ByVal s As Variant) As String
    On Error Resume Next
    Dim a() As String, n As Long
    Err.Clear
    a = Split(s, ",", -1, 0)
    n = Err.Number
    If n <> 0 Then
        T268H1 = "E" & CStr(n)
        Exit Function
    End If
    T268H1 = "UB=" & CStr(UBound(a))
End Function

Private Sub T268S1(ByVal s As Variant, ByVal lb As String)
    Debug.Print lb & "|" & T268H1(s)
End Sub

Private Function T268G1(ByVal s As Variant) As String
    T268G1 = T268H1(s)
End Function

Private Sub T268SG(ByVal s As Variant)
    Call T268S1(s, "B3")
End Sub

' 自己那条语句被中止（a 不动），函数照常往下跑
Private Function T268H2(ByVal s As Variant) As String
    On Error Resume Next
    Dim a() As String, n As Long
    n = 0
    a = Split(s, ",", -1, 0)
    n = n + 1
    T268H2 = "after-" & CStr(n) & "-" & CStr(Err.Number)
End Function

Private Sub T268S2(ByVal s As Variant)
    On Error Resume Next
    Dim a() As String, n As Long
    n = 0
    a = Split(s, ",", -1, 0)
    n = n + 1
    Debug.Print "D4|cont-" & CStr(n) & "-" & CStr(Err.Number)
End Sub