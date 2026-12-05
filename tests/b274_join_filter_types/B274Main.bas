Option Explicit

' §11.251 (第二百六十九刀): Join / Filter 的**源元素类型**与空数组口径。
' 真机读数: .temp/k251p 的 P263 (K1..K7) / P264 (A4/A7/A8/A9) / P262 (O1)。
'   ① Join 只吃 String()/Variant() 源 —— 类型化数组 (Long() 等) ⇒ **5**，
'      而 Filter 对同一枚 Long() 源 ⇒ **13**（两边不同号，别合并）。
'   ② 未分配的动态数组 (String()/Variant()) ⇒ Join 给 ""、不报错。
'   ③ Join 的元素是 Null ⇒ 94；分隔符省略 ⇒ 一个空格。
'   ④ Filter 的元素是对象 ⇒ **450**。
'   ⑤ 以上每一格 raise 时，目标一个字都不写（哨兵 "SENT" 仍在）。
' 输出格式: 标号=值/Err.Number
Private Sub P(ByVal s As String)
    Debug.Print s
End Sub

Private Function D(ByVal a As Variant) As String
    Dim i As Long
    Dim r As String
    On Error Resume Next
    If IsNull(a) Then
        D = "NULL"
        Exit Function
    End If
    If Not IsArray(a) Then
        D = "notarray"
        Exit Function
    End If
    For i = LBound(a) To UBound(a)
        If i > LBound(a) Then r = r & ","
        If IsObject(a(i)) Then
            r = r & "[OBJ]"
        ElseIf IsNull(a(i)) Then
            r = r & "[NULL]"
        ElseIf IsEmpty(a(i)) Then
            r = r & "[EMPTY]"
        Else
            r = r & "[" & CStr(a(i)) & "]"
        End If
    Next i
    D = "UB=" & CStr(UBound(a)) & "|" & r
End Function

Sub Main()
    On Error Resume Next
    Dim r As Variant
    Dim sa(2) As String
    Dim la(2) As Long
    Dim fa(2) As Variant
    Dim es() As String
    Dim ev() As Variant
    Dim oa(1) As Variant

    sa(0) = "a": sa(1) = "b": sa(2) = "c"
    la(0) = 1: la(1) = 2: la(2) = 3

    Err.Clear: r = "SENT": r = Join(la, "-")
    P "K1=" & CStr(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Join(es, "-")
    P "K2=" & CStr(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Join(ev, "-")
    P "K3=" & CStr(r) & "/" & CStr(Err.Number)

    fa(0) = "x": fa(1) = Null: fa(2) = "y"
    Err.Clear: r = "SENT": r = Join(fa, "-")
    P "K4=" & CStr(r) & "/" & CStr(Err.Number)

    fa(0) = 1: fa(1) = 2: fa(2) = 3
    Err.Clear: r = "SENT": r = Join(fa, "-")
    P "K5=" & CStr(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Join(sa)
    P "K6=" & CStr(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Join(sa, vbNullString)
    P "K7=" & CStr(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Filter(la, "1")
    P "K8=" & D(r) & "/" & CStr(Err.Number)

    Set oa(0) = New Collection
    oa(1) = "a"
    Err.Clear: r = "SENT": r = Filter(oa, "a")
    P "K9=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Join(sa, "-")
    P "K10=" & CStr(r) & "/" & CStr(Err.Number)
End Sub