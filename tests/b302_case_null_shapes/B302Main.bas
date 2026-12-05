Attribute VB_Name = "B302Main"

' 第二百九十二刀 (§11.274)：三形 Variant 主语（函数返回 / 数组元素 / UDT 成员）的 Case Null。
' 真机读数（VB6Mini P320，九格）：'Case Null' / 'Case Is = Null' / 'Case Null To 5' 三种标签
' 对 Null 主语**一律不命中**，落到 Case Else，且 Err.Number 恒 0 —— 带 On Error GoTo 的处理器
' 也一次都不进（F1..U2 九格都是 [else]|0）。非 Null 的 5 对 Case Null 同样不命中（V1）。
Private Type TU
    v As Variant
    n As Long
End Type

Private Sub P(ByVal s As String)
    Debug.Print s
End Sub

Private Function Q(ByVal s As String) As String
    Q = "[" & s & "]"
End Function

Private Function RR(ByVal rv As String) As String
    RR = Q(rv) & "|" & CStr(Err.Number)
End Function

Private Function RV() As Variant
    RV = Null
End Function

Private Function RVN() As Variant
    RVN = 5
End Function

Public Sub Main()
    Dim a(1) As Variant
    Dim u As TU
    Dim r As String

    On Error GoTo H

    Err.Clear: r = "NONE"
    Select Case RV
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    P "F1|func Null vs Case Null|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case 1: r = "one"
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    P "F2|func Null vs 1/Null|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case Is = Null: r = "isnull"
        Case Else: r = "else"
    End Select
    P "F3|func Null vs Is = Null|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case Null To 5: r = "range"
        Case Else: r = "else"
    End Select
    P "F4|func Null vs Null To 5|" & RR(r)

    a(1) = Null
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    P "E1|elem Null vs Case Null|" & RR(r)

    a(1) = Null
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case Is = Null: r = "isnull"
        Case Else: r = "else"
    End Select
    P "E2|elem Null vs Is = Null|" & RR(r)

    u.v = Null
    Err.Clear: r = "NONE"
    Select Case u.v
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    P "U1|udt Null vs Case Null|" & RR(r)

    u.v = Null
    Err.Clear: r = "NONE"
    Select Case u.v
        Case Null To 5: r = "range"
        Case Else: r = "else"
    End Select
    P "U2|udt Null vs Null To 5|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RVN
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    P "V1|func 5 vs Case Null|" & RR(r)

    P "B302-DONE"
    Exit Sub
H:
    P "HANDLER|" & "line=" & Erl & "|" & RR("h")
    Resume Next
End Sub
