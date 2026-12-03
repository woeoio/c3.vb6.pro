Attribute VB_Name = "B299Main"

' 第二百九十一刀 (§11.273)：Select Case 的 Variant 主语 —— 函数返回值 / 数组元素 / UDT 成员。
' 真机读数（VB6Mini P317A + P317B，14 格）与真 Variant 槽逐格相同：
'   · 运行期 Null ⇒ 任何标签（1 / Is > 1 / 1 To 5 / 1,2 / 甚至 Case Null）都不命中，直接 Case Else，
'     且 **Err=0**（旧发码一律先 vb6_VariantToLong ⇒ U01/U02/U05 三格答 [one]/[gt] 且 Err=94）；
'   · Empty 照 0 命中（U04 = zero）；非 Null 的普通命中/不命中与标量一致（U03/U07/U11/U13）。
Private Sub Say(ByVal s As String)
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

Private Function RV2() As Variant
    RV2 = 2
End Function

Private Function RV3() As Variant
    RV3 = Empty
End Function

Private Type TU
    v As Variant
    n As Long
End Type

Public Sub Main()
    On Error Resume Next
    Dim x As Variant
    Dim a(2) As Variant
    Dim u As TU
    Dim r As String

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1: r = "one"
        Case Else: r = "else"
    End Select
    Say "U00|slot Null vs 1|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case 1: r = "one"
        Case Else: r = "else"
    End Select
    Say "U01|func Null vs 1|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case Is > 1: r = "gt"
        Case Else: r = "else"
    End Select
    Say "U02|func Null vs Is>1|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV2
        Case 2: r = "two"
        Case Else: r = "else"
    End Select
    Say "U03|func 2 vs 2|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV3
        Case 0: r = "zero"
        Case Else: r = "else"
    End Select
    Say "U04|func Empty vs 0|" & RR(r)

    Err.Clear: r = "NONE"
    Select Case RV
        Case Else: r = "else"
    End Select
    Say "U05|func Null else only|" & RR(r)

    a(1) = Null
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case 1: r = "one"
        Case Else: r = "else"
    End Select
    Say "U06|elem Null vs 1|" & RR(r)

    a(1) = 2
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case Is > 1: r = "gt"
        Case Else: r = "else"
    End Select
    Say "U07|elem 2 vs Is>1|" & RR(r)

    a(1) = Null
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case Else: r = "else"
    End Select
    Say "U08|elem Null else only|" & RR(r)

    a(1) = Null
    Err.Clear: r = "NONE"
    Select Case a(1)
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "U09|elem Null vs Case Null|" & RR(r)

    u.v = Null
    Err.Clear: r = "NONE"
    Select Case u.v
        Case 1: r = "one"
        Case Else: r = "else"
    End Select
    Say "U10|udt Null vs 1|" & RR(r)

    u.v = 3
    Err.Clear: r = "NONE"
    Select Case u.v
        Case 1, 2: r = "12"
        Case Else: r = "else"
    End Select
    Say "U11|udt 3 vs 1,2|" & RR(r)

    u.v = Null
    Err.Clear: r = "NONE"
    Select Case u.v
        Case Else: r = "else"
    End Select
    Say "U12|udt Null else only|" & RR(r)

    u.v = 4
    Err.Clear: r = "NONE"
    Select Case u.v
        Case 2 To 5: r = "range"
        Case Else: r = "else"
    End Select
    Say "U13|udt 4 vs 2 To 5|" & RR(r)

    Say "B299-DONE"
End Sub
