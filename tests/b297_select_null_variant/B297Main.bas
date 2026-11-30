Attribute VB_Name = "B297Main"

' 第二百九十刀 (§11.272)：Select Case 的 Null 标签 / Null 主语。
' 真机读数（VB6Mini P314）：主语是 **Variant** 且运行期为 Null 时，定型标签（1 / Is > 1 /
' 1 To 5 / 1,2）一个都不命中、直接 Case Else，且 **Err=0**（不是 94）。
' 只有 Case Else 的 Select 也不报错（旧发码在这里发悬空 `} else {`，cl C2181 编不过）。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function Q(ByVal s As String) As String
    Q = "[" & s & "]"
End Function

Private Function RR(ByVal rv As String) As String
    RR = Q(rv) & "|" & CStr(Err.Number)
End Function

Public Sub Main()
    On Error Resume Next
    Dim x As Variant
    Dim r As String

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1: r = "one"
        Case Else: r = "else"
    End Select
    Say "S01|Null vs 1|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Is > 1: r = "gt"
        Case Else: r = "else"
    End Select
    Say "S02|Null vs Is>1|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "S03|Null vs Case Null|" & RR(r)

    Err.Clear: x = 1: r = "NONE"
    Select Case x
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "S04|1 vs Case Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1 To 5: r = "range"
        Case Else: r = "else"
    End Select
    Say "S05|Null vs 1 To 5|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Is = Null: r = "eqnull"
        Case Else: r = "else"
    End Select
    Say "S06|Null vs Is = Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Is <> Null: r = "nenull"
        Case Else: r = "else"
    End Select
    Say "S07|Null vs Is <> Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Null To 5: r = "r1"
        Case Else: r = "else"
    End Select
    Say "S08|Null vs Null To 5|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 5 To Null: r = "r2"
        Case Else: r = "else"
    End Select
    Say "S09|Null vs 5 To Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Else: r = "else"
    End Select
    Say "S10|Null vs Else only|" & RR(r)

    Err.Clear: x = Empty: r = "NONE"
    Select Case x
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "S11|Empty vs Case Null|" & RR(r)

    Err.Clear: x = "": r = "NONE"
    Select Case x
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "S12|emptystr vs Case Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case "a": r = "a"
        Case Else: r = "else"
    End Select
    Say "S13|Null vs a|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case Is > Null: r = "gtnull"
        Case Else: r = "else"
    End Select
    Say "S14|Null vs Is > Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1, Null: r = "list"
        Case Else: r = "else"
    End Select
    Say "S15|Null vs 1,Null|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1, 2: r = "12"
        Case Else: r = "else"
    End Select
    Say "S16|Null vs 1,2|" & RR(r)

    Err.Clear: x = Null: r = "NONE"
    Select Case x
        Case 1: r = "one"
        Case Null: r = "nullcase"
        Case Else: r = "else"
    End Select
    Say "S17|Null vs 1/Null/Else|" & RR(r)

    Err.Clear: x = 3: r = "NONE"
    Select Case x
        Case Null: r = "nullcase"
        Case 2 To 4: r = "range"
        Case Else: r = "else"
    End Select
    Say "S18|3 vs Null/2To4|" & RR(r)

    Say "B297-DONE"
End Sub
