Option Explicit

' §11.240 (第二百五十八刀): Is 与逻辑运算混用。
' §11.236 把 Is 放进比较档 (8,9)，逻辑档（Not/And/Or/Xor/Eqv/Imp）在其后 —— 本刀量这条边界：
'   ① `Not o1 Is o2` 解析成 `Not (o1 Is o2)`（U8 = False）；
'   ② 对象比较结果与 True/False 做 Xor/Eqv/Imp（U5/U6/U7/U14/U15/U16）；
'   ③ 与数值布尔混用时结果是整数位运算（U17 = 1、U18 = 0，不是 True/False）；
'   ④ Select Case 里 `Case Is >` 是关系运算符那一形，与对象比较无关（U20）。
' 真机 P384（20 格）全对 —— 本刀是钉住，不改代码。
Public Sub Main()
    Dim o1 As Object
    Dim o2 As Object

    Debug.Print "U1|" & CStr(o1 Is o2)
    Debug.Print "U2|" & CStr(Not (o1 Is o2))
    Debug.Print "U3|" & CStr((o1 Is o2) And (o1 Is o2))
    Debug.Print "U4|" & CStr((o1 Is o2) Or (o1 Is o2))
    Debug.Print "U5|" & CStr((o1 Is o2) Xor True)
    Debug.Print "U6|" & CStr((o1 Is o2) Eqv False)
    Debug.Print "U7|" & CStr((o1 Is o2) Imp True)
    Debug.Print "U8|" & CStr(Not o1 Is o2)

    Set o1 = New Collection
    Debug.Print "U9|" & CStr(o1 Is o2)
    Debug.Print "U10|" & CStr(o1 Is o1)
    Debug.Print "U11|" & CStr(Not (o1 Is o2))
    Debug.Print "U12|" & CStr((o1 Is o1) And (o1 Is o2))
    Debug.Print "U13|" & CStr((o1 Is o1) Or (o1 Is o2))
    Debug.Print "U14|" & CStr((o1 Is o1) Xor (o1 Is o2))
    Debug.Print "U15|" & CStr((o1 Is o2) Eqv (o2 Is o2))
    Debug.Print "U16|" & CStr((o1 Is o1) Imp (o1 Is o2))

    Debug.Print "U17|" & CStr((o1 Is o1) And 1)
    Debug.Print "U18|" & CStr((o1 Is o2) Or 0)
    Debug.Print "U19|" & CStr(Not (o1 Is o1))

    Dim k As Integer
    k = 5
    Select Case k
        Case Is > 3
            Debug.Print "U20|big"
        Case Else
            Debug.Print "U20|small"
    End Select
End Sub