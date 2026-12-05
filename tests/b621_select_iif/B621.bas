Option Explicit

' ?378???: ?????? Case IIf(...)?
' IIf ?????? (Long ?? vs Integer ???) ? C3 ? vb6_IIfVariant,
' ????? int32_t ???? == ? C2088??? struct ???(VBMAN 14 ?)?
' ????? VB6 /run ??: hit/miss/hit/ge/out?
Const K_Long As Long = 12

Sub Main()
    Dim n As Long
    Dim flag As Boolean

    n = 12
    flag = True
    Select Case n
        Case IIf(flag, K_Long, -1)
            Debug.Print "C3ProbeB621-A1=hit"
        Case Else
            Debug.Print "C3ProbeB621-A1=miss"
    End Select

    n = 5
    Select Case n
        Case IIf(flag, K_Long, -1)
            Debug.Print "C3ProbeB621-A2=hit"
        Case Else
            Debug.Print "C3ProbeB621-A2=miss"
    End Select

    n = -1
    flag = False
    Select Case n
        Case IIf(flag, K_Long, -1)
            Debug.Print "C3ProbeB621-A3=hit"
        Case Else
            Debug.Print "C3ProbeB621-A3=miss"
    End Select

    ' Case Is ? Case lo To hi ???? (?????????)
    n = 7
    Select Case n
        Case Is >= IIf(flag, 9, 1)
            Debug.Print "C3ProbeB621-A4=ge"
        Case Else
            Debug.Print "C3ProbeB621-A4=lt"
    End Select

    n = 5
    Select Case n
        Case IIf(flag, K_Long, 2) To IIf(flag, K_Long, 3)
            Debug.Print "C3ProbeB621-A5=in"
        Case Else
            Debug.Print "C3ProbeB621-A5=out"
    End Select
End Sub