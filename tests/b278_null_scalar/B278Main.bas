Attribute VB_Name = "Module1"
Option Explicit

' §11.255 (第二百七十三刀): Null 进「标量目标 / 条件位」。
' 真机读数 (.temp/k255p/P280.bas + P282.bas, VB6Mini /make):
'   · 标量目标收 Null 可传播的比较/逻辑右值 ⇒ Error 94 且**目标一字不动**
'       B1 True/94  B2 True/94  L1 99/94  L2 99/94  M1 7/94  Y1 7/94
'       D1 1.5/94   C1 2.5/94   S3 KEEP/94  S4 KEEP/94
'   · 条件位把 Null 当**假**
'       F1 F/0  F2 F/0  F3 0/0  F4 E/0  F5 0/0
'   · 直接 `x = Null` 那一族本来就在册 (B3/L3/M3/Y3/D3/S5 全 94)
' 本 fixture 只收这两族；Select Case / Or/And/Xor/Not 真值表 / IIf 归下一刀。

Private Function D(ByVal v As Variant) As String
    If IsNull(v) Then
        D = "NULL"
    ElseIf IsEmpty(v) Then
        D = "EMPTY"
    Else
        D = CStr(v)
    End If
End Function

Public Sub Main()
    On Error Resume Next

    Dim x As Variant
    Dim r As Variant
    Dim b As Boolean
    Dim n As Long
    Dim m As Integer
    Dim y As Byte
    Dim dd As Double
    Dim cc As Currency
    Dim s As String
    Dim cnt As Long

    ' ---- 标量目标：比较右值带 Null ----
    Err.Clear: b = True: b = (Trim(Null) = "")
    Debug.Print "B1=" & D(b) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: b = True: b = (x = "")
    Debug.Print "B2=" & D(b) & "/" & CStr(Err.Number)
    Err.Clear: b = True: b = Null
    Debug.Print "B3=" & D(b) & "/" & CStr(Err.Number)

    Err.Clear: n = 99: n = (Trim(Null) = "")
    Debug.Print "L1=" & D(n) & "/" & CStr(Err.Number)
    Err.Clear: x = Null: n = 99: n = (x = "")
    Debug.Print "L2=" & D(n) & "/" & CStr(Err.Number)
    Err.Clear: n = 99: n = Null
    Debug.Print "L3=" & D(n) & "/" & CStr(Err.Number)

    Err.Clear: m = 7: m = (Trim(Null) = "")
    Debug.Print "M1=" & D(m) & "/" & CStr(Err.Number)
    Err.Clear: m = 7: m = Null
    Debug.Print "M3=" & D(m) & "/" & CStr(Err.Number)

    Err.Clear: y = 7: y = (Trim(Null) = "")
    Debug.Print "Y1=" & D(y) & "/" & CStr(Err.Number)
    Err.Clear: y = 7: y = Null
    Debug.Print "Y3=" & D(y) & "/" & CStr(Err.Number)

    Err.Clear: dd = 1.5: dd = (Trim(Null) = "")
    Debug.Print "D1=" & D(dd) & "/" & CStr(Err.Number)
    Err.Clear: dd = 1.5: dd = Null
    Debug.Print "D3=" & D(dd) & "/" & CStr(Err.Number)

    Err.Clear: cc = 2.5: cc = (Trim(Null) = "")
    Debug.Print "C1=" & D(cc) & "/" & CStr(Err.Number)

    Err.Clear: x = Null: s = "KEEP": s = (x = "")
    Debug.Print "S3=" & D(s) & "/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = (Trim(Null) = "")
    Debug.Print "S4=" & D(s) & "/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = Null
    Debug.Print "S5=" & D(s) & "/" & CStr(Err.Number)

    ' ---- 条件位：Null 当假 ----
    Err.Clear: r = "?"
    If (Trim(Null) = "") Then r = "T" Else r = "F"
    Debug.Print "F1=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "?"
    If Null Then r = "T" Else r = "F"
    Debug.Print "F2=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: cnt = 0
    Do While (Trim(Null) = "")
        cnt = cnt + 1
        If cnt > 3 Then Exit Do
    Loop
    Debug.Print "F3=" & D(cnt) & "/" & CStr(Err.Number)

    Err.Clear: r = "?"
    If False Then
        r = "T"
    ElseIf (Trim(Null) = "") Then
        r = "X"
    ElseIf True Then
        r = "E"
    Else
        r = "?"
    End If
    Debug.Print "F4=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: cnt = 0
    While (Trim(Null) = "")
        cnt = cnt + 1
        If cnt >= 4 Then GoTo AfterW
    Wend
AfterW:
    Debug.Print "F5=" & D(cnt) & "/" & CStr(Err.Number)

    ' ---- Variant 目标仍是 Null（对照组，不许被这一刀改掉） ----
    Err.Clear: r = "SENT": r = (Trim(Null) = "")
    Debug.Print "R1=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = CStr(Trim(Null))
    Debug.Print "R2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = CLng(Trim(Null))
    Debug.Print "R3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = CBool(Trim(Null))
    Debug.Print "R4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IsNull(Trim(Null))
    Debug.Print "R5=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = VarType(Trim(Null))
    Debug.Print "R6=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = TypeName(Trim(Null))
    Debug.Print "R7=" & D(r) & "/" & CStr(Err.Number)
End Sub
