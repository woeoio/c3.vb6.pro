Attribute VB_Name = "B280Main"
Option Explicit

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
    Dim v As Variant
    Dim x As Variant
    Dim r As Variant
    Dim b As Boolean
    Dim n As Long
    Dim s As String
    x = Null

    ' A 族: Case Null —— 进该支且 Err=94
    Err.Clear
    Select Case 1
    Case Null
        Debug.Print "A4|N|" & CStr(Err.Number)
    Case 1
        Debug.Print "A4|1|" & CStr(Err.Number)
    Case Else
        Debug.Print "A4|E|" & CStr(Err.Number)
    End Select

    ' G 族: 三值逻辑（Variant 目标）
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") Or True): Debug.Print "G1|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") Or False): Debug.Print "G2|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") And True): Debug.Print "G3|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") And False): Debug.Print "G4|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") Xor True): Debug.Print "G5|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = ((Trim(Null) = "") Xor False): Debug.Print "G6|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Not (Trim(Null) = ""): Debug.Print "G7|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Null Or True): Debug.Print "G8|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Null And True): Debug.Print "G9|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = (Not Null): Debug.Print "G10|" & D(r) & "|" & CStr(Err.Number)

    ' T 族: IIf 答「被选中那一支的子类型」（Boolean 不被压成 -1）
    Err.Clear: r = "SENT": r = IIf(1, True, False): Debug.Print "T1|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IIf(0, True, False): Debug.Print "T2|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: b = IIf(1, True, False): Debug.Print "T3|" & CStr(b) & "|" & CStr(Err.Number)
    Err.Clear: n = IIf(1, True, False): Debug.Print "T4|" & CStr(n) & "|" & CStr(Err.Number)
    Err.Clear
    If IIf(1, True, False) Then
        Debug.Print "T5|T|" & CStr(Err.Number)
    Else
        Debug.Print "T5|F|" & CStr(Err.Number)
    End If
    Err.Clear: r = "SENT": r = IIf(1, CByte(5), CByte(6)): Debug.Print "T6|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IIf(1, 1, True): Debug.Print "T7|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IIf(1, True, 1): Debug.Print "T8|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IIf(1, CInt(2), CLng(3)): Debug.Print "T9|" & D(r) & "|" & CStr(Err.Number)
    Err.Clear: b = IIf(0, False, True): Debug.Print "T10|" & CStr(b) & "|" & CStr(Err.Number)
    Err.Clear: s = IIf(1, True, False): Debug.Print "T11|" & s & "|" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = IIf(1, True, True): Debug.Print "T12|" & D(r) & "|" & CStr(Err.Number)

    ' R 族: 零回归护栏（没有 Null 标签的 Select Case 照旧）
    Err.Clear
    Select Case 2
    Case 1, 2
        Debug.Print "R1|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "R1|miss|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case "b"
    Case "a", "b"
        Debug.Print "R2|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "R2|miss|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case Null
    Case Null
        Debug.Print "R3|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R3|E|" & CStr(Err.Number)
    End Select

    ' R4..R10: `Case Null` 与主语那一档的关系（真机 P288：Variant 主语不抛、定型主语抛 94）
    v = Null
    Err.Clear
    Select Case v
    Case Null
        Debug.Print "R4|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R4|E|" & CStr(Err.Number)
    End Select

    v = 1
    Err.Clear
    Select Case v
    Case Null
        Debug.Print "R5|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R5|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case Null, 1
        Debug.Print "R6|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "R6|miss|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1.5
    Case Null
        Debug.Print "R7|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R7|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case "a"
    Case Null
        Debug.Print "R8|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R8|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case 1
    Case 2
        Debug.Print "R9|2|" & CStr(Err.Number)
    Case Null
        Debug.Print "R9|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R9|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case True
    Case Null
        Debug.Print "R10|N|" & CStr(Err.Number)
    Case Else
        Debug.Print "R10|E|" & CStr(Err.Number)
    End Select
End Sub
