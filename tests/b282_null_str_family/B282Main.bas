Attribute VB_Name = "B282Main"
Option Explicit

Private Function Dump(ByVal v As Variant) As String
    On Error Resume Next
    If IsNull(v) Then
        Dump = "N"
    ElseIf IsEmpty(v) Then
        Dump = "E"
    Else
        Dump = TypeName(v) & ":" & CStr(v)
    End If
    If Err.Number <> 0 Then Dump = Dump & "!e" & CStr(Err.Number)
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim v2 As Variant
    Dim a As Variant
    Dim e As Long

    ' A 组: Null 进 Null 出（Len 与取子串一族）
    Err.Clear: v = Empty
    v = Len(Null)
    Debug.Print "L1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Left(Null, 2)
    Debug.Print "L2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Left(Null, 0)
    Debug.Print "L3|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Right(Null, 2)
    Debug.Print "R1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Mid(Null, 2)
    Debug.Print "M1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Mid(Null, 2, 1)
    Debug.Print "M2|" & Dump(v) & "|" & CStr(Err.Number)

    ' 起点那一格仍是数值档: Null 进起点 = 94（不归「Null 进 Null 出」这一族）
    Err.Clear: v = Empty
    v = Mid(Null, Null)
    Debug.Print "M3|" & Dump(v) & "|" & CStr(Err.Number)

    ' 整只槽形（与字面量同一条口径）
    v2 = Null
    Err.Clear: v = Empty
    v = Mid(v2, 2)
    Debug.Print "M4|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Left(v2, 2)
    Debug.Print "L4|" & Dump(v) & "|" & CStr(Err.Number)

    ' B 组: 同一族的既有六枚（口径未动，钉住不许回退）
    Err.Clear: v = Empty
    v = Trim(Null)
    Debug.Print "T1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = LTrim(Null)
    Debug.Print "T2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = RTrim(Null)
    Debug.Print "T3|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = UCase(Null)
    Debug.Print "U1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = LCase(Null)
    Debug.Print "U2|" & Dump(v) & "|" & CStr(Err.Number)

    ' C 组: 94 那一派（Null 不许被静默当空串）
    Err.Clear: v = Empty
    v = Replace(Null, "a", "b")
    Debug.Print "P1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStrRev(Null, "b")
    Debug.Print "V1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Chr(Null)
    Debug.Print "C1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = AscW(Null)
    Debug.Print "A1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = CStr(Null)
    Debug.Print "S1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: a = Empty
    a = Split(Null, ",")
    e = Err.Number
    Debug.Print "SP1|err=" & CStr(e) & "|isarr=" & CStr(IsArray(a))

    ' D 组: 非 Null 路径一字不动
    Err.Clear: v = Empty
    v = Left("abcd", 2)
    Debug.Print "G1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Mid("abcdef", 2, 3)
    Debug.Print "G2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Len("abcd")
    Debug.Print "G3|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Trim("  x  ")
    Debug.Print "G4|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = StrComp("a", "b")
    Debug.Print "G5|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("abc", "b")
    Debug.Print "G6|" & Dump(v) & "|" & CStr(Err.Number)
End Sub
