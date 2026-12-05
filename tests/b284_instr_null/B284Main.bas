Attribute VB_Name = "B284Main"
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
    Dim n As Long
    Dim r As String

    Err.Clear: v = Empty: v = InStr(Null, "b")
    Debug.Print "N1|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr("ab", Null)
    Debug.Print "N2|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(1, Null, "b")
    Debug.Print "N3|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(1, "ab", Null)
    Debug.Print "N4|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(Null, Null)
    Debug.Print "N5|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(1, Null, Null)
    Debug.Print "N6|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(Null, "ab", "b")
    Debug.Print "X1|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(1, "abc", "b", Null)
    Debug.Print "X2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v2 = Null: v = InStr(v2, "b")
    Debug.Print "S1|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr("ab", v2)
    Debug.Print "S2|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr(1, v2, "b")
    Debug.Print "S3|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr(1, "ab", v2)
    Debug.Print "S4|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr(v2, v2)
    Debug.Print "S5|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr(1, v2, v2)
    Debug.Print "S6|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: n = 99: v2 = Null: n = InStr(v2, "b")
    Debug.Print "C1|" & CStr(n) & "|" & CStr(Err.Number)
    Err.Clear: r = Empty: v2 = Null
    If InStr(v2, "b") Then
        r = "T"
    Else
        r = "F"
    End If
    Debug.Print "C2|" & r & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = (InStr(v2, "b") > 0)
    Debug.Print "C3|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = (InStr(v2, "b") = 0)
    Debug.Print "C4|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = InStr(v2, "b") + 1
    Debug.Print "C5|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v2 = Null: v = Len(InStr(v2, "b"))
    Debug.Print "C6|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v = InStr("abc", "b")
    Debug.Print "G1|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(2, "abc", "c")
    Debug.Print "G2|" & Dump(v) & "|" & CStr(Err.Number)
    Err.Clear: v = Empty: v = InStr(1, "abc", "c", 1)
    Debug.Print "G3|" & Dump(v) & "|" & CStr(Err.Number)
End Sub
