Attribute VB_Name = "B283Main"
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

    Err.Clear: v = Empty
    v = Str(Null)
    Debug.Print "N1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = StrReverse(Null)
    Debug.Print "N2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = StrComp(Null, "a")
    Debug.Print "N3|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(5)
    Debug.Print "G1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = StrReverse("abc")
    Debug.Print "G2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = StrComp("a", "b")
    Debug.Print "G3|" & Dump(v) & "|" & CStr(Err.Number)
End Sub
