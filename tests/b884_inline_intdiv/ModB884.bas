Attribute VB_Name = "ModB884"
Option Explicit

' b884: integer division/mod helpers are now static inline in vb6rtl_builtin.h.
' Guard constant-divisor fast path, negative truncation, and divide-by-zero Err 11.
Public Sub Main()
    Dim i As Long, s As Long
    For i = -10 To 10
        s = s + (i \ 7) * 100 + (i Mod 7)
    Next
    Debug.Print "B884-LOOP=" & CStr(s)
    Dim a As Long, b As Long, x As Long
    a = -7: b = 2
    Debug.Print "B884-NEG=" & CStr(a \ b) & "," & CStr(a Mod b)
    Debug.Print "B884-CONST=" & CStr(12345 \ 7) & "," & CStr(12345 Mod 7)
    On Error Resume Next
    x = 77
    b = 0
    x = 123 \ b
    Debug.Print "B884-DIV0=" & CStr(x) & "," & CStr(Err.Number)
    Err.Clear
    x = 88
    x = 123 Mod b
    Debug.Print "B884-MOD0=" & CStr(x) & "," & CStr(Err.Number)
    Err.Clear
    Dim dbl As Double
    dbl = 1.5
    dbl = 1.5 / b
    Debug.Print "B884-DBL0=" & CStr(dbl) & "," & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0
    Debug.Print "B884-DONE"
End Sub
