Option Explicit
Public Sub Main()
    Dim b() As Byte
    Dim c() As Byte
    On Error GoTo EH
    b = vbNullString
    Debug.Print "B926-UB=" & CStr(UBound(b))
    c = ""
    Debug.Print "B926-UB2=" & CStr(UBound(c))
    Debug.Print "B926-DONE"
    Exit Sub
EH:
    Debug.Print "B926-ERR=" & CStr(Err.Number)
End Sub
