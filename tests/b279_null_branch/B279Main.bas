Attribute VB_Name = "B279Main"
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
    Dim x As Variant
    Dim b As Boolean
    x = Null

    Err.Clear
    Select Case (Trim(Null) = "")
    Case True
        Debug.Print "A1|T|" & CStr(Err.Number)
    Case False
        Debug.Print "A1|F|" & CStr(Err.Number)
    Case Else
        Debug.Print "A1|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case (x = "")
    Case True
        Debug.Print "A2|T|" & CStr(Err.Number)
    Case False
        Debug.Print "A2|F|" & CStr(Err.Number)
    Case Else
        Debug.Print "A2|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case Null
    Case True
        Debug.Print "A3|T|" & CStr(Err.Number)
    Case False
        Debug.Print "A3|F|" & CStr(Err.Number)
    Case Else
        Debug.Print "A3|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Debug.Print "H1|" & D(IIf(Null, 1, 2)) & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "H2|" & D(IIf((Trim(Null) = ""), 1, 2)) & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "H3|" & D(IIf(Trim(Null) = "", 1, 2)) & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "H4|" & D(IIf(x, 1, 2)) & "|" & CStr(Err.Number)
    Err.Clear
    b = IIf(Null, True, False)
    Debug.Print "H5|" & CStr(b) & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "H6|" & D(IIf(True, Null, 2)) & "|" & CStr(Err.Number)

    Err.Clear
    Select Case 2
    Case 1
        Debug.Print "S1|1|" & CStr(Err.Number)
    Case 2
        Debug.Print "S1|2|" & CStr(Err.Number)
    Case Else
        Debug.Print "S1|E|" & CStr(Err.Number)
    End Select

    Err.Clear
    Debug.Print "S2|" & IIf(True, "a", "b") & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "S3|" & D(IIf(False, 1, 2)) & "|" & CStr(Err.Number)
    Err.Clear
    Debug.Print "S4|" & D(IIf(1, 10, 20)) & "|" & CStr(Err.Number)

    Err.Clear
    Select Case "b"
    Case "a", "b"
        Debug.Print "S5|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "S5|miss|" & CStr(Err.Number)
    End Select

    Err.Clear
    Select Case "z"
    Case "a", "b"
        Debug.Print "S6|hit|" & CStr(Err.Number)
    Case Else
        Debug.Print "S6|miss|" & CStr(Err.Number)
    End Select
End Sub
