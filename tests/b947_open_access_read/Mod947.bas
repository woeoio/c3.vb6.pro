Attribute VB_Name = "Mod947"
Option Explicit

Public Sub Main()
    Dim p As String
    Dim n As Integer
    Dim buf() As Byte

    ' b947: Open ... For Binary Access Read must open an existing ReadOnly file.
    ' Old RTL ignored Access and used r+b -> w+b, so ReadOnly files failed with error 53
    ' (Grosse Icons OKShield.ico / Search.ico).
    p = App.Path & "\b947_ro.tmp"
    On Error Resume Next
    SetAttr p, vbNormal
    Err.Clear

    n = FreeFile
    Open p For Output As #n
    Print #n, "B947-RO"
    Close #n
    SetAttr p, vbReadOnly

    n = FreeFile
    Err.Clear
    Open p For Binary Access Read As #n
    If Err.Number <> 0 Then
        Debug.Print "B947-OPEN=0 ERR=" & CStr(Err.Number)
        Err.Clear
        SetAttr p, vbNormal
        Kill p
        Exit Sub
    End If

    ReDim buf(0 To LOF(n) - 1)
    Get #n, 1, buf
    Close #n

    Debug.Print "B947-OPEN=1"
    Debug.Print "B947-SIZE=" & CStr(UBound(buf) - LBound(buf) + 1)
    Debug.Print "B947-FIRST=" & CStr(CLng(buf(0)))

    SetAttr p, vbNormal
    Kill p
    Debug.Print "B947-DONE"
End Sub