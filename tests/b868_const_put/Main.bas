Attribute VB_Name = "Main"
Option Explicit

Private Const SIG As Long = &H65646F6E
Private Const VER As Long = 5

Sub Main()
    Dim f As Integer
    Dim fileName As String
    Dim a As Long
    Dim b As Long
    fileName = App.Path & "\b868_put.bin"
    f = FreeFile
    Open fileName For Binary As #f
    Put #f, , SIG
    Put #f, , VER
    Close #f
    f = FreeFile
    Open fileName For Binary As #f
    Get #f, , a
    Get #f, , b
    Close #f
    Kill fileName
    Debug.Print "B868-A=" & CStr(a) & "|B=" & CStr(b)
    Debug.Print "B868-DONE"
End Sub