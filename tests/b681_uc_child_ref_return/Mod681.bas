Attribute VB_Name = "Mod681"
Option Explicit
Sub Main()
    X681Form.Show
    Dim d As RetDd
    Set d = X681Form.Host1.GetRef
    If d Is Nothing Then
        Debug.Print "B681=Nothing"
    Else
        Debug.Print "B681=" & CStr(d.Mark)
    End If
    Unload X681Form
    Debug.Print "B681-DONE"
End Sub
