Attribute VB_Name = "mod901"
Option Explicit

Public Sub Main()
    Dim g As New FilgraphManager
    Set g = New FilgraphManager
    Debug.Print "B901-NEW=" & (Not (g Is Nothing))
    On Error Resume Next
    g.Stop
    Debug.Print "B901-STOP-ERR=" & Err.Number
    On Error GoTo 0
    Debug.Print "B901-DONE"
End Sub