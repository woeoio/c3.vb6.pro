Attribute VB_Name = "Mod815"
Option Explicit
Public gMsgCount As Long
Sub Main()
    Dim i As Long
    TmHost.Show
    For i = 1 To 40
        DoEvents
        Sleep 20
    Next i
    Debug.Print "B815-COUNT=" & gMsgCount
    If gMsgCount >= 1 Then
        Debug.Print "B815-OK=1"
    Else
        Debug.Print "B815-OK=0"
    End If
    Debug.Print "B815-DONE"
    Unload TmHost
    End
End Sub
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
