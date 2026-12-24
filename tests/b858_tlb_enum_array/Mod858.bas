Attribute VB_Name = "Mod858"
Option Explicit

Sub Main()
    Dim c As C858
    Set c = New C858
    c.AddMsg WinSubHook.ALL_MESSAGES, WinSubHook.MSG_BEFORE
    Debug.Print CStr(c.HasMsg(WinSubHook.ALL_MESSAGES))
End Sub