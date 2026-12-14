Attribute VB_Name = "Mod789"
Option Explicit

Sub Main()
    Dim n As Long
    XF789.Show
    n = XF789.Run789()
    Debug.Print "B789-INNER=" & CStr(n)
    Debug.Print "B789-OWN=" & CStr(XF789.RunOwn789())
    Debug.Print "B789-DONE"
    Unload XF789
End Sub
