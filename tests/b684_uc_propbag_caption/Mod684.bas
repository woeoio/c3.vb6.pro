Attribute VB_Name = "Mod684"
Option Explicit

Sub Main()
    X684Form.Show
    Debug.Print "B684-AMP=" & CStr(X684Form.Cap1.AmpPos)
    Unload X684Form
    Debug.Print "B684-DONE"
End Sub
