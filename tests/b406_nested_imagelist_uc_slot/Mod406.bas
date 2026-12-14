Attribute VB_Name = "Mod406"
Option Explicit

Sub Main()
    Form406.Show
    Debug.Print "B406-STATE=" & Form406.MyImageList1.State
    Debug.Print "B406-OK"
    Unload Form406
    Debug.Print "B406-DONE"
End Sub
