Attribute VB_Name = "B705Use"
Option Explicit

Public Sub Main()
    Load X705Form
    X705Form.RunTest
    Unload X705Form
    Debug.Print "B705-DONE"
End Sub
