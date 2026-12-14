Attribute VB_Name = "B716Use"
Option Explicit

Public Sub Main()
    Load X716Form
    X716Form.RunTest
    Unload X716Form
    Debug.Print "B716-DONE"
End Sub