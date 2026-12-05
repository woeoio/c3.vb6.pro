Attribute VB_Name = "B659Use"
Option Explicit

Public Sub Main()
    Load X659Form
    X659Form.RunTest
    Unload X659Form
    Debug.Print "B659-DONE"
End Sub
