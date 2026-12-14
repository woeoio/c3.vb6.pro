Attribute VB_Name = "B715Use"
Option Explicit

Public Sub Main()
    Load X715Form
    X715Form.RunTest
    Unload X715Form
    Debug.Print "B715-DONE"
End Sub