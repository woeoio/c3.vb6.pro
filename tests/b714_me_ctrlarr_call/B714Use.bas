Attribute VB_Name = "B714Use"
Option Explicit

Public Sub Main()
    Load X714Form
    X714Form.RunTest
    Unload X714Form
    Debug.Print "B714-DONE"
End Sub

