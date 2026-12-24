Attribute VB_Name = "ModB877B"
Option Explicit

Public Sub FillNodes()
    ReDim node(0 To 2)
    node(0).x = 11
    node(0).y = 110
    node(1).x = 22
    node(1).y = 220
    node(2).x = 33
    node(2).y = 330
End Sub

Public Sub ShrinkNodes()
    ReDim Preserve node(0 To 1)
End Sub