Attribute VB_Name = "mod903"
Option Explicit

Public Type Box903
    Value As Long
End Type

Private Sub SetValue(ByRef v As Long)
    v = 123
End Sub

Private Sub PatchBox(b As Box903)
    SetValue b.Value
End Sub

Public Sub Main()
    Dim b As Box903
    PatchBox b
    Debug.Print "B903-VALUE=" & b.Value
    Debug.Print "B903-DONE"
End Sub