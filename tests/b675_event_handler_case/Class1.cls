Attribute VB_Name = "Class1"
Option Explicit

Public Event Ev(ByVal x As Long)

Public Sub Fire(ByVal x As Long)
    RaiseEvent Ev(x)
End Sub
