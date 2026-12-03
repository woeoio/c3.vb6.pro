VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B314Def"
Option Explicit
Private mVal As Long

Private Sub Class_Initialize()
    mVal = 42
End Sub

Public Property Get Val() As Long
Attribute Val.VB_UserMemId = 0
    Val = mVal
End Property
