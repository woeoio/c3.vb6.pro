VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B314DefS"
Option Explicit
Private mVal As String

Private Sub Class_Initialize()
    mVal = "DEF"
End Sub

Public Property Get Val() As String
Attribute Val.VB_UserMemId = 0
    Val = mVal
End Property
