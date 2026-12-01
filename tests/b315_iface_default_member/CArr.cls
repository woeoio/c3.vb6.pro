VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CArr"
Option Explicit
Private mData(1 To 3) As Long

Private Sub Class_Initialize()
    mData(1) = 10
    mData(2) = 20
    mData(3) = 30
End Sub

Public Property Get Item(ByVal i As Long) As Long
Attribute Item.VB_UserMemId = 0
    Item = mData(i)
End Property
