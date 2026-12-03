VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CFoo"
Option Explicit
Implements IFoo
Private mName As String

Private Sub Class_Initialize()
    mName = "CFoo"
End Sub

Private Property Get IFoo_Item(ByVal i As Long) As Long
    IFoo_Item = i * 10
End Property

Private Property Get IFoo_Name() As String
    IFoo_Name = mName
End Property
