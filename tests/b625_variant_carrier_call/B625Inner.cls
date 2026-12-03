VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B625Inner"
Option Explicit

Public Name As String

Public Sub Remove(ByVal v As Variant)
    Name = Name & "|" & CStr(v)
End Sub

' ?? Variant ???? VBMAN ? Dictionary.Keys ????? For Each ?????
Public Function Keys() As Variant
    Dim r() As Variant
    ReDim r(0 To 1)
    r(0) = Name
    r(1) = "k2"
    Keys = r
End Function