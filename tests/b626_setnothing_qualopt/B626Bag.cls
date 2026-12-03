VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B626Bag"
Option Explicit

Private m_Sets As Long
Private m_V As Variant

Public Property Get Sets() As Long
    Sets = m_Sets
End Property

Public Property Get Item(ByVal k As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    Set Item = m_V
End Property

' K383 (1): `Set bag(k) = Nothing` must land on this accessor instead of
' taking the address of the temporary returned by the Get.
Public Property Set Item(ByVal k As Variant, ByVal v As Variant)
    m_Sets = m_Sets + 1
    Set m_V = v
End Property