VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B625Bag"
Option Explicit

Private m_Col As New Collection

Public Sub Add(ByVal v As Object)
    m_Col.Add v
End Sub

Public Property Get Count() As Long
    Count = m_Col.Count
End Property

' ????????? **Variant**???????? ? VBMAN ? Dictionary.Item ???
Public Property Get Item(ByVal k As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    Set Item = m_Col(k)
End Property