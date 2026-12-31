VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private m_coll As Collection

Private Sub Class_Initialize()
    Set m_coll = New Collection
End Sub

Public Property Get Count() As Long
    Count = m_coll.Count
End Property

Public Property Get Item(ByVal Index As Variant) As Object
Attribute Item.VB_UserMemId = 0
    Set Item = m_coll.Item(Index)
End Property

Public Sub Add(ByVal v As Object)
    m_coll.Add v
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = m_coll.[_NewEnum]
End Function
