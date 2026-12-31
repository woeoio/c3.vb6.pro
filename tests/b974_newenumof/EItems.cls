VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private m_items(1 To 16) As Object
Private m_count As Long

Public Property Get Count() As Long
    Count = m_count
End Property

Public Property Get Item(ByVal Index As Variant) As Object
Attribute Item.VB_UserMemId = 0
    Set Item = m_items(CLng(Index))
End Property

Public Sub Add(ByVal v As Object)
    m_count = m_count + 1
    Set m_items(m_count) = v
End Sub

Public Function NewEnum() As IEnumVARIANT
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = NewEnumOf(Me)
End Function