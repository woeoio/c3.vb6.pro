Attribute VB_Name = "ModProps945"
Option Explicit

Private m_val As Long

Public Property Let SortColumn(ByVal v As Long)
    m_val = v
End Property

Public Property Get SortColumn() As Long
    SortColumn = m_val
End Property