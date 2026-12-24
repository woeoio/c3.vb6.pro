VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements ICur

Private m_n As Long

Public Function Count() As Long
    Count = m_n
End Function

' cur arrives as the caller's 8-byte scaled CY via the v6t boundary adapter
' (blade-461); the VB body sees the usual C3 double-modeled Currency.
Private Sub ICur_M3(ByVal a As Long, ByRef cur As Currency)
    cur = cur + a * 1@
    m_n = m_n + 1
End Sub

Private Sub ICur_M4(ByVal cin As Currency, ByRef cout As Currency)
    cout = cin + cout
    m_n = m_n + 1
End Sub
