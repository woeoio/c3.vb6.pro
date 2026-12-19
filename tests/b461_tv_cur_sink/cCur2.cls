VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCur2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements IFakeCur

' blade-461: typelib-sink stubs for CY members. Bodies see the C3 double-modeled
' Currency; the stub boundary folds raw int64 (VB6 native CY) in and back out.
Private m_amt As Currency
Private m_s As String
Private m_n As Long

Public Sub SetAmt(ByVal v As Currency)
    m_amt = v
End Sub

Private Sub IFakeCur_M3(ByVal a As Long, ByRef cur As Currency)
    cur = cur + a * 1@
End Sub

Private Property Get IFakeCur_Amt() As Currency
    IFakeCur_Amt = m_amt
End Property

Private Sub IFakeCur_S4(ByVal cin As Currency, ByRef cout As Currency)
    cout = cin + cout
End Sub
Public Function Snapshot() As String
    Snapshot = m_s & "|" & m_n
End Function

Private Sub IFakeCur_VR(ByRef v As Variant)
    v = "VRX"
End Sub

Private Sub IFakeCur_VB(ByVal v As Variant)
    m_s = CStr(v)
End Sub

Private Sub IFakeCur_PA(ByVal n As Long, ParamArray args())
    m_n = n + UBound(args)
End Sub