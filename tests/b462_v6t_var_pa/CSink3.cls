VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CSink3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements I3
Private mS As String
Private mN As Long
Public Function Snapshot() As String
    Snapshot = mS & "|" & mN
End Function
Private Sub I3_VByRef(ByRef v As Variant)
    v = "WROTE"
End Sub
Private Sub I3_VByVal(ByVal v As Variant)
    mS = "V" & CStr(v)
End Sub
Private Sub I3_PA(ParamArray a())
    mN = a(0) + UBound(a)
End Sub