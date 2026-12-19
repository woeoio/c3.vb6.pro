VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "C4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements I4
Private Sub I4_VByRef(ByRef v As Variant)
    v = "WROTE"
End Sub
Private Sub I4_VByVal(ByVal v As Variant)
    mod462b.gS = "VB=" & CStr(v)
End Sub
Private Sub I4_PA(ParamArray a())
    mod462b.gP = CStr(a(0)) & "/" & CStr(UBound(a)) & "/" & CStr(a(2))
End Sub
