VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls789"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Typed reference to a UserControl class (same as ComCtlsDemo's CbrBand.ShadowCoolBar
' returning CoolBar) -- this is what makes the ContainedControls call EARLY-BOUND:
' vb6_Uc789Inner_prop_get_ContainedControls((void*)me->Target), a direct C call that
' never pushes vb6_ucCurrent. The collection must therefore come from Target itself.
Public Target As Uc789Inner

Public Function CountOf() As Long
    Dim n As Long
    Dim c As Object
    For Each c In Target.ContainedControls
        n = n + 1
    Next c
    CountOf = n
End Function
