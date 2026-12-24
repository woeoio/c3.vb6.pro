VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'None
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ICur"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' blade-461 probe interface: ByRef Currency slots, exercised from an external
' raw vtable caller through the VB6 combinator table (v6t shadow).
Public Sub M3(ByVal a As Long, ByRef cur As Currency)
End Sub

Public Sub M4(ByVal cin As Currency, ByRef cout As Currency)
End Sub
