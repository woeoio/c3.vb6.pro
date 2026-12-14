VERSION 5.00
Begin VB.UserControl B650Uc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B650Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function CheckIt() As Boolean
    ' 零实参 + 值上下文（与 pdAccelerator.ctl:455 的
    ' `If (m_InFireTimerNow Or (Not CanIRaiseAnAcceleratorEvent))` 同形）。
    CheckIt = (Not CanRaise)
End Function

Private Function CanRaise(Optional ByVal ignoreTimer As Boolean = False) As Boolean
    CanRaise = Not ignoreTimer
End Function
