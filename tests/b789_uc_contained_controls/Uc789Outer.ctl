VERSION 5.00
Begin VB.UserControl Uc789Outer 
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   Begin B789.Uc789Inner Inner1 
      Height          =   900
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "Uc789Outer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' The outer UC hosts the inner one and asks a plain .cls (Cls789) to walk the inner
' control's ContainedControls -- the exact shape of ComCtlsDemo's CbrBand.Child:
'   For Each ControlEnum In ShadowCoolBar.ContainedControls
' where ShadowCoolBar is a function returning the CoolBar class type. The UC method
' prologue pushes THIS instance as vb6_ucCurrent, so a singleton that falls back to
' vb6_ucCurrent enumerates the OUTER window (1 child = Inner1) instead of the inner
' control's own two contained controls.
Public Function InnerCount() As Long
    Dim k As New Cls789
    Set k.Target = Inner1
    InnerCount = k.CountOf
End Function

Public Function InnerOwnCount() As Long
    InnerOwnCount = Inner1.OwnCount()
End Function
