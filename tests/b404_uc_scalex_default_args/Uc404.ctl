VERSION 5.00
Begin VB.UserControl Uc404 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc404"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百四刀): the bare single-arg ScaleX/ScaleY shape from
' McListBox.ctl:2198/2199 (`picWidth = ScaleX(mPicture.Width)`). VB6 ScaleX(length,
' [scaleFrom], [scaleTo]) allows omitting the two scale-mode args; the RTL macro
' vb6_UserControl_ScaleX/Y is 3-param, so before the call-site padding fix this emitted
' a 1-arg macro invocation -> C4003 (too few arguments) + C2059 -> compile FAIL.
' The values are DPI-dependent, so the needle asserts only that the calls compiled & ran
' (prefix "B404-SX=" / "B404-SY="), not a specific number.
Private Sub UserControl_Initialize()
    Dim w As Long
    Dim h As Long
    Dim w2 As Long
    w = ScaleX(240)          ' one arg -> pad from=1,to=3
    h = ScaleY(240)
    w2 = ScaleX(240, 3)      ' two args -> pad to=3
    Debug.Print "B404-SX=" & w
    Debug.Print "B404-SY=" & h
    Debug.Print "B404-SX2=" & w2
End Sub
