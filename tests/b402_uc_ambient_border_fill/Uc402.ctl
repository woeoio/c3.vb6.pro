VERSION 5.00
Begin VB.UserControl Uc402 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc402"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百二刀): the exact host-pseudo members McListBox Hybrid's
' McListBox.ctl writes/reads on the UserControl object — `UserControl.BorderStyle = …` and
' `UserControl.FillColor = …` (plus a read-back of FillColor, mirroring :2315). Before the fix
' these emitted bare `vb6_UserControl_BorderStyle` / `vb6_UserControl_FillColor` with no RTL
' global -> C2065 (compile fails). After adding the kHostPseudoRows + extern int32_t + defs, they
' compile and the values round-trip, printed here as deterministic needles.
Private Sub UserControl_Initialize()
    UserControl.BorderStyle = 1
    UserControl.FillColor = &HFF0000
    Dim b As Long
    Dim c As Long
    b = UserControl.BorderStyle
    c = UserControl.FillColor
    Debug.Print "B402-BS=" & b
    Debug.Print "B402-FC=" & c
End Sub
