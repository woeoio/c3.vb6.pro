VERSION 5.00
Begin VB.Form Fr805 
   Caption         =   "B805"
   ClientHeight    =   2400
   ClientWidth     =   3600
   Begin Uc805.Uc805 Uc8051 
      Height          =   900
      Left            =   240
      Top             =   240
      Width           =   2400
      _Version        =   393216
      _ExtentX        =   4233
      _ExtentY        =   1588
      _StockProps     =   79
   End
End
Attribute VB_Name = "Fr805"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Blade 390 (b805) driver: checkbox items in the combo dropdown mirror.
' Deterministic: the row click is the very WM_LBUTTONDOWN/WM_LBUTTONUP the ComboLBox relay sends,
' so no real mouse / cursor position is involved.

Private Sub Form_Load()
    Dim r As String
    Uc8051.Open805
    r = "B805-OPEN=" & CStr(Uc8051.MirrorVisible805())
    r = r & " B805-OD=" & CStr(Uc8051.OwnerDraw805())
    ' tick row 2
    Uc8051.ClickRow805 1
    r = r & " B805-C1=" & CStr(Uc8051.Selected805(1))
    r = r & " B805-C0=" & CStr(Uc8051.Selected805(0))
    ' tick it again -> clears
    Uc8051.ClickRow805 1
    r = r & " B805-U1=" & CStr(Uc8051.Selected805(1))
    ' tick row 3 -> independent from row 2
    Uc8051.ClickRow805 2
    r = r & " B805-C2=" & CStr(Uc8051.Selected805(2))
    ' the list must stay open through all of that
    r = r & " B805-STILL=" & CStr(Uc8051.MirrorVisible805())
    r = r & " B805-DONE"
    Debug.Print r
    Unload Me
End Sub
