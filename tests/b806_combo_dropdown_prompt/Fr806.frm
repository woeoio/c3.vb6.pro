VERSION 5.00
Begin VB.Form Fr806 
   Caption         =   "B806"
   ClientHeight    =   2400
   ClientWidth     =   3600
   Begin Uc806.Uc806 Uc8061 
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
Attribute VB_Name = "Fr806"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Blade 392 (b806) driver: dynamic VB.ComboBox must show its default prompt text.
' Needles emitted as one key=value line for run_tests.ps1 to pin.

Private Sub Form_Load()
    Dim r As String
    Uc8061.Set806
    r = "B806-TXT=" & Uc8061.TxtViaProp806()
    r = r & " B806-EDIT=" & CStr(Uc8061.HasEdit806())
    r = r & " B806-DONE"
    Debug.Print r
    Unload Me
End Sub
