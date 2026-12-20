VERSION 5.00
Begin VB.Form FormB823 
   Caption         =   "FormB823"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   Begin VB.Label lbl 
      Caption         =   "500"
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "FormB823"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    On Error Resume Next
    Clipboard.Clear
    Clipboard.SetText Val(lbl.Caption)
End Sub
