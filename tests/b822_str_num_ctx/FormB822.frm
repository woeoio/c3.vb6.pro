VERSION 5.00
Begin VB.Form FormB822 
   Caption         =   "FormB822"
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
Attribute VB_Name = "FormB822"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim d As Double
    d = lbl / 100
    Debug.Print lbl / 200
End Sub
