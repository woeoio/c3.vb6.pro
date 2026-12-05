VERSION 5.00
Begin VB.Form XCountForm 
   Caption         =   "XCountForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btn 
      Caption         =   "A"
      Height          =   375
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton btn 
      Caption         =   "B"
      Height          =   375
      Index           =   1
      Left            =   120
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton btn 
      Caption         =   "C"
      Height          =   375
      Index           =   2
      Left            =   120
      Top             =   1080
      Width           =   1215
   End
End
Attribute VB_Name = "XCountForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btn_Click(Index As Integer)
    Debug.Print "click=" & Index
End Sub
