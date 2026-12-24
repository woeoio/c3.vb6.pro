VERSION 5.00
Begin VB.Form Form829 
   Caption         =   "B829"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition =   3
   Begin VB.Timer Timer1 
      Enabled         =   0
      Interval        =   200
      Left            =   1320
      Top             =   120
   End
   Begin B829.Uc829 Uc8291 
      Height          =   420
      Left            =   120
      Top             =   120
      Width           =   1020
   End
End
Attribute VB_Name = "Form829"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Uc8291.RunChecks
    Unload Me
End Sub