VERSION 5.00
Begin VB.Form Form841 
   Caption         =   "B841"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B841.Uc841 Uc1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   900
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1320
      Top             =   120
   End
End
Attribute VB_Name = "Form841"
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
    Uc1.ShowPic 0
    Uc1.ShowPic 1
    Unload Me
End Sub
