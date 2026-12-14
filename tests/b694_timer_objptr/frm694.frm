VERSION 5.00
Begin VB.Form frm694 
   Caption         =   "B694 Timer Owner"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3000
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrWatch 
      Interval        =   3000
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frm694"
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Mod694.StartTest Me.hWnd
End Sub

Private Sub tmrWatch_Timer()
    Debug.Print "B694-TIMEOUT"
    Unload Me
End Sub
