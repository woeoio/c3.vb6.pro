VERSION 5.00
Begin VB.Form Form843 
   Caption         =   "B843"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B843.Uc843 Uc1 
      Height          =   480
      Left            =   120
      Top             =   120
      Width           =   480
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1200
      Top             =   720
   End
End
Attribute VB_Name = "Form843"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Me.Uc1.Visible = False
    Form843.Uc1.Visible = True
    Me.Uc1.Enabled = False
    Form843.Uc1.Enabled = True
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Debug.Print "B843-VIS=" & CStr(Uc1.Visible)
    Debug.Print "B843-EN=" & CStr(Uc1.Enabled)
    Unload Me
End Sub
