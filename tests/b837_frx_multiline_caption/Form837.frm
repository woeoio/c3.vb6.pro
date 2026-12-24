VERSION 5.00
Begin VB.Form Form837 
   Caption         =   "B837"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition    =   3
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   $"Form837.frx":0000
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1800
      Top             =   120
   End
End
Attribute VB_Name = "Form837"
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
    Debug.Print "B837-LEN=" & CStr(Len(Label1.Caption))
    Debug.Print "B837-TALL=" & CStr(Label1.Height > 300)
    Unload Me
End Sub
