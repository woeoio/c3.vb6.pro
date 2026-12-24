VERSION 5.00
Begin VB.Form Form842 
   Caption         =   "B842"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B842.Uc842 Uc1 
      Height          =   480
      Left            =   120
      Top             =   120
      Width           =   480
   End
   Begin VB.Image imgSrc 
      Height          =   480
      Index           =   0
      Left            =   1080
      Picture         =   "Form842.frx":0000
      Top             =   120
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Image imgSrc 
      Height          =   480
      Index           =   1
      Left            =   1080
      Picture         =   "Form842.frx":0100
      Top             =   120
      Visible         =   0   'False
      Width           =   480
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1200
      Top             =   720
   End
End
Attribute VB_Name = "Form842"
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
    Dim i As Control
    For Each i In Me.Controls
        If TypeName(i) = "Uc842" Then
            Set i.Picture = Me.imgSrc(0)
        End If
    Next i
    Debug.Print "B842-SET=OK"
    Debug.Print "B842-HAS=" & Uc1.HasPic()
    Uc1.Report
    Unload Me
End Sub