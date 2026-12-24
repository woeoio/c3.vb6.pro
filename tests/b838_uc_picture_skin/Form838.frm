VERSION 5.00
Begin VB.Form Form838 
   Caption         =   "B838"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B838.Uc838 Uc1 
      Height          =   480
      Left            =   120
      Skin            =   "Form838.frx":0100
      Top             =   120
      Width           =   480
   End
   Begin VB.Image ImgSrc 
      Height          =   480
      Left            =   1080
      Picture         =   "Form838.frx":0000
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
Attribute VB_Name = "Form838"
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
    Debug.Print "B838-DESIGN=" & Uc1.HasSkin()
    Uc1.Report
    Set Uc1.Skin = ImgSrc
    Debug.Print "B838-AFTERSET=" & Uc1.HasSkin()
    Uc1.Report
    Set Uc1.Skin = Nothing
    Unload Me
End Sub
