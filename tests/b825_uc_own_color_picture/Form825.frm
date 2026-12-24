VERSION 5.00
Begin VB.Form Form825 
   Caption         =   "B825"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   1800
   StartUpPosition =   3
   Begin B825.Uc825 Uc8251 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   900
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   1200
      Top            =   120
   End
End
Attribute VB_Name = "Form825"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Timer1.Enabled = True
    Dim c As Control
    Set c = Uc8251
    Set c.Picture = LoadPicture("")
    Debug.Print "B825-PIC=" & Uc8251.PicState()
    Set c.Picture = Nothing
    Debug.Print "B825-PICCLR=" & Uc8251.PicState()
    Set c.Picture = LoadPicture("")
    c.BackColor = RGB(1, 2, 3)
    c.ForeColor = RGB(255, 0, 0)
    Debug.Print "B825-OWN=" & Uc8251.ColorState()
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Unload Me
End Sub