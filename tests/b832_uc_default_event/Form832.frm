VERSION 5.00
Begin VB.Form Form832 
   Caption         =   "B832"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B832.Uc832 Uc8321 
      Height          =   420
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
Attribute VB_Name = "Form832"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_Hits As Long

Private Sub Uc8321_Ping()
    m_Hits = m_Hits + 1
End Sub

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Uc8321.RaisePing
    Debug.Print "B832-HITS=" & CStr(m_Hits)
    Unload Me
End Sub
