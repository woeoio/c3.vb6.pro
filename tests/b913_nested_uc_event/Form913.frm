VERSION 5.00
Begin VB.Form Form913 
   Caption         =   "B913"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3000
   StartUpPosition    =   3
   Begin VB.Frame Frame1 
      Caption         =   "Container"
      Height          =   1200
      Left            =   120
      Top             =   120
      Width           =   2400
      Begin B913.Uc913 Uc9131 
         Height          =   420
         Left            =   240
         Top             =   360
         Width           =   900
      End
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   2520
      Top             =   120
   End
End
Attribute VB_Name = "Form913"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Nested UserControl inside a container: the controller handler belongs to the Form
' (VB6 rule), so the prelude must wire it too. Before fix the sink/thunk were only
' emitted for top-level form children, so Uc9131_Ping never fired (HITS=0).
Private m_Hits As Long

Private Sub Uc9131_Ping()
    m_Hits = m_Hits + 1
End Sub

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Uc9131.RaisePing
    Debug.Print "B913-HITS=" & CStr(m_Hits)
    Unload Me
End Sub