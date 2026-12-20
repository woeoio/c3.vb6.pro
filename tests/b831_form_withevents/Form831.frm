VERSION 5.00
Begin VB.Form Form831 
   Caption         =   "B831"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   600
   ScaleWidth      =   900
   StartUpPosition    =   3
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   600
      Top             =   120
   End
End
Attribute VB_Name = "Form831"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents Ev As Form831Src
Private m_Hits As Long

Private Sub Ev_Ping()
    m_Hits = m_Hits + 1
End Sub

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Set Ev = New Form831Src
    Debug.Print "B831-SET=" & CStr(Not (Ev Is Nothing))
    Ev.Fire
    Debug.Print "B831-HITS=" & CStr(m_Hits)
    Set Ev = Nothing
    Unload Me
    End
End Sub

