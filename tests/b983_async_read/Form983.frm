VERSION 5.00
Begin VB.Form Form983 
   Caption         =   "B983AsyncRead"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition =   3
   Begin B983AsyncRead.UcAsyncProbe ucAsyncProbe1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   600
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   4000
      Left            =   1800
      Top             =   120
   End
End
Attribute VB_Name = "Form983"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_StartOk As Boolean
Private m_Failed As Boolean

Private Sub Form_Load()
    Debug.Print "B983-START"
    Timer1.Interval = 4000
    Timer1.Enabled = True
    ucAsyncProbe1.StartFail
End Sub

Private Sub ucAsyncProbe1_Failed()
    m_Failed = True
    m_StartOk = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    If m_StartOk Then
        m_StartOk = False
        Timer1.Interval = 3000
        Timer1.Enabled = True
        ucAsyncProbe1.StartOk App.Path & "\probe.gif"
    ElseIf m_Failed Then
        Debug.Print "B983-OK-MISSING"
        Debug.Print "B983-DUP-COMPLETE-COUNT=" & CStr(ucAsyncProbe1.FailDupCount())
        Debug.Print "B983-DONE"
        Unload Me
    Else
        Debug.Print "B983-TIMEOUT"
        Unload Me
    End If
End Sub

Private Sub ucAsyncProbe1_Succeeded()
    Debug.Print "B983-DUP-COMPLETE-COUNT=" & CStr(ucAsyncProbe1.FailDupCount())
    Debug.Print "B983-DONE"
    Unload Me
End Sub