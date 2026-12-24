VERSION 5.00
Begin VB.Form Form836 
   Caption         =   "B836"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   3000
   StartUpPosition    =   3
   Begin B836.Uc836 Uc1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
   Begin B836.Uc836 Uc2 
      Height          =   600
      Left            =   1560
      Top             =   120
      Width           =   1200
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   2640
      Top             =   720
   End
End
Attribute VB_Name = "Form836"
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
    Debug.Print "B836-BORDER=" & Uc1.BorderState() & ":" & Uc2.BorderState()
    Debug.Print "B836-TXTVIS=" & CStr(Uc1.TxtVisible()) & ":" & CStr(Uc2.TxtVisible())
    Debug.Print "B836-TXTSTATE=" & Uc1.TxtState()
    Uc1.MyId = 1
    Uc2.MyId = 2
    Uc1.MyFore = RGB(255, 0, 0)
    Uc2.MyFore = RGB(0, 0, 255)
    Uc1.Report
    Uc2.Report
    Unload Me
End Sub
