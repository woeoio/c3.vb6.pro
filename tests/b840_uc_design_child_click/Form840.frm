VERSION 5.00
Begin VB.Form Form840 
   Caption         =   "B840"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B840.UcOuter Outer1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   900
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   250
      Left            =   1320
      Top             =   120
   End
End
Attribute VB_Name = "Form840"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim ih As LongPtr
    ih = Outer1.InnerHwnd()
    SendMessageW ih, &H201, 1, (5 + 5 * 65536)
    SendMessageW ih, &H202, 0, (5 + 5 * 65536)
    Debug.Print "B840-HITS=" & CStr(Outer1.InnerHits())
    Unload Me
End Sub
