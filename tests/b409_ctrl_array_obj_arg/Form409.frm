VERSION 5.00
Begin VB.Form Form409 
   Caption         =   "b409"
   ClientHeight    =   2000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   3000
   Begin b409.Uc409 Uc4091 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "Form409"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SendMessageA Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Sub Form_Load()
    Debug.Print "B409-GET=" & Uc4091.TestGet()
    Debug.Print "B409-FULL=" & Uc4091.TestGetFull()
    Uc4091.TriggerMove
    ' Extender WM_MOUSEMOVE on the UC host must not call the custom-event handler
    ' vb6_frm409_Uc4091_MouseMove with pointer ABI; before fix this crashed here.
    SendMessageA Uc4091.hwnd, &H200, 0, 0
    Debug.Print "B409-HOSTMM-OK"
End Sub

Private Sub Uc4091_MouseMove(EditIndex As Integer, X As Single, Y As Single, MoveDownText As String)
    Debug.Print "B409-MM=" & MoveDownText
End Sub