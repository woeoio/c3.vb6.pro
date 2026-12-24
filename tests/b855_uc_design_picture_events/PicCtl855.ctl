VERSION 5.00
Begin VB.UserControl PicCtl855 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   630
   Begin VB.PictureBox picMain 
      Height          =   300
      Left            =   0
      Top             =   0
      Width           =   630
   End
End
Attribute VB_Name = "PicCtl855"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements iSubclass

Public Event Clicked()

Private mSink As CSink855

Private Sub UserControl_Initialize()
    Set mSink = New CSink855
    mSink.Bind Me
End Sub

Private Sub picMain_Click()
    RaiseEvent Clicked
End Sub

Private Sub picMain_DblClick()
    RaiseEvent Clicked
End Sub

Private Sub picMain_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Debug.Print "B855-MOUSEDOWN"
End Sub

Private Sub picMain_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Debug.Print "B855-MOUSEMOVE"
End Sub

Private Sub picMain_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Debug.Print "B855-MOUSEUP"
End Sub

Private Sub iSubclass_After(ByVal lReturn As Long, ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long)
    Debug.Print "B855-AFTER"
End Sub

Private Sub iSubclass_Before(bHandled As Boolean, lReturn As Long, hWnd As Long, uMsg As Long, wParam As Long, lParam As Long)
    Debug.Print "B855-BEFORE"
End Sub