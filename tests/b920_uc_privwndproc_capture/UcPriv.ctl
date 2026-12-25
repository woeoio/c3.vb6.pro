VERSION 5.00
Begin VB.UserControl UcPriv 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "UcPriv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b920: vkUserControlsXP ?????? UC ????? ?? ??? WindowProc,
' ? RTL ? WM_LBUTTONDOWN ??? (? Click ???????????) ????
' SetCapture; ?????????? SendMessage ????????????/??????
Public Function WindowProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    WindowProc = 0
End Function

Public Function HostHwnd() As LongPtr
    HostHwnd = UserControl.hWnd
End Function

Private Sub UserControl_GotFocus()
    Mod920.NotePrivFocus
End Sub