VERSION 5.00
Begin VB.UserControl TmC 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "TmC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 #305 第四百十刀 活靶：UC 自己 SetTimer，消息由"被 subclass 的窗口过程"接住后
' 按名回调到本控件的 zSubclass_Proc（McListBox 就是这种形态：WM_TIMER -> ReDrawList）。
' 我方当前不转发 => 计数恒 0 => 宿主列表永远不刷新（McListBox 列表空白的最后一环）。


Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long

Public Sub zSubclass_Proc(ByVal bBefore As Boolean, ByRef bHandled As Boolean, ByRef lReturn As Long, ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long)
    If uMsg = &H113 Then
        gMsgCount = gMsgCount + 1
        bHandled = True
    End If
End Sub

Private Sub UserControl_Initialize()
    Call SetTimer(hWnd, 1, 50, 0)
End Sub
