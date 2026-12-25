Attribute VB_Name = "Mod920"
Option Explicit

Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function GetCapture Lib "user32" () As LongPtr
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202

Public g_PrivFocus As Long

Public Sub NotePrivFocus()
    g_PrivFocus = g_PrivFocus + 1
End Sub

Public Sub Main()
    Load Form920
    Form920.Show
    DoEvents

    Dim hp As LongPtr
    hp = Form920.UcPriv1.HostHwnd()
    Debug.Print "B920-HWND=" & CStr(hp <> 0)

    ' ??? WindowProc ????? UC: ???? (??????, ????????????????)
    ' ??? SetCapture????????
    SendMessageLong hp, WM_LBUTTONDOWN, 0, 0
    Debug.Print "B920-PRIV-NOCAP=" & CStr(GetCapture() = 0)
    SendMessageLong hp, WM_LBUTTONUP, 0, 0
    Debug.Print "B920-PRIV-NOFOCUS=" & CStr(g_PrivFocus = 0)

    Debug.Print "B920-DONE"
    Unload Form920
    End
End Sub