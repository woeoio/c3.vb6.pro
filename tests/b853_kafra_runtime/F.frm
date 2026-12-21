VERSION 5.00
Begin VB.Form F 
   Caption         =   "F"
   ClientHeight    =   3000
   ClientWidth     =   4000
End
Attribute VB_Name = "F"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Implements WinSubHook.iSubclass

Private Sub Form_Load()
    HookIt Me
    SetPos Me
End Sub

Private Sub Form_Activate()
    Debug.Print "activated"
End Sub

Private Sub iSubclass_After(lReturn As Long, ByVal hWnd As Long, ByVal uMsg As WinSubHook.eMsg, ByVal wParam As Long, ByVal lParam As Long)
End Sub

Private Sub iSubclass_Before(bHandled As Boolean, lReturn As Long, hWnd As Long, uMsg As WinSubHook.eMsg, wParam As Long, lParam As Long)
End Sub