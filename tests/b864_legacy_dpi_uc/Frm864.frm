VERSION 5.00
Begin VB.Form Frm864 
   Caption         =   "B864"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   Begin B864.Uc864 Uc8641 
      Height          =   750
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "Frm864"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageW" _
    (ByVal hWnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Sub Form_Load()
    Debug.Print "B864-DPI-PPI=" & CStr(GetDeviceCaps(GetDC(0), 88))
    Load FrmLazy864
    ' 隐藏态收到 WA_ACTIVE 不能跑 Form_Activate (C3 闸门); VB6 隐藏窗体不激活。
    SendMessage FrmLazy864.hwnd, &H6, 1, 0
    Debug.Print "B864-HIDDEN-ACT=" & CStr(actCount)
    FrmLazy864.Show
    DoEvents
    Debug.Print "B864-SHOWN-ACT=" & CStr(IIf(actCount > 0, 1, 0))
    Unload FrmLazy864
    Debug.Print "B864-DONE"
    Unload Me
End Sub