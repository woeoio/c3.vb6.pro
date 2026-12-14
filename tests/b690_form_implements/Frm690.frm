VERSION 5.00
Begin VB.Form Frm690 
   Caption         =   "Frm690"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "Frm690"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Implements ISubclass

' 账 §56.69: 窗体 Implements 接口 —— `Me` 作 `As I` 实参时必须是真正的接口指针,
' 不能是窗体 HWND (PD Startup_Splash.frm:267 的 `StartSubclassing Me.hWnd, Me` 形状)。
' 形参必须与 ISubclass.WindowMsg 严格同形 (Long, 不是 LongPtr)。
Private Function ISubclass_WindowMsg(ByVal hWnd As Long, ByVal uiMsg As Long, ByVal wParam As Long, ByVal lParam As Long, ByVal dwRefData As Long) As Long
    ' 返回值里带上全部实参, 夹具据此判定接口指针确实指到本窗体实现、且实参原样穿过 vtable
    ISubclass_WindowMsg = hWnd + uiMsg * 10 + (wParam + lParam + dwRefData) * 100
End Function

Private Sub Form_Load()
    ' ① 直接传接口形参
    Mod690.TakeI Me
    ' ② ObjPtr + AddressOf 回调往返 (PD VB_Hacks.SubclassProc 形状)
    Mod690.RoundTrip Me.hWnd, Me
    Unload Me
End Sub
