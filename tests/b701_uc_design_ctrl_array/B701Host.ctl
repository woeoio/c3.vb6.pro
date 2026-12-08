VERSION 5.00
Begin VB.UserControl B701Host 
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin B701.B701Leaf lblCoords 
      Height          =   240
      Index           =   0
      Left            =   0
      Top             =   0
      Width           =   300
   End
   Begin B701.B701Leaf lblCoords 
      Height          =   240
      Index           =   1
      Left            =   300
      Top             =   0
      Width           =   300
   End
End
Attribute VB_Name = "B701Host"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b701: **.ctl 设计面上的工程 UC 控件数组** (与 PhotoDemon pdStatusBar.ctl 的
' lblCoordinates(0..1) 同形)。
'
' 声明侧对数组只发 `static vb6_CtrlArr vb6_arr_lblCoords`, 不发 vb6_hwnd_lblCoords;
' 而创建侧曾无条件写 `vb6_hwnd_lblCoords` (按实例设计槽), 且从不 SetAt ⇒
' `lblCoords(0)` 在运行期发成 CtrlArr_GetAt → NULL → UC_InstanceOf(NULL) →
' NULL → 方法体读 NULL+0x20 崩 (PhotoDemon run 47971578009 的
' 0xC0000005 @ vb6_pdLabel_UpdateAgainstCurrentTheme+0x20)。
Public Sub RunAll()
    lblCoords(0).Ping
    lblCoords(1).Ping
End Sub
