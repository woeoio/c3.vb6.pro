VERSION 5.00
Begin VB.UserControl UcBar 
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth       =   2400
   ControlContainer=   -1  'True
   Begin b722.UcProbe ucProbe1 
      Height          =   900
      Left            =   120
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "UcBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' pdCommandBarMini 同形: **设计期子控件**(工程内 UC) 的事件落到父 UC 的处理器,
' 父 UC 再 RaiseEvent 自己的公有事件给宿主窗体。
' 对应 pdCommandBarMini.ctl:26 (Begin PhotoDemon.pdButton cmdOK)、:228 (Private Sub CmdOK_Click)、
' :243 (RaiseEvent OKClick)、:71 (Public Event OKClick())。
' 关键: PD 那一跳**没有 WithEvents 声明** —— 设计期子控件的事件由容器自动接线,
' 与「窗体上的设计期控件」同一路, 但容器这次是 .ctl 而不是 .frm。
Public Event OKClick()

Private Sub ucProbe1_Click(ByVal n As Long)
    Debug.Print "B722-BAR-IN"
    RaiseEvent OKClick
    Debug.Print "B722-BAR-OUT"
End Sub