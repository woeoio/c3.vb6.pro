VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B722 main"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth       =   4680
   StartUpPosition =   3  'Windows Default
   Begin b722.UcProbe ucProbe1 
      Height          =   900
      Left            =   120
      Top             =   120
      Width           =   1800
   End
   Begin b722.UcBar ucBar1 
      Height          =   1200
      Left            =   120
      Top             =   1200
      Width           =   2400
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 对照臂: 同一进程里给主窗也挂一枚**同样的类实例**钩子。
' 主窗收得到而 UC 收不到 ⇒ 差别落在 (乙) UC 宿主窗 / hwnd 取值, 而不是 (甲) 类实现者。
Private Sub Form_Load()
    ModB722.RegisterForm Me.hWnd
End Sub

' 链的最后一跳: 工程内 UC 的 Click 事件落到宿主窗体 (PD: cmdBar_OKClick ⇒ Me.Hide)
Private Sub ucProbe1_Click(ByVal n As Long)
    ModB722.NoteChainHit
End Sub

' 孙辈臂的最后一跳: 父 UC 的公有事件落到窗体 (PD: Dialog_UITheme.cmdBar_OKClick)
Private Sub ucBar1_OKClick()
    ModB722.NoteBarHit
End Sub

Public Function BarHwnd() As LongPtr
    BarHwnd = ucBar1.hWnd
End Function