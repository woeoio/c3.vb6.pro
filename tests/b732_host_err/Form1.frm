VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B732 main"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer t1
      Enabled         =   -1   'True
      Interval        =   300
      Left            =   2640
      Top             =   240
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b732 夹具 (第一段: 主泵那一层) ——
'   抛一枚**没人接住**的错误 (Err.Raise 5, 过程里没有 On Error) ⇒ 在真 VB6 与改前的 C3 里,
'   这枚错误一路走到 vb6_ErrRaise 的尾巴 ⇒ ExitProcess(5) ⇒ **整个进程死** ⇒
'   下面第二格 (SURVIVED) 永远到不了, 进程退出码 = 5。
'   改后 (b732): 尾巴把错误**交回宿主** (消息泵那一层装的落点) ⇒ 泵接住 ⇒ 应用继续活 ⇒
'   第二格照样跑、第三段 (模态那一层) 也照样跑 ⇒ 最后 Unload 干净 ⇒ 退出码 0。
Private gTick As Long

Private Sub t1_Timer()
    gTick = gTick + 1
    If gTick = 1 Then
        Debug.Print "B732-MAIN-RAISE"
        Err.Raise 5, "b732", "host-err-landing-probe-main"
    ElseIf gTick = 2 Then
        Debug.Print "B732-MAIN-SURVIVED"
        Form2.Show 1
        Debug.Print "B732-MAIN-AFTER-MODAL"
        Unload Me
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Debug.Print "B732-DONE"
End Sub
