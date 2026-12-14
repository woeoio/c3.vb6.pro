VERSION 5.00
Begin VB.Form Form2
   Caption         =   "B732 modal"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form2"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer t2
      Enabled         =   -1   'True
      Interval        =   300
      Left            =   2640
      Top             =   240
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b732 夹具 (第二段: 模态泵那一层) ——
'   与第一段同一枚形状的错误, 但发生在**模态**消息循环里 (PD 的对话框就在这一层:
'   b727 记的现场是 vb6_ShowForm 的模态泵)。改前: 同样 ExitProcess ⇒ 进程死。
'   改后: 交回宿主 —— 此时**最顶上那枚落点**是模态泵装的那一枚 (模态泵在主泵之上) ⇒
'   错误回到模态泵 ⇒ 模态泵继续 ⇒ 下一格照样跑 ⇒ Unload ⇒ 模态 Show 返回。
Private gTick2 As Long

Private Sub t2_Timer()
    gTick2 = gTick2 + 1
    If gTick2 = 1 Then
        Debug.Print "B732-MODAL-RAISE"
        Err.Raise 5, "b732", "host-err-landing-probe-modal"
    ElseIf gTick2 = 2 Then
        Debug.Print "B732-MODAL-SURVIVED"
        Unload Me
    End If
End Sub
