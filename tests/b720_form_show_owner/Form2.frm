VERSION 5.00
Begin VB.Form Form2 
   Caption         =   "B720 dialog"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form2"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   Begin VB.Timer t2 
      Enabled         =   -1   'True
      Interval        =   40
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

' 模态循环里自己关掉自己 —— 否则 Show 会一直阻塞, 夹具跑不完。
' 关之前先问一次「所有者此刻可用吗」: 真模态必须答 0 (vb6_ShowForm 的模态臂
' EnableWindow(owner, FALSE))。改前 modality 被丢 ⇒ 非模态 ⇒ 这一格答 1。
Private gState As Long

Private Sub t2_Timer()
    gState = gState + 1
    If gState = 1 Then
        Debug.Print "B720-OWNER1=" & ModB720.OwnerEnabled()
        Unload Me
    End If
End Sub