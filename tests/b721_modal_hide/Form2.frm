VERSION 5.00
Begin VB.Form Form2 
   Caption         =   "B721 dialog"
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

' b721: 模态循环里**隐藏**自己 (不是 Unload) —— PD 的 cmdBar_OKClick/CancelClick 就是 Me.Hide。
' 隐藏之前先问一次「所有者此刻可用吗」: 真模态必须答 0 (vb6_ShowForm 的模态臂
' EnableWindow(owner, FALSE))。隐藏之后 Show 必须返回, 主程序才读得到 DialogResult 并继续
' (改前模态循环只认销毁, Me.Hide 之后永久阻塞 ⇒ POST/HIDDEN/OWNER2/DONE 全缺席)。
Private gState As Long

Private Sub t2_Timer()
    gState = gState + 1
    If gState = 1 Then
        Debug.Print "B721-OWNER1=" & ModB721.OwnerEnabled()
        Me.Hide
    End If
End Sub