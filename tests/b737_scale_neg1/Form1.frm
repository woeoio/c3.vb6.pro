VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 neg1"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3200
   LinkTopic       =   "Form1"
   ScaleHeight     =   1500
   ScaleWidth      =   3200
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b737 (第三十六刀) 反向夹具 ① —— 逗号实参表, **无括号**那一形。
'   Me.Scale 10, 20, 100, 100 在真 VB6 6.00.9782 是**编译期语法错误**
'   (一手实测: 12 变体矩阵 + 行号平移验证, 见 ai/VB6_SCALE_PROBE.md §四)。
'   本仓以前收它 (= 比 VB6 宽松, 分叉 ①) ⇒ b737 起这一形**必须编译期判红**。
'
'   判据在 harness 里 (Test-VbpFail): 编译必须**失败**, 且诊断里要有
'   does not take a comma-separated argument list 那一句。
'   真 VB6 的对照: 同一段写法在 VB6 里报「编译错误, 行 N : 语法错误」。
Private Sub Form_Load()
    Me.Scale 10, 20, 100, 100
End Sub
