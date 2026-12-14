VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 neg4"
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

' b737 (第三十六刀) 反向夹具 ④ —— **空括号**的零实参形 Me.Scale()。
'
'   真 VB6 6.00.9782: 零实参形只认**裸写** Me.Scale (复位); Me.Scale() 与
'   Me.Scale () 都是**编译期语法错误** (一手实测: battery2 r3 / battery14 p3 ——
'   两者都报「编译错误, 行 N : 语法错误」)。
'   本仓以前收 Me.Scale() (= 比 VB6 宽松) ⇒ b737 起判红。
'
'   判据在 harness 里 (Test-VbpFail): 编译必须**失败**, 且诊断里要有
'   the zero-argument form is written without parentheses 那一句。
Private Sub Form_Load()
    Me.Scale()
End Sub
