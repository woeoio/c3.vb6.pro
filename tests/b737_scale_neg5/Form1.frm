VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 neg5"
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

' b737 (第三十六刀) 反向夹具 ⑤ —— **点对点形出现在 Call 位**。
'
'   真 VB6 6.00.9782: Call Me.Scale (10, 20)-(100, 100) 是**编译期语法错误**
'   (一手实测: matrix8 x4 / battery14 p6 —— 都报「编译错误, 行 N : 语法错误」):
'   Call 位的那张括号被当成 **Call 的实参表**, 而 (x1, y1)-(x2, y2) 不是一张实参表。
'   点对点形只在**语句位**合法 (Me.Scale (10, 20)-(100, 100))。
'
'   判据在 harness 里 (Test-VbpFail): 编译必须**失败**, 且诊断里要有
'   in a Call statement cannot use the point-to-point form 那一句。
Private Sub Form_Load()
    Call Me.Scale (10, 20)-(100, 100)
End Sub
