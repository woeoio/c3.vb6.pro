VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 neg3"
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

' b737 (第三十六刀) 反向夹具 ③ —— 逗号实参表**嵌在别人的实参表里**。
'
'   Call Foo(Me.Scale(1, 2, 3, 4)): 真 VB6 6.00.9782 报「编译错误, 行 N : 缺少函数或变量」
'   (一手实测: battery12 n1 / battery13 m4, 底稿 ai/VB6_SCALE_PROBE.md §四)。
'   『Call 位不判红』只对**那枚调用就是该 Call 语句的直接被调者**这一位成立 ——
'   Call Me.Scale(10, 20, 100, 100) 是直接被调者 (VB6 收它, 参数被丢掉 ⇒ 复位),
'   而本夹具这一枚嵌在 Foo 的实参表里 ⇒ 不在豁免范围内 ⇒ **必须编译期判红**。
'
'   判据在 harness 里 (Test-VbpFail): 编译必须**失败**, 且诊断里要有
'   does not take a comma-separated argument list 那一句。
'   (改前那一版判据只看「在不在 Call 语句的被调者表达式里」, 旗标开得太宽 ⇒ 本夹具漏红。)
Private Sub Form_Load()
    Call Foo(Me.Scale(1, 2, 3, 4))
End Sub

' Foo 的形参个数按真 VB6 那份写 (四个), 好让这一处**唯一**的红就是上面那句判据。
Private Sub Foo(n1 As Long, n2 As Long, n3 As Long, n4 As Long)
End Sub
