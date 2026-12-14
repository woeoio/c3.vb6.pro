VERSION 5.00
Begin VB.Form Form1
   Caption         =   "B737 neg2"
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

' b737 (第三十六刀) 反向夹具 ② —— 逗号实参表, **带括号**那一形。
'   Me.Scale (10, 20, 100, 100) 在真 VB6 6.00.9782 同样是**编译期语法错误**
'   (一手实测: 12 变体矩阵, 见 ai/VB6_SCALE_PROBE.md §四)。
'   ② 与 ① 走的是**不同的建调用点** (带括号那一处在 parser_expr_postfix.cpp,
'   无括号那一处在 parser_stmt_assign.cpp) ⇒ 两枚夹具各钉一处, 少一枚就有一处没钉。
Private Sub Form_Load()
    Me.Scale (10, 20, 100, 100)
End Sub
