VERSION 5.00
Begin VB.UserControl SbStatusBar 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "SbStatusBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' 账 §56.67 夹具: 这枚工程内 UC 的**叶子名**含 "statusbar" ——
' parseControlType 按裸名子串分类，会把 `b680.SbStatusBar` 认成原生 StatusBar 控件。
' 于是父 UC 里那条 `Begin b680.SbStatusBar Bar1` 既不进「原生 StatusBar」创建分支
' (那里根本没有), 也不进「工程内 UC」分支 (它要求 controlType == Unknown) ⇒
' vb6_hwnd_Bar1 恒 NULL ⇒ 父 UC 读子控件那一句落晚绑定/438。
Public Function Mark()
    Mark = 7
End Function
