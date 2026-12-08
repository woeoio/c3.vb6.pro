VERSION 5.00
Begin VB.UserControl B700Leaf 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "B700Leaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b700: 设计槽位表溢出后名字会串台 —— 拿到的其实是**最后写入 orphan 槽**的那枚控件的
' 窗口/实例。PhotoDemon pdCanvas 有 10 个顶层 + 9 个孙辈设计孩子, 旧表只有 8 格,
' `CanvasView.UpdateAgainstCurrentTheme` 因此拿到 vScroll 的句柄并强转成
' pdCanvasView* ⇒ ucSupport 为 0 ⇒ 0xC0000005。
' 身份用 `UserControl.Extender.Name` (PD 自己 56 处都这么取, 由宿主模型
' uc_hostmodel_getprop.inc:128 按 r->ctrlName 回答)。
Public Sub Ping()
    Debug.Print "B700-PING=" & UserControl.Extender.Name
End Sub
