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

Private m_myName As String

' b700: 设计槽位表溢出后名字会串台 —— 拿到的其实是**最后写入 orphan 槽**的那枚控件的
' 窗口/实例。PhotoDemon pdCanvas 有 10 个顶层 + 9 个孙辈设计孩子, 旧表只有 8 格,
' `CanvasView.UpdateAgainstCurrentTheme` 因此拿到 vScroll 的句柄并强转成
' pdCanvasView* ⇒ ucSupport 为 0 ⇒ 0xC0000005。
' 身份从设计器属性袋取 (与 PD pdButton.ctl:543 的 ReadProperty 用法同形)。
Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_myName = PropBag.ReadProperty("MyName", "?")
End Sub

Public Sub Ping()
    Debug.Print "B700-PING=" & m_myName
End Sub
