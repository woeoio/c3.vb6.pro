VERSION 5.00
Begin VB.UserControl B699Widget 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "B699Widget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b699: UC 自有 Public 方法的**尾部 Optional 省略** (晚绑定调用点)。
' PhotoDemon FormMain_Load 里 `For Each eControl In FormMain.Controls:
' eControl.UpdateAgainstCurrentTheme hostFormhWnd` (pdCanvas 声明 2 参)
' 与 `cmdFile(i).AssignTooltip "..."` (pdButton 声明 3 参) 都是"少给尾部 Optional",
' 旧桥按 md->argc == argc 硬比 ⇒ 一律 438 ⇒ FormMain_Load 中止。
Public Sub Track(ByVal a As Long, Optional ByVal b As Long = 5, Optional ByVal c As String = "def")
    Debug.Print "B699-TRACK=" & a & "/" & b & "/" & c
End Sub

' ByRef String + 空串缺省 (pdButton.AssignTooltip 的形状)。
Public Sub Label2(ByRef mainText As String, Optional ByRef subText As String = "")
    Debug.Print "B699-T2=" & mainText & "/" & subText
End Sub

' 零实参调用 (全部 Optional)。
Public Sub Zero(Optional ByVal a As Long = 3)
    Debug.Print "B699-Z=" & a
End Sub
