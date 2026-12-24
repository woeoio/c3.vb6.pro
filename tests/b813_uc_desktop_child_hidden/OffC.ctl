VERSION 5.00
Begin VB.UserControl OffC 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "OffC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 账 #305 第四百九刀 活靶（McListBox 那一形）：
'   McListBox.ctl:2311 `Controls.Add("vb.PictureBox","PicComplete")` 造离屏绘图面，
'   2320 `SetParent m_PicComplete.Hwnd, GetDesktopWindow` 把它挂到桌面，往后只
'   `Move` 到屏外 + `hDC` 直画，**从不置 Visible=True**。
'   真 VB6：桌面上什么都看不到。旧 RTL：新建控件带 WS_VISIBLE、几何又用父客户区
'   兜底 ⇒ 桌面左上角多出一张 566x334 的可见窗口（标题=控件名），UC 收尾才消失。
'   本夹具只问"IsWindowVisible"，不依赖像素：
'     旧 RTL  -> B813-OK=0
'     新 RTL  -> B813-OK=1
Private Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Private Declare Function GetDesktopWindow Lib "user32" () As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long

Private Sub UserControl_Initialize()
    Dim pb As PictureBox
    Set pb = UserControl.Controls.Add("vb.PictureBox", "Off1")
    If pb Is Nothing Then
        Debug.Print "B813-OK=-1"
        Exit Sub
    End If
    Call SetParent(pb.hWnd, GetDesktopWindow())
    If IsWindowVisible(pb.hWnd) <> 0 Then
        Debug.Print "B813-OK=0"
    Else
        Debug.Print "B813-OK=1"
    End If
End Sub
