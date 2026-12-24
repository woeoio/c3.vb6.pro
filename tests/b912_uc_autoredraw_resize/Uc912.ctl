VERSION 5.00
Begin VB.UserControl Uc912 
   AutoRedraw      =   -1  'True
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   ScaleHeight     =   80
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   120
End
Attribute VB_Name = "Uc912"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private m_Done As Long

Public Function HdcOk() As Boolean
    HdcOk = (UserControl.hDC <> 0)
End Function

Public Sub DrawOnce()
    If m_Done <> 0 Then Exit Sub
    m_Done = 1
    UserControl.Cls
    Line (0, 0)-(119, 79), RGB(10, 200, 30), BF
End Sub

Private Sub UserControl_Paint()
    ' 故意留空：模拟 vkTextBox/VS 画一次后 bNotOk=True，屏幕只能靠持久表面贴回。
End Sub

Public Function PixelAt(ByVal x As Long, ByVal y As Long) As Long
    PixelAt = GetPixel(UserControl.hDC, x, y)
End Function