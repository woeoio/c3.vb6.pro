VERSION 5.00
Begin VB.UserControl UcTabs 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   3360
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4560
   ControlContainer=   -1  'True
   ForeColor       =   &H00000000&
   ScaleHeight     =   224
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   304
End
Attribute VB_Name = "UcTabs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 回归夹具: ctlTabs 同形的容器型 UserControl —— 标签标题完全靠 UserControl.Print
' 落到 AutoRedraw 表面。改前 vb6_UserControl_Print 是 no-op，整排标题只剩空框。
Private Sub UserControl_Initialize()
    DrawTabs
End Sub

Private Sub UserControl_Resize()
    DrawTabs
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    DrawTabs
End Sub

Private Sub DrawTabs()
    UserControl.ForeColor = vbBlack
    UserControl.CurrentX = 10
    UserControl.CurrentY = 5
    UserControl.Print "TAB1      TAB2      TAB3      TAB4"
End Sub