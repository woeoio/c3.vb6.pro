VERSION 5.00
Begin VB.Form B699Form 
   Caption         =   "B699Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B699.B699Widget Widget 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "B699Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 与 PhotoDemon Interface.bas:1640 同形: Control 变量 + For Each 窗体集合 ⇒
' `eControl.<UC 自有方法>` 是晚绑定 (vb6_ComCall(宿主 hwnd, ...))。
Public Sub RunAll()
    Dim eControl As Control
    For Each eControl In Controls
        eControl.Track 7
        eControl.Track 7, 9
        eControl.Track 7, 9, "xy"
        eControl.Label2 "Hi"
        eControl.Zero
    Next
End Sub
