VERSION 5.00
Begin VB.UserControl Clicker 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Clicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 工程内控件 (PhotoDemon 的 pdButton / pdListBox 同类): 它的事件走窗体 prelude 里
' 从 .ctl 解析事件、再发 evtThunk_<控件>_<事件> 的那一路。
Public Event Click(ByVal n As Long)

Public Sub Poke(ByVal n As Long)
    RaiseEvent Click(n)
End Sub
