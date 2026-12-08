VERSION 5.00
Begin VB.UserControl B701Leaf 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "B701Leaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 身份用 `UserControl.Extender.Name` (由宿主模型按 r->ctrlName 回答)。
' 数组元素在建宿主子窗时名字拼成 "<数组名>_<Index>", 与 .frm 路同口径。
Public Sub Ping()
    Debug.Print "B701-PING=" & UserControl.Extender.Name
End Sub
