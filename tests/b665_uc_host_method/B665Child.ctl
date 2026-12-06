VERSION 5.00
Begin VB.UserControl B665Child 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B665Child"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' §56.64 (C2036 桶): 宿主 .ctl 里 `kid.GetVal(i)` 是**带参方法**，不是「取属性 +
' 默认成员下标」。后者发成 `vb6_ComCallObject(...)` (void* 对象)，
' 标量上下文 C2036「'void *': unknown size」/ C4047。
Public Function GetVal(ByVal idx As Long) As Long
    GetVal = idx * 2
End Function

Public Sub Bump(ByVal v As Long)
End Sub
