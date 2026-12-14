VERSION 5.00
Begin VB.UserControl B714OtherUc
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "B714OtherUc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 同名但形参更少的 AddItem。本类在 .vbp 中排在 B714DropUc 之前,
' 所以 class-unaware 的 lookupModule("AddItem") 兜底会命中这里,
' 把 Me.dd(0).AddItem 的实参按 1 形参裁剪 ⇒ 复现 PhotoDemon 的 C2197/C2198。
Public Sub AddItem(ByVal t As String)
    Debug.Print "OTHER-ADDITEM"
End Sub