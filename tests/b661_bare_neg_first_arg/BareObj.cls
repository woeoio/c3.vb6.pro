VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BareObj"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' §56.62: 同类私有方法用裸标识符调用 + 负数首参。C 里被调方是
' `vb6_cls_BareObj_ResetHold(me, ...)` 的完整调用, 不是 `fn - 100`。

Private Sub ResetHold(ByVal x As Long, ByVal y As Long, ByVal z As Boolean)
End Sub

Private Function Pick(ByVal i As Long) As Integer
    Pick = 0
End Function

Public Sub RunMe()
    ResetHold -100, -100, True
    Pick -1
End Sub
