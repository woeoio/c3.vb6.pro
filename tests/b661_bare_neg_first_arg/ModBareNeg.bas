Attribute VB_Name = "ModBareNeg"
Option Explicit

' 探针夹具 (§56.62, PhotoDemon C2296 桶): 语句级无括号调用的首参是负数,
' 且被调方是**裸标识符** (同模块 Sub / Function), 不是 obj.Member。
' 落空时整句被绑成"调用一个减法结果":
'   (vb6_ModBareNeg_UpdateHoveredIndex - 100)(100, ...)  => cl C2296
' 经函数指针减整数。语句级没有减法语句, 裸标识符后跟 `-` 只能是该调用的负数首参。

Public Sub UpdateHoveredIndex(ByVal x As Long, ByVal y As Long, ByVal z As Boolean)
End Sub

Public Function HitTest(ByVal i As Long) As Integer
    HitTest = 1
End Function

Public Sub UseBareSub()
    UpdateHoveredIndex -100, -100, True
End Sub

Public Sub UseBareFn()
    HitTest -1
End Sub

' 负控: 赋值右侧的减法是真减法, 不得折叠成调用。
Public Function UseVal(ByVal v As Long) As Long
    UseVal = v - 1
End Function
