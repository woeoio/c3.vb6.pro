Attribute VB_Name = "B656"
Option Explicit

Public Type RECTF
    Left As Single
    Top As Single
    Width As Single
    Height As Single
End Type

' 账 §56.59（C2440 桶 C）: LenB(<ByRef UDT 形参>)。
' 实参文本是 `(*r)`，精确名/字段基名匹配都落空，旧发码落入 vb6_LenB 的 _Generic
' 宏 ⇒ MSVC 对 struct→BSTR 报 C2440（PhotoDemon Fonts.c 1095 / PDMath.c 639）。
Public Function RectSize(ByRef r As RECTF) As Long
    RectSize = LenB(r)
End Function

' 账 §56.59（C2440 桶 B）: 字符串操作数参与 `/`。
' `CStr(g) / 39.0625` 旧发码是 `(double)(BSTR)` ⇒ C2440（pdPalette.c 600/730）。
Public Sub Main()
    Dim g As Long
    Dim h As Long
    g = 125
    h = CLng(CStr(g) / 39.0625)
    Debug.Print "B656-DIV=" & h

    Dim r As RECTF
    Debug.Print "B656-LENB=" & RectSize(r)

    Debug.Print "B656-DONE"
End Sub
