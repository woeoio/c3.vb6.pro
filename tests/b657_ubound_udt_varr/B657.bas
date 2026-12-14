Attribute VB_Name = "B657"
Option Explicit

' 账 §56.59（C2440 桶 D）: UDT 的**变体数组字段**作 UBound/LBound 首参。
' 字段 C 声明是 vb6_SafeArray1D*（数组本体），旧发码把它当整只 Variant 槽，
' 套 vb6_VariantToSafeArray1DStrict(vb6_SafeArray1D*) ⇒ C2440
' （PhotoDemon pdSpriteSheet.c 371）。
Public Type Holder
    Items() As Variant
End Type

Public Sub Main()
    Dim h As Holder
    h.Items = Split("a,b,c", ",")
    Debug.Print "B657-UB=" & UBound(h.Items)
    Debug.Print "B657-LB=" & LBound(h.Items)
    Debug.Print "B657-V2=" & h.Items(2)
    Debug.Print "B657-DONE"
End Sub
