VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CJ"
Option Explicit

' 默认成员返回 Variant 值（不是 VARIANT*）：这是 json3 里 `x("planCode")` 的形状。
Public Function Item(ByVal k As String) As Variant
Attribute Item.VB_UserMemId = 0
    Item = "v:" & k
End Function