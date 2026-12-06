Attribute VB_Name = "M"
Option Explicit

Sub Main()
    Dim v As Variant
    v = 3
    ' 变体算术出口本身已是 Variant，Format 首参不能再裹 double→Variant 的装箱器
    Debug.Print "F1=[" & Format(v * 100 / 2, "0.0") & "]"
    Debug.Print "F2=[" & Format(v / 8, "0.000") & "]"
    Debug.Print "F3=[" & Format(v * 2, "0") & "]"
    ' 纯 double 档行为不变
    Debug.Print "F4=[" & Format(150 / 2, "0.0") & "]"
    Debug.Print "B667-DONE"
End Sub