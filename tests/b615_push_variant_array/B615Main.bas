Attribute VB_Name = "B615Main"
Option Explicit

' filterList 刀 (第 349 格): `push` 家族的**无型数组回写**。
' 形参 ary 无型 (Variant), 体里先 UBound 试边界, 再 `ReDim Preserve ary(UBound+1)`
' 扩一维写值; 首次调用 UBound 抛错落到 init: ReDim ary(0)。
' 真 VB6 读数: 三次 push 后 UBound=2 / LBound=0 / t=11,22,33。
' 回写必须落回**调用方**那枚数组 (RTL 侧的唯一所有权转移点), 不是体里的一份副本。
Private Sub push(ary, Value)
    On Error GoTo init
    Dim x As Integer
    x = UBound(ary)
    ReDim Preserve ary(UBound(ary) + 1)
    ary(UBound(ary)) = Value
    Exit Sub
init:
    ReDim ary(0)
    ary(0) = Value
End Sub

Public Sub Main()
    Dim t()
    Dim s() As String
    Dim g() As Variant

    push t, 11
    push t, 22
    push t, 33
    Debug.Print "615-a=" & UBound(t) & "|" & LBound(t) & "|" & CStr(t(0)) & "," & CStr(t(1)) & "," & CStr(t(2))

    ' 字符串档: 元素类型按声明保持 (ReDim 不改标签)
    push s, "a"
    push s, "b"
    Debug.Print "615-b=" & UBound(s) & "|" & Join(s, ",") & "|" & TypeName(s(0))

    ' 显式 ReDim 后逐格写 (filterList 的 Erase t() + push 同形)
    ReDim g(1)
    g(0) = "x"
    g(1) = 42
    Debug.Print "615-c=" & UBound(g) & "|" & g(0) & "|" & CStr(g(1)) & "|" & TypeName(g(1))

    Erase g
    push g, "after-erase"
    Debug.Print "615-d=" & UBound(g) & "|" & g(0)
End Sub