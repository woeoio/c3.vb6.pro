Attribute VB_Name = "M"
Option Explicit

Sub Main()
    ' 裸名 New → 工程类 Dictionary (指纹 42)
    Dim d As Dictionary
    Set d = New Dictionary
    Debug.Print "b642:d=["; d.Count2(); "]"

    ' 裸名 As New 字段 → 工程类, 且自动实例化守卫必须是 vb6_cls_ 工厂
    Dim j As CJ2
    Set j = New CJ2
    Debug.Print "b642:j=["; j.Mode; "]"

    ' 限定名 As New 字段 → Scripting.Dictionary, 可正常晚绑定 Add/Count
    Dim q As CDict2
    Set q = New CDict2
    q.Mode = 0
    q.AddOne "x"
    Debug.Print "b642:q=["; q.Count2(); "]"

    ' VBA.vbCr 是 String 常量 (Chr(13)); 若被内联成整数 13, Replace 的 BSTR 形参
    ' 会把 13 当指针解引用 -> 0xC0000005.
    Dim r As String
    r = VBA.Replace("a" & VBA.vbCr & "b", VBA.vbCr, "|")
    Debug.Print "b642:vbcr=["; r; "]"
End Sub
