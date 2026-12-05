Option Explicit
Option Compare Text

' §11.238 (第二百五十六刀): Replace / Split / Filter 与内嵌 NUL。
' 真机 P377 + P382 的口径:
'   ① 文本档下 NUL 是普通字符，Replace 照真实位置命中、Split 照真实位置切分、
'      Filter 照真实位置筛（R1/R3/R5/S1/S2/S4/F1/F4）。
'   ② **二进制档没命中时必须原样返回整串**（R2/B4/B5/B11/B13）—— 这一格 C3 曾把
'      结果按 NUL 截断（`a`&Chr(0)&`B` 变成 `a`），本刀修的就是它。
'   ③ 省略 compare 时跟模块的 Option Compare Text 走（R6 = AXC；binary 的 R7 = ABC，
'      F5 = 2 而 F3 = 1）。
' 未进夹具: `start > 1` 且 start 之前含 NUL 那一形（P382 B10）—— VB6Mini 给 `X`
' （前缀被 NUL 截掉），与 §11.195 已固化的 `Replace("aaa","a","b",2) = "abb"` 冲突，
' 判据未定，留账。
Private Function Show(ByVal s As String) As String
    Show = Replace(s, Chr(0), "~")
End Function

Public Sub Main()
    Dim z As String
    z = Chr(0)

    ' Replace：文本档 / 二进制档 / 省略 compare
    Debug.Print "R1|" & Show(Replace("a" & z & "B", "b", "X", 1, -1, 1))
    Debug.Print "R2|" & Show(Replace("a" & z & "B", "b", "X", 1, -1, 0))
    Debug.Print "R3|" & Show(Replace("a" & z, z, "X", 1, -1, 1))
    Debug.Print "R4|" & Show(Replace("a" & z, z, "X"))
    Debug.Print "R5|" & Show(Replace("a" & z & z & "B", "b", "X", 1, 1, 1))
    Debug.Print "R6|" & Replace("ABC", "b", "X")
    Debug.Print "R7|" & Replace("ABC", "b", "X", 1, -1, 0)

    ' Replace 的边界形
    Debug.Print "B3|" & CStr(Len(Replace("a" & z & "B", "b", "X", 1, -1, 0)))
    Debug.Print "B4|" & Show(Replace("a" & z & "B", "b", "", 1, -1, 0))
    Debug.Print "B5|" & Show(Replace("a" & z & "B", "", "X", 1, -1, 0))
    Debug.Print "B6|" & Show(Replace("a" & z & "b" & z & "B", "b", "X", 1, 1, 0))
    Debug.Print "B7|" & Show(Replace("a" & z & "b" & z & "B", "b", "X", 1, -1, 0))
    Debug.Print "B8|" & Show(Replace("x" & z, "x", z, 1, -1, 0))
    Debug.Print "B9|" & CStr(Len(Replace("a" & z & "B", "a", "A", 1, -1, 0)))
    Debug.Print "B11|" & Show(Replace("a" & z, "b", "X", 1, -1, 0))
    Debug.Print "B12|" & Show(Replace(z, "b", "X", 1, -1, 0))
    Debug.Print "B13|" & CStr(Len(Replace("a" & z & "B", "b", "X")))

    ' Split：份数与切后长度
    Dim p() As String
    p = Split("a" & z & "b", z, -1, 1)
    Debug.Print "S1|" & CStr(UBound(p) + 1) & "|" & CStr(Len(p(0))) & "|" & CStr(Len(p(1)))
    p = Split("a" & z & "B", "b", -1, 1)
    Debug.Print "S2|" & CStr(UBound(p) + 1) & "|" & Show(p(1))
    p = Split("a" & z & "B", "b", -1, 0)
    Debug.Print "S3|" & CStr(UBound(p) + 1) & "|" & CStr(Len(p(0)))
    p = Split("a" & z & "b" & z & "c", z, 2, 1)
    Debug.Print "S4|" & CStr(UBound(p) + 1) & "|" & Show(p(1))

    ' Filter
    Dim v As Variant
    v = Array("a" & z & "B", "b", "C")
    Debug.Print "F1|" & CStr(UBound(Filter(v, "b", True, 1)) + 1)
    Debug.Print "F2|" & CStr(UBound(Filter(v, "b", False, 1)) + 1)
    Debug.Print "F3|" & CStr(UBound(Filter(v, "b", True, 0)) + 1)
    Dim q As Variant
    q = Filter(v, z, True, 1)
    Debug.Print "F4|" & Show(CStr(q(0)))
    Debug.Print "F5|" & CStr(UBound(Filter(v, "b", True)) + 1)
End Sub