Attribute VB_Name = "B293Main"
Option Explicit

' §11.269 (第二百八十七刀): **Variant 目标**上的中止形状 —— 被调函数 raise 之后目标保持原值。
' 真机读数（.temp/k268p/real/p311.txt，VB6Mini /make）：16 格里每一条都是「目标一个字不动」。
' 本刀修的是 `v = Str("abc")` / `v = Year("abc")` / `v = DateAdd("d","x",…)` 这三位：
'   旧发码是 `vb6_VariantClear(&v); v = rhs;` ⇒ 一 raise 就把目标清成空串/Empty。
' 注意 M07 `Chr(-1)` **不在此夹具**：VB6Mini 答「无错 + 0xFF」，C3 按手册报 5，
' 属 §11.267 已写明的三家分歧，不是本条口径。

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function Q(ByVal s As String) As String
    Q = "[" & s & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant

    Err.Clear: v = "ZZZ"
    v = Asc("")
    Say "M01|v=Asc(empty)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = CStr(Null)
    Say "M03|v=CStr(Null)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = CLng("abc")
    Say "M04|v=CLng(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Year("abc")
    Say "M05|v=Year(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str("abc")
    Say "M06|v=Str(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Mid("abc", 0)
    Say "M08|v=Mid(abc,0)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("abc", "c", 1)
    Say "M09|v=InStr(abc,c,1)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Abs("abc")
    Say "M10|v=Abs(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Format("abc", "0")
    Say "M11|v=Format(abc,0)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = DateAdd("d", "x", DateSerial(2026, 1, 1))
    Say "M12|v=DateAdd(x)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    Dim vv As Variant
    vv = 5
    v = UBound(vv)
    Say "M13|v=UBound(5)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Val("abc")
    Say "M14|v=Val(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Left("abc", -1)
    Say "M15|v=Left(abc,-1)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = CInt(300000)
    Say "M16|v=CInt(300000)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = CDbl("abc")
    Say "M17|v=CDbl(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = AscW("")
    Say "M18|v=AscW(empty)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Debug.Print "B293-DONE"
End Sub