Attribute VB_Name = "B298Main"

' 第二百九十刀 (§11.272)：Replace / Split 的 NUL 边界（Chr(0) 是合法字符，不是串尾）。
' N 组 = 真机 P315（Replace 非空模式、Split 非空分隔符、InStr/Join/Filter 全部按 NUL 安全处理）；
' M 组 = 真机 P316（**空分隔符**那一档的唯一例外：按 ANSI 长度取串，首个 NUL 之后整段丢）。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function Hx(ByVal s As String) As String
    Dim i As Long, t As String
    t = ""
    For i = 1 To Len(s)
        If Len(t) > 0 Then t = t & " "
        t = t & Right$("0" & Hex$(Asc(Mid$(s, i, 1))), 2)
    Next i
    Hx = "{" & t & "}"
End Function

Private Function Z() As String
    Z = Chr$(0)
End Function

Private Function SplitN(ByVal s As String, ByVal d As String) As String
    Dim a() As String, i As Long, t As String
    a = Split(s, d)
    t = "ub=" & (UBound(a) - LBound(a))
    For i = LBound(a) To UBound(a)
        t = t & ";" & Hx(a(i))
    Next i
    SplitN = t
End Function

Private Function SplitN2(ByVal s As String, ByVal d As String, ByVal lim As Long) As String
    Dim a() As String, i As Long, t As String
    a = Split(s, d, lim)
    t = "ub=" & (UBound(a) - LBound(a))
    For i = LBound(a) To UBound(a)
        t = t & ";" & Hx(a(i))
    Next i
    SplitN2 = t
End Function

Private Function SplitN3(ByVal s As String, ByVal d As String) As String
    Dim a() As String, i As Long, t As String
    a = Split(s, d, -1, 1)
    t = "ub=" & (UBound(a) - LBound(a))
    For i = LBound(a) To UBound(a)
        t = t & ";" & Hx(a(i))
    Next i
    SplitN3 = t
End Function

Private Function SZ(ByVal a As Variant) As String
    Dim i As Long, t As String
    t = "ub=" & UBound(a) & ";"
    If UBound(a) >= 0 Then
        For i = 0 To UBound(a)
            If i > 0 Then t = t & ";"
            t = t & Hx(CStr(a(i)))
        Next i
    End If
    SZ = t
End Function

Public Sub Main()
    On Error Resume Next

    Say "N01|Rep a0b 0->X|" & Hx(Replace("a" & Z & "b", Z, "X")) & "|" & CStr(Err.Number)
    Say "N02|Rep a0b 0->|" & Hx(Replace("a" & Z & "b", Z, "")) & "|" & CStr(Err.Number)
    Say "N03|Rep 00 0->X|" & Hx(Replace(Z & Z, Z, "X")) & "|" & CStr(Err.Number)
    Say "N04|Rep a0b ""->-|" & Hx(Replace("a" & Z & "b", "", "-")) & "|" & CStr(Err.Number)
    Say "N05|Rep abc 0->X|" & Hx(Replace("abc", Z, "X")) & "|" & CStr(Err.Number)
    Say "N06|Rep 0 0->X|" & Hx(Replace(Z, Z, "X")) & "|" & CStr(Err.Number)
    Say "N07|Split a0b by 0|" & SplitN("a" & Z & "b", Z) & "|" & CStr(Err.Number)
    Say "N08|Split 0 by 0|" & SplitN(Z, Z) & "|" & CStr(Err.Number)
    Say "N09|Split a0b by 0 lim2|" & SplitN2("a" & Z & "b", Z, 2) & "|" & CStr(Err.Number)
    Say "N10|Split a0b by 0 text|" & SplitN3("a" & Z & "b", Z) & "|" & CStr(Err.Number)
    Say "N11|Split a0b by ""|" & SplitN("a" & Z & "b", "") & "|" & CStr(Err.Number)
    Say "N12|InStr a0b 0|" & CStr(InStr(1, "a" & Z & "b", Z)) & "|" & CStr(Err.Number)
    Say "N13|InStr text a0b 0|" & CStr(InStr(1, "a" & Z & "b", Z, 1)) & "|" & CStr(Err.Number)
    Say "N14|Len after del 0|" & CStr(Len(Replace("a" & Z & "b", Z, ""))) & "|" & CStr(Err.Number)
    Say "N15|Mid 2,1|" & Hx(Mid$("a" & Z & "b", 2, 1)) & "|" & CStr(Err.Number)
    Say "N16|Rep start3|" & Hx(Replace("a" & Z & "b" & Z & "c", Z, "X", 3)) & "|" & CStr(Err.Number)
    Say "N17|Rep count2|" & Hx(Replace("aaa", "a", "b", 2, 2)) & "|" & CStr(Err.Number)
    Say "N18|Rep 0->"" start1 cnt-1|" & Hx(Replace("a" & Z & "b", Z, "", 1, -1)) & "|" & CStr(Err.Number)
    Say "N19|Split ll0 by 0|" & SplitN("a" & Z & Z & "b", Z) & "|" & CStr(Err.Number)
    Say "N20|Join 0|" & Hx(Join(Split("a" & Z & "b", Z), "+")) & "|" & CStr(Err.Number)
    Say "N21|Rep 0 mid|" & Hx(Replace("abc", "b", Z)) & "|" & CStr(Err.Number)
    Say "N22|Split 0 delim empty|" & SplitN(Z, "") & "|" & CStr(Err.Number)
    Say "N23|Filter|" & CStr(UBound(Filter(Split("a" & Z & "b" & Z & "c", Z), "b"))) & "|" & CStr(Err.Number)

    Say "M01|Split abc empty|" & SZ(Split("abc", "")) & "|" & CStr(Err.Number)
    Say "M02|Split a0b empty|" & SZ(Split("a" & Z & "b", "")) & "|" & CStr(Err.Number)
    Say "M03|Split a0 empty|" & SZ(Split("a" & Z, "")) & "|" & CStr(Err.Number)
    Say "M04|Split 0b empty|" & SZ(Split(Z & "b", "")) & "|" & CStr(Err.Number)
    Say "M05|Split ab0cd empty|" & SZ(Split("ab" & Z & "cd", "")) & "|" & CStr(Err.Number)
    Say "M06|Split 0 empty|" & SZ(Split(Z, "")) & "|" & CStr(Err.Number)
    Say "M07|Split empty empty|" & SZ(Split("", "")) & "|" & CStr(Err.Number)
    Say "M08|Split a0b comma|" & SZ(Split("a" & Z & "b", ",")) & "|" & CStr(Err.Number)
    Say "M09|Split a,b0c comma|" & SZ(Split("a,b" & Z & "c", ",")) & "|" & CStr(Err.Number)
    Say "M10|Join split empty|" & Hx(Join(Split("a" & Z & "b", ""), "+")) & "|" & CStr(Err.Number)
    Say "M11|Replace empty pat|" & Hx(Replace("a" & Z & "b", "", "-")) & "|" & CStr(Err.Number)
    Say "M12|Len after split|" & CStr(Len(Split("a" & Z & "b", "")(0))) & "|" & CStr(Err.Number)

    Say "B298-DONE"
End Sub
