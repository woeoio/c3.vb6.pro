Option Explicit

' §11.252 (第二百七十刀): InStr / InStrRev / Mid / String / Space 的参数边界与「报错即中止」。
' 真机读数: .temp/k252p 的 P270 (N1..N17) / P271 (X1..X12) / P272 (Y1..Y7)，
' 本夹具取 33 格 (N16 的 InStr(Null) 返回 Null 要改返回型别，见文档「已知差异」)。
'   ① 空针交回**查找起点**，起点超过 Len 也照交（InStr(4,"abc","") = 4）；
'      唯一例外是空 haystack（InStr(1,"","") = 0）。
'   ② Mid 的「省略 length」是独立哨兵；**显式负数**报 5（旧写法回 "bc" 且不报错）。
'   ③ String / Space 的负数报 5，0 才是空串。
'   ④ 任何一格 raise 时，赋值目标一个字都不写（Variant / String / Long 三档都算）。
' 输出格式: 标号=值/Err.Number
Private Function D(ByVal v As Variant) As String
    If IsNull(v) Then
        D = "NULL"
    ElseIf IsEmpty(v) Then
        D = "EMPTY"
    Else
        D = CStr(v)
    End If
End Function

Sub Main()
    On Error Resume Next
    Dim r As Variant
    Dim s As String
    Dim n As Long

    Err.Clear: r = "SENT": r = InStr(4, "abc", "")
    Debug.Print "N1=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(5, "abc", "")
    Debug.Print "N2=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(Null, "abc", "b", 1)
    Debug.Print "N3=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStrRev(Null, "b")
    Debug.Print "N4=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStrRev("abcabc", Null)
    Debug.Print "N5=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(1, "", "")
    Debug.Print "N6=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(2, "", "")
    Debug.Print "N7=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStrRev("", "")
    Debug.Print "N8=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStrRev("abc", "", 2)
    Debug.Print "N9=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Mid("abc", 2, -1)
    Debug.Print "N10=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Mid("abc", 0)
    Debug.Print "N11=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Mid("", 1, 1)
    Debug.Print "N12=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = String(-1, 65)
    Debug.Print "N13=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = String(2, "")
    Debug.Print "N14=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = String(2, 0)
    Debug.Print "N15=" & CStr(Len(D(r))) & "/" & CStr(Asc(D(r))) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(1, "abc", "b", Null)
    Debug.Print "N17=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: r = "SENT": r = Space(-1)
    Debug.Print "X1=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Space(0)
    Debug.Print "X2=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Left("abc", -1)
    Debug.Print "X3=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Right("abc", -1)
    Debug.Print "X4=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Mid("abc", 2, 0)
    Debug.Print "X5=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = String(0, "a")
    Debug.Print "X6=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStr(0, "abc", "b")
    Debug.Print "X7=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = InStrRev("abcabc", "b", 0)
    Debug.Print "X8=" & D(r) & "/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Mid$("abc", 2, -1)
    Debug.Print "X10=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = Left$("abc", -1)
    Debug.Print "X11=[" & D(r) & "]/" & CStr(Err.Number)
    Err.Clear: r = "SENT": r = AscW("")
    Debug.Print "X12=" & D(r) & "/" & CStr(Err.Number)

    Err.Clear: s = "KEEP": s = Mid("abc", 2, -1)
    Debug.Print "Y1=[" & s & "]/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = Left("abc", -1)
    Debug.Print "Y2=[" & s & "]/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = Space(-1)
    Debug.Print "Y3=[" & s & "]/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = String(-1, 65)
    Debug.Print "Y4=[" & s & "]/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = Mid("abc", 5, 2)
    Debug.Print "Y5=[" & s & "]/" & CStr(Err.Number)
    Err.Clear: n = 99: n = InStr(0, "abc", "b")
    Debug.Print "Y6=" & CStr(n) & "/" & CStr(Err.Number)
    Err.Clear: s = "KEEP": s = Left(Null, 1)
    Debug.Print "Y7=[" & s & "]/" & CStr(Err.Number)
End Sub