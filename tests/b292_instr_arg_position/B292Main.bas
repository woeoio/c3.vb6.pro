Attribute VB_Name = "B292Main"
Option Explicit

' §11.269 (第二百八十七刀): InStr 的**实参位置** —— 三参形是 (start, s1, s2)，不是 (s1, s2, compare)。
' 真机读数（.temp/k268p/real/p310.txt，VB6Mini /make，14 格）：
'   InStr("abc","c",1) / ("ab",Null,1) / ("ab","b",Null) / ("abc","b",1) ⇒ **13**（首参按 start 位解，
'   串/NULL 转不成起点）；而 (2,"abc","bc") = 2、(1,"abc","b",1) = 2 才是正常用法。
'   起点 0 ⇒ 5、起点 True(-1) ⇒ 5、起点 2.7 ⇒ 3（四舍五入后 3）。
' C3 现在逐格相同 —— 本夹具的作用是**把这条位置规则钉死**（以前被误记为 3 的那几格已不再出现）。

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    On Error Resume Next
    Dim v As Variant

    Err.Clear: v = 0
    v = InStr("abc", "c", 1)
    Say "N01|InStr(abc,c,1)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("ab", Null, 1)
    Say "N02|InStr(ab,Null,1)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("ab", "b", Null)
    Say "N03|InStr(ab,b,Null)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(2, "abc", "bc")
    Say "N04|InStr(2,abc,bc)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(1, "abc", "b", 1)
    Say "N05|InStr(1,abc,b,1)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("abc", "b")
    Say "N06|InStr(abc,b)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("abc", "b", 1)
    Say "N07|InStr(abc,b,1)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(0, "abc", "b")
    Say "N08|InStr(0,abc,b)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(2, "abc", "a")
    Say "N09|InStr(2,abc,a)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("abc", "")
    Say "N10|InStr(abc,empty)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr("", "a")
    Say "N11|InStr(empty,a)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(True, "abc", "b")
    Say "N12|InStr(True,abc,b)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(2.7, "abc", "c")
    Say "N13|InStr(2.7,abc,c)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = InStr(3, "abc", "c", 0)
    Say "N14|InStr(3,abc,c,0)=" & CStr(v) & "|" & CStr(Err.Number)

    Debug.Print "B292-DONE"
End Sub