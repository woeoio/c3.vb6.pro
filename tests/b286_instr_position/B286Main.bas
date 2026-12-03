Attribute VB_Name = "B286Main"
Option Explicit

' §11.263 (第二百八十一刀): InStr 的位置权威。
' 读数全部来自真机 P299 (.temp/k263p/real/p299.txt, 24 格)：
'   三参形永远是 (Start, String1, String2) —— 首参是串就先折 CLng ⇒ 13 Type mismatch；
'   Start 位的换算 = CLng 口径（数值串收、非数值串 13、Null 94、Empty/0/负数 5）；
'   compare 位只认 0/1，其余 5；比较位 Null ⇒ 94。
' 本夹具把 P299 那 24 格原样搬过来，逐行钉死。

Private Function Dump(ByVal v As Variant) As String
    On Error Resume Next
    If IsNull(v) Then
        Dump = "N"
    ElseIf IsEmpty(v) Then
        Dump = "E"
    Else
        Dump = TypeName(v) & ":" & CStr(v)
    End If
    If Err.Number <> 0 Then Dump = Dump & "!e" & CStr(Err.Number)
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim w As Variant

    Err.Clear: v = Empty
    v = InStr("ab", "b")
    Debug.Print "B01|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1, "ab", "b")
    Debug.Print "B02|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("ab", "b", 1)
    Debug.Print "B03|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("ab", Null, 1)
    Debug.Print "B04|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("ab", "b", Null)
    Debug.Print "B05|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1, Null, "b")
    Debug.Print "B06|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(Null, "ab", "b")
    Debug.Print "B07|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1, "ab", Null)
    Debug.Print "B08|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1, "ab", "b", Null)
    Debug.Print "B09|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(Empty, "ab", "b")
    Debug.Print "B10|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(2, "abab", "b")
    Debug.Print "B11|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(2, "abab", "B", 1)
    Debug.Print "B12|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("abc", "c", 1)
    Debug.Print "B13|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: w = "ab"
    v = InStr(w, "b", 1)
    Debug.Print "B14|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: w = 1
    v = InStr(w, "ab", "b")
    Debug.Print "B15|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(0, "ab", "b")
    Debug.Print "B16|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("2", "abab", "b")
    Debug.Print "B17|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1.9, "abab", "b")
    Debug.Print "B18|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(-1, "ab", "b")
    Debug.Print "B19|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(5, "ab", "b")
    Debug.Print "B20|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(1, "abab", "B", 2)
    Debug.Print "B21|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr("abab", "b", 1)
    Debug.Print "B22|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(True, "abab", "b")
    Debug.Print "B23|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = InStr(2, 1234, 3)
    Debug.Print "B24|" & Dump(v) & "|" & CStr(Err.Number)

    Debug.Print "B286-DONE"
End Sub