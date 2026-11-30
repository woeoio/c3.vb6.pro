Attribute VB_Name = "B287Main"
Option Explicit

' §11.264 (第二百八十二刀): Str 的串槽 / Boolean 槽。
' 读数全部来自真机 P300 (.temp/k264p/real/p300.txt, 27 格)：
'   串槽 = 严格数值解析（vb6_NumVal 的 oleaut32 口径）：数值串原样收（" 5 " ⇒ " 5"）、
'     &H/&O/指数照收（"1e3" ⇒ " 1000"、"&H10" ⇒ " 16"）、非数值串/空串/纯空格/尾部垃圾 ⇒ 13
'     且目标变量不动；Boolean 槽 = "True"/"False"（**没有**前导空格）。
' 本夹具把 P300 那 27 格原样搬过来，逐行钉死。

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
    Dim s As String
    Dim vs As Variant

    Err.Clear: v = Empty
    v = Str("5")
    Debug.Print "S01|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("5.5")
    Debug.Print "S02|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(" 5 ")
    Debug.Print "S03|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("abc")
    Debug.Print "S04|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("")
    Debug.Print "S05|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("  ")
    Debug.Print "S06|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("1e3")
    Debug.Print "S07|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("&H10")
    Debug.Print "S08|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(True)
    Debug.Print "S09|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(Null)
    Debug.Print "S10|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(Empty)
    Debug.Print "S11|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = "5"
    v = Str(vs)
    Debug.Print "S12|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = "abc"
    v = Str(vs)
    Debug.Print "S13|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(123)
    Debug.Print "S14|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(-123)
    Debug.Print "S15|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(1.5)
    Debug.Print "S16|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str$("5")
    Debug.Print "S17|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str("5" & "x")
    Debug.Print "S18|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = 5
    v = Str(vs)
    Debug.Print "S19|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(" -5 ")
    Debug.Print "S20|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: s = "5"
    v = Str(s)
    Debug.Print "S21|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: s = "abc"
    v = Str(s)
    Debug.Print "S22|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(5%)
    Debug.Print "S23|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(-0.5)
    Debug.Print "S24|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Str(False)
    Debug.Print "S25|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = True
    v = Str(vs)
    Debug.Print "S26|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = False
    v = Str(vs)
    Debug.Print "S27|" & Dump(v) & "|" & CStr(Err.Number)

    Debug.Print "B287-DONE"
End Sub