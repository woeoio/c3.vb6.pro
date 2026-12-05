Attribute VB_Name = "B285Main"
Option Explicit

' §11.262 (第二百八十刀): Like / Format / Str(Variant) 的 Null 传播。
' 读数全部来自真机 P296/P297 (.temp/k260p/real/p296.txt、.temp/k262p/real2/p297.txt)。
' 本夹具只放**已对齐**的那些格；InStr 三参形 (真机 B3/B4 = 13) 还没接，留在账里当欠格。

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
    Dim v2 As Variant
    Dim b As Boolean
    Dim r As String

    ' ---- A: Like 的 Null 传播（真机 P296 A1..A10） ----
    Err.Clear: v = Empty
    v = ("a" Like Null)
    Debug.Print "A1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = (Null Like "a")
    Debug.Print "A2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: b = False
    b = ("a" Like Null)
    Debug.Print "A3|" & CStr(b) & "|" & CStr(Err.Number)

    Err.Clear: r = Empty
    If ("a" Like Null) Then
        r = "T"
    Else
        r = "F"
    End If
    Debug.Print "A4|" & r & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Not ("a" Like Null)
    Debug.Print "A5|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = (("a" Like Null) And True)
    Debug.Print "A6|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = ("ab" Like "a*")
    Debug.Print "A7|" & Dump(v) & "|" & CStr(Err.Number)

    ' ---- C: Format 的 Null（真机 P296 C1..C6 / P297 F1..F4） ----
    Err.Clear: v = Empty
    v = Format(Null)
    Debug.Print "C1|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format(5, Null)
    Debug.Print "C2|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format(Null, Null)
    Debug.Print "C3|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format$(Null)
    Debug.Print "C4|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format("abc", "0")
    Debug.Print "C5|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format(5, "0")
    Debug.Print "C6|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format(5, "")
    Debug.Print "C7|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Format(Null, "0")
    Debug.Print "C8|" & Dump(v) & "|" & CStr(Err.Number)

    ' ---- D: Str(变体槽) 按子类型出字（真机 P296 D5..D10） ----
    Err.Clear: v = Empty: v2 = Null
    v = Str(v2)
    Debug.Print "D5|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v2 = 5
    v = Str(v2)
    Debug.Print "D6|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v2 = 1.5
    v = Str(v2)
    Debug.Print "D7|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v2 = Empty
    v = Str(v2)
    Debug.Print "D8|" & Dump(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: v2 = True
    v = Str(v2)
    Debug.Print "D9|" & Dump(v) & "|" & CStr(Err.Number)

    ' ---- E: 比较位上的 Null 传播（真机 P296 E1..E4） ----
    Err.Clear: r = Empty
    If StrComp(Null, "a") Then
        r = "T"
    Else
        r = "F"
    End If
    Debug.Print "E1|" & r & "|" & CStr(Err.Number)

    Err.Clear: r = Empty
    If InStr(Null, "b") Then
        r = "T"
    Else
        r = "F"
    End If
    Debug.Print "E2|" & r & "|" & CStr(Err.Number)

    Err.Clear: r = Empty
    If Str(Null) = "" Then
        r = "T"
    Else
        r = "F"
    End If
    Debug.Print "E3|" & r & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = (StrComp(Null, "a") = 0)
    Debug.Print "E4|" & Dump(v) & "|" & CStr(Err.Number)
End Sub