Attribute VB_Name = "B288Main"
Option Explicit

' §11.265 (第二百八十三刀): 内置函数的**数值槽**收到 String 实参。
' 读数全部来自真机 P301/P302/P303/P304 (.temp/k265p/real)：
'   串实参按 CLng 那一档严格解析（vb6_NumVal 的 oleaut32 口径）——
'     Space("3")=3 空格、Space(" 3 ")=3 空格、Space("-1")=5、Space("abc")=13；
'     Chr("65")="A"、Chr("abc")=13；Hex("255")="FF"、Oct("8")="10"、Hex("abc")=13；
'     Mid("abcdef","2")="bcdef"、Left("abc","2")="ab"；
'   浮点实参按半到偶收窄 —— Space(2.7)=3 空格（C 截断会答 2）；
'   Variant 串同值 —— Space(vs)/Chr(vs)/Hex(vs) 走既有的 Variant 那一臂；
'   Null ⇒ 94、Empty ⇒ 0 那一档照旧。
' 本夹具把 P304 那 26 格里**不产生 NUL 字符**的 25 格原样搬过来（N20 Chr(Empty) 的串里带 NUL，
' 落盘/采集口径会失真，留在账里当读数），逐行钉死。

Private Function D(ByVal v As Variant) As String
    On Error Resume Next
    If IsNull(v) Then
        D = "N"
    ElseIf IsEmpty(v) Then
        D = "E"
    ElseIf VarType(v) = vbString Then
        D = "String:[" & CStr(v) & "]"
    Else
        D = TypeName(v) & ":" & CStr(v)
    End If
    If Err.Number <> 0 Then D = D & "!e" & CStr(Err.Number)
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim s As String
    Dim vs As Variant

    Err.Clear: v = Empty
    v = Space("3")
    Debug.Print "N01|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space(" 3 ")
    Debug.Print "N02|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space("abc")
    Debug.Print "N03|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space("-1")
    Debug.Print "N04|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space(2.7)
    Debug.Print "N05|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Chr("65")
    Debug.Print "N06|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Chr("abc")
    Debug.Print "N07|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Hex("255")
    Debug.Print "N08|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Oct("8")
    Debug.Print "N09|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Hex("abc")
    Debug.Print "N10|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Mid("abcdef", "2")
    Debug.Print "N11|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Left("abc", "2")
    Debug.Print "N12|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = String(3, "x")
    Debug.Print "N13|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: s = "3"
    v = Space(s)
    Debug.Print "N14|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: s = "65"
    v = Chr(s)
    Debug.Print "N15|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: s = "255"
    v = Hex(s)
    Debug.Print "N16|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space(Null)
    Debug.Print "N17|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Chr(Null)
    Debug.Print "N18|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Space(Empty)
    Debug.Print "N19|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = "3"
    v = Space(vs)
    Debug.Print "N20|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = "65"
    v = Chr(vs)
    Debug.Print "N21|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty: vs = "255"
    v = Hex(vs)
    Debug.Print "N22|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = Abs("5")
    Debug.Print "N23|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = CLng("5.5")
    Debug.Print "N24|" & D(v) & "|" & CStr(Err.Number)

    Err.Clear: v = Empty
    v = IsNumeric("5")
    Debug.Print "N25|" & D(v) & "|" & CStr(Err.Number)

    Debug.Print "B288-DONE"
End Sub