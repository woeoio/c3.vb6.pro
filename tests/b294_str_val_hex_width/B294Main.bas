Attribute VB_Name = "B294Main"
Option Explicit

' §11.269/§11.270 (第二百八十七/八十八刀): Str 的串槽、Val 的数值槽、Hex/Oct 的宽度。
' 真机读数（.temp/k268p/real/p310.txt，VB6Mini /make）：这三族的值 C3 已经逐格相同，
' 本夹具的作用是**把读数钉住**（先前只有 Val 的文本面被 b276 覆过，串槽与宽度是未验证的绿）。
'   串槽：Str("abc") / Str("") ⇒ 13（目标不动）；Str("12") = " 12"、Str("1e2") = " 100"；
'         Str(True) = "True"（不是 -1）。
'   数值槽：Val(123) = 123、Val(True) = 0、Val(Empty) = 0、Val(Null) ⇒ 94（目标不动）。
'   宽度：Hex(-1) = FFFF（Integer 档四位）、Hex(CLng(-1)) = FFFFFFFF、Hex(True) = FFFF、
'         Hex(1.5) = 2（先四入后进制）、Oct(1.5) = 2。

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
    v = Str("abc")
    Say "S01|Str(abc)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str("12")
    Say "S02|Str(12str)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str(" 12 ")
    Say "S03|Str(12pad)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str(12)
    Say "S04|Str(12)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str(True)
    Say "S05|Str(True)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str("")
    Say "S06|Str(emptystr)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str("1e2")
    Say "S07|Str(1e2str)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Str(1.5)
    Say "S08|Str(1.5)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Val(123)
    Say "V01|Val(123)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Val(True)
    Say "V02|Val(True)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Val(1.5)
    Say "V03|Val(1.5)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Val(Null)
    Say "V04|Val(Null)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Val(Empty)
    Say "V05|Val(Empty)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = 0
    v = Val(12.5)
    Say "V06|Val(12.5)=" & CStr(v) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Hex(1.5)
    Say "H01|Hex(1.5)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Hex(-1)
    Say "H02|Hex(-1)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Hex(CLng(-1))
    Say "H03|Hex(CLng(-1))=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Hex(True)
    Say "H04|Hex(True)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Oct(1.5)
    Say "H05|Oct(1.5)=" & Q(CStr(v)) & "|" & CStr(Err.Number)

    Debug.Print "B294-DONE"
End Sub