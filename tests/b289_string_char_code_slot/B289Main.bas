Attribute VB_Name = "B289Main"
Option Explicit

' §11.266 (第二百八十四刀): `String(n, charCode)` 的 charCode 位 —— 这一位要的是**字符**，
' 不是数值。读数全部来自真机 P305 (.temp/k266p/real/p305.txt，VB6Mini /make)：
'   S01 String(3,"xyz")   ⇒ len=3 code=120      （首字符）
'   S02 String(3,"")      ⇒ Err 5               （空串无效调用）
'   S03 String(3,Null)    ⇒ Err 94
'   S04 String(3,Empty)   ⇒ len=3 code=0        （n 个 NUL）
'   S05 65 / S06 65.9 / S07 65.4 ⇒ 65 / 66 / 65 （CInt 半到偶，不是截断）
'   S09 变体串 "x"        ⇒ 120                 （变体也要取首字符，不是当数值折成 0）
'   S10 变体 65 / S11 变体 65.9 ⇒ 65 / 66
'   S12 变体空串          ⇒ Err 5
'   S13 变体 Null         ⇒ Err 94
'   S14 串 "65"           ⇒ 54                  （'6' 的码，不是 65）
'   S15 vbNullChar        ⇒ len=3 code=0        （定长 3 个 NUL）
'   S16 String(0,"")      ⇒ Err 5               （n=0 也要算 charCode）
'   S17 String(0,65)      ⇒ len=0
'   S18 Chr(65) / S19 Mid$ ⇒ 65 / 121
'   S20 变体 Empty        ⇒ 0
'   S22 70000             ⇒ Err 6               （溢出 Integer，不是截成 4464）
'   S23 "A" & "B"         ⇒ 65
'   S24 String(10, 0)     ⇒ len=10 code=0      （计数位里的 "0" 不许被 charCode 那格的替换器吐掉）
' 不收进夹具的两格（属 Chr 越界/代码页族，VB6Mini 自相矛盾，按 MEMORY 归 TwinBASIC 判）：
'   S08 String(3,True) ⇒ 真机答 -1803；S21 String(3,-1) ⇒ 真机答 -1803。

Private Function Probe(ByVal s As String) As String
    On Error Resume Next
    If Len(s) = 0 Then
        Probe = "len=0"
    Else
        Probe = "len=" & CStr(Len(s)) & " code=" & CStr(AscW(Mid$(s, 1, 1)))
    End If
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim vs As Variant
    Dim s As String

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, "xyz"))
    Debug.Print "S01|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, ""))
    Debug.Print "S02|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, Null))
    Debug.Print "S03|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, Empty))
    Debug.Print "S04|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, 65))
    Debug.Print "S05|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, 65.9))
    Debug.Print "S06|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, 65.4))
    Debug.Print "S07|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = "x": v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S09|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = 65: v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S10|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = 65.9: v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S11|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = "": v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S12|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = Null: v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S13|" & v & "|" & CStr(Err.Number)

    Err.Clear: s = "65": v = "ZZZ"
    v = Probe(String(3, s))
    Debug.Print "S14|" & v & "|" & CStr(Err.Number)

    Err.Clear: s = vbNullChar: v = "ZZZ"
    v = Probe(String(3, s))
    Debug.Print "S15|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(0, ""))
    Debug.Print "S16|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(0, 65))
    Debug.Print "S17|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, Chr(65)))
    Debug.Print "S18|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, Mid$("xyz", 2)))
    Debug.Print "S19|" & v & "|" & CStr(Err.Number)

    Err.Clear: vs = Empty: v = "ZZZ"
    v = Probe(String(3, vs))
    Debug.Print "S20|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, 70000))
    Debug.Print "S22|" & v & "|" & CStr(Err.Number)

    Err.Clear: v = "ZZZ"
    v = Probe(String(3, "A" & "B"))
    Debug.Print "S23|" & v & "|" & CStr(Err.Number)

    ' S24: 计数位里含 "0" 而 charCode 位也是 "0" —— 按子串替换会把 10 撕成 1<wrap>。
    Err.Clear: v = "ZZZ"
    v = Probe(String(10, 0))
    Debug.Print "S24|" & v & "|" & CStr(Err.Number)

    Debug.Print "B289-DONE"
End Sub