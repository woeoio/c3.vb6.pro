Attribute VB_Name = "B306Main"

' 第二百九十六刀 (§11.278)：`Let v2 = v`（Variant 值拷贝）的读值闸 ——
' 第二百九十四刀「仍开着」那条 C10。
' 真机读数（VB6Mini P327，10 格）：
'   · 右值持有对象（Nothing / 活 Collection）⇒ 91 / 450，且**目标槽一个字都不写**
'     （K07/K08/K09：v2 预置 7，报错后仍是 7）；
'   · 普通值（5 / "abc" / Empty / Null）照旧拷贝，不报错；
'   · `v2 = v & "x"` 走 & 站：Nothing ⇒ **13**，目标清成 Empty。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Private Function VT(ByRef q As Variant) As String
    VT = CStr(VarType(q)) & "[" & q & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim v2 As Variant
    Dim o As Collection

    Err.Clear: v = Empty: Set v = Nothing: v2 = Empty
    Err.Clear: v2 = v
    Say "K01|v2=v (Nothing)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: Set o = New Collection: Set v = o: v2 = Empty
    Err.Clear: v2 = v
    Say "K02|v2=v (live)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: v = 5: v2 = Empty
    Err.Clear: v2 = v
    Say "K03|v2=v (5)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: v = "abc": v2 = Empty
    Err.Clear: v2 = v
    Say "K04|v2=v (""abc"")|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: v = Empty: v2 = Empty
    Err.Clear: v2 = v
    Say "K05|v2=v (Empty)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: v = Null: v2 = Empty
    Err.Clear: v2 = v
    Say "K06|v2=v (Null)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: Set v = Nothing: v2 = 7
    Err.Clear: v2 = v
    Say "K07|v2=7 then v2=v (Nothing)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: Set v = o: v2 = 7
    Err.Clear: v2 = v
    Say "K08|v2=7 then v2=v (live)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: Set v = Nothing: v2 = 7
    Err.Clear: Let v2 = v
    Say "K09|Let v2=v (Nothing)|vt=" & VT(v2) & "|err=" & RR()
    Err.Clear: Set v = Nothing: v2 = Empty
    Err.Clear: v2 = v & "x"
    Say "K10|amp (Nothing)|vt=" & VT(v2) & "|err=" & RR()

    Say "B306-DONE"
End Sub
