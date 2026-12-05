Attribute VB_Name = "B307Main"

' 第二百九十七刀 (§11.279)：静态 Object 变量进**值站** —— Abs / Int / Fix / Sgn / Hex / Oct / LenB。
' 真机读数（VB6Mini P330 十三格 + P331 十一格预置）：
'   · Nothing ⇒ 91、活对象 ⇒ 450，两个值站交回 0 / 空串；
'   · 但**目标一个字都不写**（P331 预置 d=7 / s="Z" / n=7 / v=7，报错后全还是原值）；
'   · `n = nObj + 1`（二元算术站）仍在「仍开着」：真机 91 + n 不动，改前本仓是 C2036 ——
'     要语句级中止那一套，与本节的值站是两回事，留作下一刀。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim nObj As Object
    Dim lObj As Object
    Dim n As Long
    Dim d As Double
    Dim s As String
    Dim v As Variant
    Set lObj = New Collection

    d = 7
    Err.Clear: d = Abs(nObj)
    Say "B01|Abs(nObj)|d=" & d & "|" & RR()
    d = 7
    Err.Clear: d = Abs(lObj)
    Say "B02|Abs(lObj)|d=" & d & "|" & RR()
    s = "Z"
    Err.Clear: s = Hex(nObj)
    Say "B03|Hex(nObj)|s=[" & s & "]|" & RR()
    s = "Z"
    Err.Clear: s = Hex(lObj)
    Say "B04|Hex(lObj)|s=[" & s & "]|" & RR()
    s = "Z"
    Err.Clear: s = Oct(lObj)
    Say "B05|Oct(lObj)|s=[" & s & "]|" & RR()
    n = 7
    Err.Clear: n = LenB(nObj)
    Say "B06|LenB(nObj)|n=" & n & "|" & RR()
    n = 7
    Err.Clear: n = LenB(lObj)
    Say "B07|LenB(lObj)|n=" & n & "|" & RR()
    n = 7
    Err.Clear: n = Sgn(lObj)
    Say "B08|Sgn(lObj)|n=" & n & "|" & RR()
    d = 7
    Err.Clear: d = Int(nObj)
    Say "B09|Int(nObj)|d=" & d & "|" & RR()
    d = 7
    Err.Clear: d = Fix(lObj)
    Say "B10|Fix(lObj)|d=" & d & "|" & RR()
    v = 7
    Err.Clear: v = Abs(lObj)
    Say "B11|v=7 then v=Abs(lObj)|vt=" & VarType(v) & "[" & v & "]|" & RR()

    Say "B307-DONE"
End Sub