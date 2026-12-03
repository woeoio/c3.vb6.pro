Attribute VB_Name = "B308Main"

' 第二百九十八刀 (§11.280)：二元算术站里的**静态 Object 操作数** ——
' `+ - * / \ Mod ^`、一元 `-`、比较、`&`。真机读数（VB6Mini P333，14 格，目标预置非零）：
'   · `nObj`(Nothing) ⇒ 91、`lObj`(活 Collection) ⇒ 450；
'   · 目标一个字都不写：n=7 / d=7 / s="Z" / v=vt=2[7] / b=True 全部原样；
'   · 改前本仓把这些操作数当数值用：`vb6_ChkLong((nObj + 1))` C2036、
'     `(lObj * 2)` C2296、`vb6_Num_Div((double)(lObj), …)` C2440、`(-lObj)` C2171。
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
    Dim b As Boolean
    Dim v As Variant
    Set lObj = New Collection

    n = 7
    Err.Clear: n = nObj + 1
    Say "C01|nObj + 1|n=" & n & "|" & RR()
    n = 7
    Err.Clear: n = lObj + 1
    Say "C02|lObj + 1|n=" & n & "|" & RR()
    n = 7
    Err.Clear: n = 1 + lObj
    Say "C03|1 + lObj|n=" & n & "|" & RR()
    d = 7
    Err.Clear: d = lObj * 2
    Say "C04|lObj * 2|d=" & d & "|" & RR()
    d = 7
    Err.Clear: d = nObj * 2
    Say "C05|nObj * 2|d=" & d & "|" & RR()
    d = 7
    Err.Clear: d = lObj - 1
    Say "C06|lObj - 1|d=" & d & "|" & RR()
    d = 7
    Err.Clear: d = lObj / 2
    Say "C07|lObj / 2|d=" & d & "|" & RR()
    n = 7
    Err.Clear: n = lObj \ 2
    Say "C08|lObj \\ 2|n=" & n & "|" & RR()
    n = 7
    Err.Clear: n = lObj Mod 2
    Say "C09|lObj Mod 2|n=" & n & "|" & RR()
    d = 7
    Err.Clear: d = lObj ^ 2
    Say "C10|lObj ^ 2|d=" & d & "|" & RR()
    s = "Z"
    Err.Clear: s = nObj & "x"
    Say "C11|nObj & x|s=[" & s & "]|" & RR()
    v = 7
    Err.Clear: v = lObj * 2
    Say "C12|v=7 then lObj*2|vt=" & VarType(v) & "[" & v & "]|" & RR()
    n = 7
    Err.Clear: n = -lObj
    Say "C13|-lObj|n=" & n & "|" & RR()
    b = True
    Err.Clear: b = (lObj = 1)
    Say "C14|lObj = 1|b=" & b & "|" & RR()

    Say "B308-DONE"
End Sub