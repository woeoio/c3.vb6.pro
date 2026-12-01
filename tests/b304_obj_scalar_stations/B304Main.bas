Attribute VB_Name = "B304Main"

' 第二百九十四刀 (§11.276)：Nothing / 活对象进入「取值」站。
' 真机读数（VB6Mini P325，17 格里本夹具收 **14 格**）：
'   · Nothing ⇒ 一律 **91**（Object variable not set），值仍是空档：""、0、False；
'     唯独 `&` 那一站是 **13**（Type mismatch）；
'   · 活对象（Collection）⇒ 一律 **450**，值同样是空档；
'   · 问身份的四枚（IsObject / VarType / TypeName / IsEmpty / IsNull）不报错，照答。
' 未收的三类（`Let v2 = v` 的值拷贝站、`CLng(o)` / `Len(o)` / `If o` 的静态 Object 进标量站）
' 见账里「仍开着」——它们都不在 Variant 载体这一族上。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim o As Object
    Dim s As String
    Dim n As Long
    Dim d As Double
    Dim b As Boolean
    Dim x As Long

    Set v = Nothing

    Err.Clear: s = CStr(v)
    Say "C01|s=CStr(Nothing)|s=[" & s & "]|" & RR()

    Err.Clear: n = CLng(v)
    Say "C02|n=CLng(Nothing)|n=" & n & "|" & RR()

    Err.Clear: d = CDbl(v)
    Say "C03|d=CDbl(Nothing)|d=" & d & "|" & RR()

    Err.Clear: b = CBool(v)
    Say "C04|b=CBool(Nothing)|b=" & b & "|" & RR()

    Err.Clear: s = "x" & v
    Say "C05|s=x & Nothing|s=[" & s & "]|" & RR()

    Err.Clear: s = v & "x"
    Say "C06|s=Nothing & x|s=[" & s & "]|" & RR()

    Err.Clear: n = Len(v)
    Say "C07|n=Len(Nothing)|n=" & n & "|" & RR()

    Err.Clear: x = 0: If v Then x = 1
    Say "C08|If Nothing Then|x=" & x & "|" & RR()

    Err.Clear: x = 0
    Select Case v
        Case Else: x = 9
    End Select
    Say "C09|Select Case Nothing|x=" & x & "|" & RR()

    Err.Clear: b = IsObject(v)
    Say "C11|IsObject(Nothing)|b=" & b & "|" & RR()

    Set o = New Collection

    Err.Clear: s = CStr(o)
    Say "C12|s=CStr(live obj)|s=[" & s & "]|" & RR()

    Err.Clear: s = "x" & o
    Say "C14|s=x & live obj|s=[" & s & "]|" & RR()

    Err.Clear: b = IsObject(o)
    Say "C17|IsObject(live obj)|b=" & b & "|" & RR()

    Say "B304-DONE"
End Sub
