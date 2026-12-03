Attribute VB_Name = "B301Main"

' 第二百九十二刀 (§11.274)：Error 语句收 **对象** 实参。
' 真机读数（VB6Mini P319 X06/X07、P319B R6..R8、P321 A4/A6）：
'   · 活的 Collection（`Dim o As Object: Set o = New Collection`）⇒ **450**
'     （Wrong number of arguments or invalid property assignment）；
'   · Nothing（`Dim o As Object` 未赋值 / `Set o = Nothing`）⇒ **91**
'     （Object variable or With block variable not set）；
'   · Variant 里装着同一个对象 ⇒ 与对象变量同数（450）；
'   · 两档都**不**进号门 —— 对象不是"数值 0"，旧发码对 Variant(obj) 走
'     vb6_VariantConvNum ⇒ 0 ⇒ 5，对 `Error <Object 变量>` 直接 `(double)(void*)` 编不过。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim o As Object
    Dim v As Variant

    Set o = New Collection
    Err.Clear: Error o
    Say "O01|live object vs Error|" & RR()

    Err.Clear: Error o
    Say "O02|live object again (no state)|" & RR()

    Set v = o
    Say "O03|VarType(v)=" & VarType(v)
    Err.Clear: Error v
    Say "O04|Variant(obj) vs Error|" & RR()

    Set o = Nothing
    Err.Clear: Error o
    Say "O05|object Nothing vs Error|" & RR()

    Say "B301-DONE"
End Sub
