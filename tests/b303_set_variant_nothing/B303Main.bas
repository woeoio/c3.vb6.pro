Attribute VB_Name = "B303Main"

Private Type TU
    v As Variant
    n As Long
End Type

' 第二百九十三刀 (§11.275)：`Set <Variant> = Nothing` 的表示。
' 真机读数（VB6Mini P323，11 格）：真槽 / 数组元素 / UDT 的 Variant 成员三形都是
' VT=9、IsEmpty=False、IsObject=True、`v Is Nothing`=True、TypeName="Nothing"；`Error v` ⇒ 91。
' 改前只清成 Empty（VT=0）⇒ VarType 答 0、`Error v` 答 5。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim a(1) As Variant
    Dim u As TU
    Dim o As Object

    Say "A1|fresh|VT=" & VarType(v) & "|IsEmpty=" & IsEmpty(v) & "|IsObject=" & IsObject(v)

    Set v = Nothing
    Say "A2|Nothing|VT=" & VarType(v) & "|IsEmpty=" & IsEmpty(v) & "|IsNull=" & IsNull(v) & "|IsObject=" & IsObject(v)

    Say "A3|Nothing Is Nothing -> " & CStr(v Is Nothing)

    Err.Clear: Say "A4|TypeName -> " & TypeName(v) & "|" & RR()

    Err.Clear: Error v
    Say "A5|Error Nothing|" & RR()

    Set v = New Collection
    Say "A6|live again|VT=" & VarType(v) & "|IsNothing=" & CStr(v Is Nothing) & "|" & TypeName(v)

    Set v = Nothing
    Say "A7|Nothing again|VT=" & VarType(v) & "|IsNothing=" & CStr(v Is Nothing)

    Set a(1) = Nothing
    Say "A8|array elem Nothing|VT=" & VarType(a(1)) & "|IsEmpty=" & IsEmpty(a(1))

    Set u.v = Nothing
    Say "A9|udt member Nothing|VT=" & VarType(u.v) & "|IsEmpty=" & IsEmpty(u.v)

    Set v = New Collection
    Err.Clear: Say "A10|TypeName live|" & TypeName(v) & "|" & RR()

    Set o = Nothing
    Say "A11|object nothing -> " & CStr(o Is Nothing)

    Say "B303-DONE"
End Sub
