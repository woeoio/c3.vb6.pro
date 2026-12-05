Attribute VB_Name = "B315Main"
' 304th cut (11.285 cont. 2): default member declared on the interface itself
' (IFoo has Attribute Item.VB_UserMemId = 0, CFoo implements it) plus a
' parameterized default member (CArr.Item(i)).
'   named class : c(2) => 20 / c(1) => 10 / bare `v = c` => 449 and target
'                 unchanged / c(3) => 30
'   interface   : f(1) => 10 / f(2) => 20 / bare `v = f` => 449 and target
'                 unchanged / f.Name => CFoo
'   late-bound  : `v = o(1)` (interface impl) => 438, vt=0;
'                 `v = o(2)` (named class with parameterized default) => 3[20]
' VB6Mini's VarType answers 3 for an object-holding Variant, so only vt/value.
Option Explicit

Private Function VT(ByRef v As Variant) As String
    Select Case VarType(v)
    Case 0
        VT = "vt=0"
    Case 2
        VT = "vt=2[" & CStr(v) & "]"
    Case 3
        VT = "vt=3[" & CStr(v) & "]"
    Case 8
        VT = "vt=8[" & CStr(v) & "]"
    Case Else
        VT = "vt=" & CStr(VarType(v))
    End Select
End Function

Private Function RR() As String
    RR = CStr(Err.Number) & "|[" & Err.Description & "]"
End Function

Public Sub Main()
    Dim c As CArr
    Dim f As IFoo
    Dim o As Object
    Dim v As Variant
    Dim n As Long

    On Error Resume Next

    Set c = New CArr
    Err.Clear
    v = c(2)
    Debug.Print "A01|v=c(2) named-class default-with-arg|" & VT(v) & "|" & RR()

    Err.Clear
    n = c(1)
    Debug.Print "A02|n=c(1)|n=" & n & "|" & RR()

    v = 7: Err.Clear
    v = c
    Debug.Print "A03|v=7 v=c(bare, parameterized default)|" & VT(v) & "|" & RR()

    Err.Clear
    Debug.Print "A04|c(3)=" & c(3) & "|" & RR()

    Set f = New CFoo
    Err.Clear
    v = f(1)
    Debug.Print "I01|v=f(1) interface-default|" & VT(v) & "|" & RR()

    Err.Clear
    n = f(2)
    Debug.Print "I02|n=f(2)|n=" & n & "|" & RR()

    v = 7: Err.Clear
    v = f
    Debug.Print "I03|v=7 v=f(bare interface)|" & VT(v) & "|" & RR()

    Err.Clear
    Debug.Print "I05|f.Name|s=[" & f.Name & "]|" & RR()

    Set o = New CFoo
    Err.Clear
    v = o(1)
    Debug.Print "I04|v=o(1) late-bound interface-default|" & VT(v) & "|" & CStr(Err.Number)

    Set o = New CArr
    Err.Clear
    v = o(2)
    Debug.Print "I06|v=o(2) late-bound named class|" & VT(v) & "|" & RR()
End Sub
