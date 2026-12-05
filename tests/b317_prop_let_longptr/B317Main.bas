Attribute VB_Name = "B317Main"
' Cut 305 follow-up (11.287): `Property Let x(ByRef v As LongPtr)` used to be
' called with a bare value (o.Ptr = 12345 -> prop_let_Ptr(o, 12345)) while the
' generated C parameter is `intptr_t*`. The callee dereferenced 12345 as an
' address, so the real cTaskDialog sample died with 0xC0000005 as soon as it
' ran `.IconMain = IDI_ERROR` (-3) inside a With block: packLetValueArg had no
' LongPtr arm and fell through to `return val`.
' Golden readings come from VB6Mini /make (exit=0); x64 == x86.
Option Explicit

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    On Error Resume Next
    Dim o As New B317Cls
    Dim q As LongPtr
    q = 12345
    o.Ptr = q
    Say "A01|direct ByRef LongPtr|" & CStr(o.Ptr) & "|" & CStr(o.Ptr = 12345)

    With o
        .N = 7
        .Ptr = 987654321
        .HwndVal = -3
    End With
    Say "A02|with literal -3 (crash shape)|" & CStr(o.Ptr) & "|" & CStr(o.HwndVal) & "|" & CStr(o.N)

    Say "A03|method ByRef LongPtr|" & CStr(o.EchoPtr(q)) & "|" & CStr(Err.Number)

    o.Ptr = o.Ptr + 1
    Say "A04|read-modify-write|" & CStr(o.Ptr) & "|" & CStr(Err.Number)

    Say "B317Main-DONE"
End Sub
