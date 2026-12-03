Attribute VB_Name = "B316Main"
' 305th cut (11.286): two codegen holes found while compiling the real-world
' cTaskDialog project (D:\vb_yqt4qPac\cTaskDialog64-main\cTaskDialog.vbp).
'   A) VBA submodule qualified builtins: `VBA.DateTime.Day(dt)` is a three-part
'      path (VBA . DateTime . Day). C3 used to fold only `VBA.Interaction.*`,
'      so DateTime/Strings/Conversion went to the host pseudo-object fallback
'      and emitted `vb6_VBA_DateTime.Day(...)` -> C2065 (31 sites there).
'   B) Const chain: `Private Const B = (A + 1)` where A is a sibling Const.
'      A was not in the symbol table with hasConstValue, so the sum fell back
'      to Variant arithmetic -> VARIANT struct -> `Select Case NM.code`
'      compared a struct (C2088/C2440).
' Golden readings come from VB6Mini /make P348 (exit=0), x64 == x86.
Option Explicit

Private Const H_BASE = (0 - 760&)
Private Const B_DTN = (H_BASE + 1)
Private Const B_OR = (H_BASE + 999&)

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function DTS() As String
    Dim dt As Date
    dt = DateSerial(2024, 3, 5) + TimeSerial(7, 8, 9)
    DTS = CStr(VBA.DateTime.Year(dt)) & "/" & CStr(VBA.DateTime.Month(dt)) & "/" & _
          CStr(VBA.DateTime.Day(dt)) & " " & CStr(VBA.DateTime.Hour(dt)) & ":" & _
          CStr(VBA.DateTime.Minute(dt)) & ":" & CStr(VBA.DateTime.Second(dt))
End Function

Public Sub Main()
    On Error Resume Next
    Say "A01|VBA.DateTime.*|" & DTS() & "|0"
    Say "A02|VBA.Strings.Mid/VBA.Conversion.CInt|" & VBA.Strings.Mid("abcdef", 2, 3) & "|" & CStr(VBA.Conversion.CInt("42")) & "|0"

    Dim k As Long
    k = H_BASE + 1
    Select Case k
    Case B_DTN
        Say "A03|Select Case sibling-const chain|hit|" & CStr(Err.Number)
    Case Else
        Say "A03|Select Case sibling-const chain|miss|" & CStr(Err.Number)
    End Select

    Say "A04|const arithmetic|" & CStr(B_OR - H_BASE) & "|" & CStr(Err.Number)
    Say "B316Main-DONE"
End Sub
