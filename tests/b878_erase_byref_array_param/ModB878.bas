Attribute VB_Name = "ModB878"
Option Explicit

Private Sub ClearByRef(ByRef p() As Long)
    Erase p()
End Sub

' b878: Erase on a ByRef dynamic array parameter must clear the caller's array
' slot. C signature is vb6_SafeArray1D**; old codegen emitted
' vb6_EraseArrayVar(&p), treating the stack parameter as a descriptor pointer
' (crash in classFrameBuffer.render_thumbnail via COM dispatch on itemOpen_Click).
Public Sub Main()
    Dim arr() As Long
    ReDim arr(0 To 1, 0 To 2) As Long
    arr(1, 2) = 77
    Debug.Print "B878-SET=" & CStr(arr(1, 2))
    ClearByRef arr()
    Dim errNum As Long
    On Error Resume Next
    Dim ub As Long
    ub = UBound(arr, 1)
    errNum = Err.Number
    On Error GoTo 0
    Debug.Print "B878-ERASED=" & CStr(errNum = 9)
    Debug.Print "B878-DONE"
End Sub