Attribute VB_Name = "ModB880"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)

' b880: a multi-dimensional array element passed byref to an As Any Declare must
' pass the address of the real element storage, not the address of a stack copy.
' Mirrors CompositionNodes layout_draw: SetDIBitsToDevice ..., .thumbnail(0, 0), ...
' where .thumbnail is a 2D Long array and Bits is ByRef As Any.
Public Sub Main()
    Dim arr() As Long
    ReDim arr(0 To 1, 0 To 2) As Long
    arr(1, 2) = 123
    Dim src As Long
    src = 456
    CopyMemory arr(1, 2), src, 4
    Debug.Print "B880-ELEM=" & CStr(arr(1, 2))
    Debug.Print "B880-DONE"
End Sub