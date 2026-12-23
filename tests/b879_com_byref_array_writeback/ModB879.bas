Attribute VB_Name = "ModB879"
Option Explicit

' b879: late-bound COM call to a project-class method taking ByRef dynamic array.
' Mirrors CompositionNodes: node(i).kernel.buffer.render_thumbnail node(i).thumbnail(), ...
' The callee Erase()s and ReDims a 2D array; the new descriptor must be written back
' into the caller's array slot (here arr, initially empty, then a second call on an
' existing 1D array).
Public Sub Main()
    Dim obj As Object
    Set obj = New clsWorker

    Dim arr() As Long
    obj.Fill arr(), 2, 3
    Debug.Print "B879-UB1=" & CStr(UBound(arr, 1))
    Debug.Print "B879-UB2=" & CStr(UBound(arr, 2))
    Debug.Print "B879-VAL=" & CStr(arr(1, 2))

    Dim one() As Long
    ReDim one(0 To 4) As Long
    one(4) = 99
    obj.Fill one(), 3, 2
    Debug.Print "B879-REDIM=" & CStr(UBound(one, 1)) & "," & CStr(UBound(one, 2))
    Debug.Print "B879-RVAL=" & CStr(one(2, 1))
    Debug.Print "B879-DONE"
End Sub