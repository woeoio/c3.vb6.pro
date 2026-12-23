Attribute VB_Name = "ModB875"
Option Explicit

' b875: Erase on a dynamic array whose runtime carrier was promoted to 2D by
' ReDim (class member, declared `Dim data() As Long`). Old vb6_EraseArrayVar
' cast the ND carrier to 1D and dereferenced bounds as a data pointer, crashing
' while opening a .node file in CompositionNodes (classFrameBuffer.create).
Public Sub Main()
    Dim c As New clsArr
    c.Fill2D
    Debug.Print "B875-SUM=" & CStr(c.Sum2D())
    c.ClearAndFill1D
    Debug.Print "B875-ONE=" & CStr(c.Get1D(1))
    Debug.Print "B875-DONE"
End Sub