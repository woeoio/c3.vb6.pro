VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsArr"
Option Explicit

' Class-member dynamic array promoted to 2D by ReDim in another method:
' Erase must dispatch on runtime rank (vb6_SafeArrayND), not the 1D declaration.
' ClearAndFill1D is declared before Fill2D so codegen sees Erase before any
' ReDim rank info and emits vb6_EraseArrayVar(&me->data) (the 1D path).
Private data() As Long

Public Sub ClearAndFill1D()
    Erase data()
    ReDim data(0 To 1)
    data(1) = 9
End Sub

Public Function Get1D(ByVal i As Long) As Long
    Get1D = data(i)
End Function

Public Sub Fill2D()
    ReDim data(0 To 1, 0 To 2)
    data(0, 0) = 11
    data(1, 2) = 22
End Sub

Public Function Sum2D() As Long
    Dim i As Long, j As Long
    Sum2D = 0
    For i = 0 To 1
        For j = 0 To 2
            Sum2D = Sum2D + data(i, j)
        Next j
    Next i
End Function