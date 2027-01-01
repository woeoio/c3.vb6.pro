Attribute VB_Name = "B982UdtNdArrayCopy"
' b982 regression: UDT deep copy (vb6_udtcpy_*) whose dynamic array member is a
' multi-dimensional array (2D Long()). This is the shape of ucAniGIF's
' ColorTableSTRCUT.Tables() used by Grayscale Cheetah: CacheColorTables and
' RestoreColorTables copy/overwrite the UDT, and the clone must follow
' vb6_SafeArrayND layout instead of the 1D descriptor (else totalElements is
' dereferenced as the data pointer -> 0xC0000005).
Option Explicit

Private Type TColorTables
    Index As Long
    Tables() As Long
End Type

Sub Main()
    Dim a As TColorTables, b As TColorTables
    ReDim a.Tables(0 To 3, 0 To 1)
    a.Tables(0, 0) = 11
    a.Tables(3, 0) = 22
    a.Tables(0, 1) = 33
    a.Tables(3, 1) = 44
    a.Index = 1

    b = a
    a.Tables(0, 0) = 99
    Debug.Print "B982-CLONE=" & b.Tables(0, 0) & "," & b.Tables(3, 1)

    ' b already holds an ND carrier: overwrite must clone then ND-destroy old dst
    b = a
    Debug.Print "B982-OVERWRITE=" & b.Tables(0, 0) & "," & b.Tables(3, 1)
    Debug.Print "B982-DONE"
End Sub
