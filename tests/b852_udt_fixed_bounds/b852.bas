Attribute VB_Name = "b852"
Option Explicit

Private Const ARR_LB As Long = 1

Type tCode
    Buf(ARR_LB To 272) As Byte
    Tail(2 To 5) As Long
End Type

Sub Main()
    Dim c As tCode
    Dim i As Long
    Dim j As Long
    With c
        i = UBound(.Buf)
        j = LBound(.Buf)
    End With
    Debug.Print CStr(i) & "|" & CStr(j) & "|" & CStr(UBound(c.Tail, 1)) & "|" & CStr(LBound(c.Tail, 1))
End Sub