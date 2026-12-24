Attribute VB_Name = "B894"
Option Explicit

Public Type TItem
    End As Long
    ID As Long
End Type

Sub Main()
    Dim i As Long, j As Long, n As Long
    For i = 1 To 3
        For j = 1 To 4
            n = n + 1
        Next j, i
    Debug.Print "B894-COMBINED=" & (n = 12)
    n = n + 10
    Debug.Print "B894-TAIL=" & (n = 22)

    n = 0
    For i = 1 To 2
        For j = 1 To 3
            n = n + 1
        Next j, i
    If n = 6 Then
        Debug.Print "B894-IFAFTER=True"
    End If

    Dim it As TItem
    n = 0
    For it.ID = 1 To 4
        n = n + it.ID
    Next
    Debug.Print "B894-FORUDT=" & (n = 10 And it.ID = 5)
    it.End = 7
    Debug.Print "B894-ENDFIELD=" & (it.End = 7)
    Debug.Print "B894-DONE"
End Sub