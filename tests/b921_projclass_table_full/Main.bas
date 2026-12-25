Attribute VB_Name = "Main"
Option Explicit
Public Sub Main()
    Dim hold(600) As vkListItem
    Dim i As Long
    For i = 0 To 600
        Set hold(i) = New vkListItem
    Next
    Dim target As New vkListItem
    target.Height = 77
    target.Text = "late-600"
    Dim col As New clsFastCollection
    col.Add target
    Debug.Print "B921=" & CStr(col.Item(1).Height) & "|" & col.Item(1).Text
    Debug.Print "B921-DONE"
End Sub