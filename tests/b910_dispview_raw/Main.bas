Attribute VB_Name = "Main"
Option Explicit
Public Sub Main()
    Dim it As New vkListItem
    Dim col As New clsFastCollection
    col.Add it
    Debug.Print "disp-h=" & CStr(col.Item(1).Height) & "|t=" & CStr(col.Item(1).Text)
End Sub
