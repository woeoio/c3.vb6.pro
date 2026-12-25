Option Explicit
Public Sub Main()
    Dim h As B924Holder
    Dim obj As Object
    Dim it As B924Item
    Set h = New B924Holder
    Set obj = h
    Set it = New B924Item
    it.V = 42
    obj.Put it
    Debug.Print "B924-H=" & CStr(h.Stored)
    Debug.Print "B924-DONE"
End Sub
