Option Explicit

Public Sub Main()
    Dim o As B923Addr
    Set o = New B923Addr
    Debug.Print "B923-VAL=" & o.InvokeViaThunk()
    Debug.Print "B923-DONE"
End Sub