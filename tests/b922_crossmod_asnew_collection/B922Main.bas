Option Explicit
Public Sub Main()
    Dim u As B922User
    Set u = New B922User
    u.AddItem "a"
    u.AddItem "b"
    Debug.Print "B922-COUNT=" & u.ItemCount()
    Debug.Print "B922-DONE"
End Sub