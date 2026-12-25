Option Explicit
Public Sub Main()
    Dim s As B927Sink
    Set s = New B927Sink
    Set s.Src = New B927Source
    s.Src.Fire 7
    Debug.Print "B927-GOT=" & CStr(s.Got)
    Debug.Print "B927-DONE"
End Sub
