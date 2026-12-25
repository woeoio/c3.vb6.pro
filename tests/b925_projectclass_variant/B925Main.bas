Option Explicit
Public Sub Main()
    Dim it As B925Item
    Dim s As B925Sink
    Dim got As B925Item
    Set it = New B925Item
    it.V = 7
    Set s = New B925Sink
    s.Keep it
    Set it = Nothing
    Set got = s.Stored
    Debug.Print "B925-V=" & CStr(got.V)
    Debug.Print "B925-DONE"
End Sub
