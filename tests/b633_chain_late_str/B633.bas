Attribute VB_Name = "B633"
Option Explicit

' 391: late-bound chain o.Prop.Method must yield the method BSTR.
' 393: the same chain assigned into a String variable must yield it too.
Sub Main()
    Dim o As Object
    Set o = New B633Outer
    Debug.Print "C633A=" & o.Inner.Echo("x")
    Dim s As String
    s = o.Inner.Echo("w")
    Debug.Print "C633D=" & s
    Dim q As Object
    Set q = New B633Inner
    Debug.Print "C633C=" & q.Echo("z")
    Debug.Print "C633-DONE"
End Sub
