Attribute VB_Name = "B633"
Option Explicit

' 391: late-bound chain  o.Prop.Method("x")  must return the method BSTR,
' not an object pointer silently coerced to "".
Sub Main()
    Dim o As Object
    Set o = New B633Outer
    Debug.Print "C633A=" & o.Inner.Echo("x")
    Dim p As B633Outer
    Set p = New B633Outer
    Debug.Print "C633B=" & p.Inner.Echo("y")
    Dim q As Object
    Set q = New B633Inner
    Debug.Print "C633C=" & q.Echo("z")
    Debug.Print "C633-DONE"
End Sub