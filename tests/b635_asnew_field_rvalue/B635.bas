Attribute VB_Name = "B635"
Option Explicit

' 392: As New project-class field must lazily instantiate on every rvalue read,
' while lvalue paths (Set o.Field = ... / o.Field = ...) keep working.
Sub Main()
    Dim o As B635Outer
    Set o = New B635Outer
    Debug.Print "B635A=[" & o.Inner.Echo("x") & "]"
    Dim t As B635Inner
    Set t = o.Inner
    Debug.Print "B635B=[" & t.Echo("y") & "]"
    Debug.Print "B635C=[" & o.InnerFieldEcho("z") & "]"
    Set o.Inner = Nothing
    Debug.Print "B635D=[" & o.Inner.Echo("w") & "]"
    o.Count = 7
    Debug.Print "B635E=[" & o.Count & "]"
    Set o.Inner = New B635Inner
    Debug.Print "B635F=[" & o.Inner.Echo("v") & "]"
    Debug.Print "B635-DONE"
End Sub