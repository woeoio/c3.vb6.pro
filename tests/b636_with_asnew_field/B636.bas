Attribute VB_Name = "B636"
Option Explicit

' 396: With body `.Inner` is a read point for As New fields; only the target
' side of Set/.field = is lvalue evaluation. RHS reads must lazily instantiate.
Sub Main()
    Dim o As B636Outer
    Set o = New B636Outer
    With o
        Debug.Print "B636A=[" & .Inner.Bump() & "]"
        Debug.Print "B636B=[" & .Inner.Bump() & "]"
        Dim t As B636Inner
        Set t = .Inner
        Debug.Print "B636C=[" & t.Bump() & "]"
        .Count = 5
        Debug.Print "B636D=[" & .Count & "]"
        Dim v As Long
        v = .Inner.Bump()
        Debug.Print "B636E=[" & v & "]"
        Set .Inner = Nothing
        Debug.Print "B636F=[" & .Inner.Bump() & "]"
        Set .Inner = Nothing
        v = .Inner.Bump()
        Debug.Print "B636G=[" & v & "]"
    End With
    Set o.Inner = Nothing
    Debug.Print "B636H=[" & o.Inner.Bump() & "]"
    Debug.Print "B636-DONE"
End Sub