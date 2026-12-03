Attribute VB_Name = "B628"
Option Explicit

' K385: `Set d.Item("k") = <project class instance>` — the value must be packed as
' a *borrowed* object (AddRef + VT_DISPATCH), not as a bare pointer.
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", 1

    Dim o As New B628Obj
    o.Name = "alpha"
    Set d.Item("k") = o
    Debug.Print "B628A=" & d.Item("k").Name

    Dim p As Object
    Set p = d.Item("k")
    Debug.Print "B628B=" & p.Name

    ' the borrowed reference must survive the source object going away
    Set o = Nothing
    Debug.Print "B628C=" & d.Item("k").Name

    Debug.Print "B628-DONE"
End Sub