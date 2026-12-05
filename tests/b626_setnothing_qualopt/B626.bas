Attribute VB_Name = "B626"
Option Explicit

' K383: Set statement with non-lvalue targets + class field As New +
' module-qualified call whose Optional tail must be forwarded.
Sub Main()
    Dim it As New B626Inner
    Dim bag As New B626Bag
    Dim d As Object

    it.Name = "alpha"
    it.Add 1
    it.Add 2

    ' (3) class field `Private m_Col As New Collection` instantiated lazily
    Debug.Print "B626E=" & it.Count

    ' (4) qualified call: class has same-named Version, std module owns params
    Debug.Print "B626C=" & it.Version(it)
    Debug.Print "B626D=" & it.Version

    ' (1) `Set bag(k) = Nothing` where the target text is a property Get call
    Set bag(1) = it
    Debug.Print "B626A=" & bag.Sets
    Set bag(1) = Nothing
    Debug.Print "B626B=" & bag.Sets

    ' (2) late-bound member as Set target: vb6_VariantFromComResult(vb6_ComCall(...))
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", it
    Set d.Item("k") = d
    Debug.Print "B626F=" & d.Item("k").Count & "/" & d.Count

    Debug.Print "B626-DONE"
End Sub