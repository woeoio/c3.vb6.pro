Attribute VB_Name = "ModB877"
Option Explicit

' b877: cross-module ReDim on a Public module-level array must target the global
' array, not create a procedure-local implicit array. Mirrors CompositionNodes
' project_read -> ReDim node(...) then view_scale reading moduleGraph.node.
Public Sub Main()
    FillNodes
    Debug.Print "B877-X0=" & CStr(node(0).x)
    Debug.Print "B877-Y2=" & CStr(node(2).y)
    ShrinkNodes
    Debug.Print "B877-KEEP=" & CStr(node(1).x)
    Debug.Print "B877-DONE"
End Sub