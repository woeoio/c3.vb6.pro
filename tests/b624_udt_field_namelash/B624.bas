Attribute VB_Name = "B624"
Option Explicit

' Fix 381: a UDT field named like a project-level class variable.
'   Private Type Outer624
'       Data As Inner624      '<- field name collides with Public Data As Collection
'   o.Data.v used to be emitted as o.Data->v because the trailing-name fallback
'   resolved the field name "data" to the class variable Data (Dictionary/Collection)
'   -> C2232 "left operand has struct type". A1 keeps the UDT field, A2 reads the
'   colliding class variable, so both readings must survive.
Private Type Inner624
    v As Long
End Type

Private Type Outer624
    tag As Long
    Data As Inner624
End Type

Public Data As Collection

Sub Main()
    Dim o As Outer624

    Set Data = New Collection
    Data.Add 1
    o.tag = 5
    o.Data.v = 42
    Debug.Print "C3ProbeB624-A1=" & CStr(o.Data.v + o.tag)
    Debug.Print "C3ProbeB624-A2=" & CStr(Data.Count)
    Debug.Print "C3ProbeB624-DONE"
End Sub