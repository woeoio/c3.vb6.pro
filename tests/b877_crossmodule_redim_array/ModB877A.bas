Attribute VB_Name = "ModB877A"
Option Explicit

Public Type node_format
    x As Long
    y As Long
End Type

' b877: Public dynamic UDT array in a standard module; another module ReDims it
' by bare name. Before the fix Pass 2 treated that ReDim as an implicit local,
' shadowing the global and leaving it NULL for every other module.
Public node() As node_format