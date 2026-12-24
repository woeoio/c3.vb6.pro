Attribute VB_Name = "mod462b"
Option Explicit

Public gS As String
Public gP As String

Sub Main()
    Dim o As I4
    Set o = New C4
    Dim x As Variant
    x = 1
    o.VByRef x
    If CStr(x) = "WROTE" Then Debug.Print "VR=WROTE" Else Debug.Print "VR=" & CStr(x)
    o.VByVal 2
    o.PA 4, 5, 6
    Debug.Print "SNAP=" & gS & "/" & gP
End Sub
