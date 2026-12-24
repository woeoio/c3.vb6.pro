Attribute VB_Name = "mm"
Option Explicit

Public gD As Double
Public gS As String
Public gL As Long

Sub Main()
    Dim c As C
    Set c = New C
    Dim src As Variant
    src = 7
    c.Fill src
    Debug.Print "D=" & gD & " S=" & gS & " L=" & gL
End Sub
