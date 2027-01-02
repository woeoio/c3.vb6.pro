Attribute VB_Name = "ModB997Shape"
Option Explicit
Public Sub Main()
    Dim o As Object
    Dim f As Object
    Dim x As Long
    Set f = Forms
    x = f.Count
    Set o = Printer
    Printer.Orientation = 2
    Printer.Zoom = 50
    Printer.DrawStyle = 2
    Printer.DrawMode = 6
    Printer.FillStyle = 6
    Printer.FillColor = vbBlue
    Printer.FontName = "Arial"
    Printer.Line (0, 0)-(100, 100), vbRed, BF
    Printer.Circle (50, 50), 10
    Printer.PSet (5, 5)
    Printer.Print "x"
    o.Print "y"
    o.KillDoc
    x = o.Page
End Sub
