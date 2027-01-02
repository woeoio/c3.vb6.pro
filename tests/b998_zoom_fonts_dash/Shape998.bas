Attribute VB_Name = "ModB998Shape"
Option Explicit
Public Sub Main()
    Dim p As StdPicture
    Dim o As Object
    Set p = LoadPicture("")
    Printer.DrawWidth = 3
    Printer.DrawStyle = 1
    Printer.Line (10, 10)-(200, 10)
    Printer.Circle (50, 50), 20
    Set o = Printer
    o.DrawStyle = 4
    o.Zoom = 50
End Sub
