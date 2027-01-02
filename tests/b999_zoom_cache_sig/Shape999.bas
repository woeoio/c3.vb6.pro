Attribute VB_Name = "Shape999"
Option Explicit

Public Sub Main()
    Dim p As StdPicture
    Printer.DrawWidth = 3
    Printer.DrawStyle = 1
    Printer.Line (10, 10)-(200, 10)
    Set p = LoadPicture("red999.bmp")
    Form999.imgZoom.Picture = p
    Form999.imgZoom.Stretch = True
    Form999.imgZoom.Width = 1100
    Form999.imgZoom.Height = 1100
    Unload Form999
    End
End Sub
