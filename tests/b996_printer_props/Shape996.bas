Attribute VB_Name = "ModB996Shape"
Option Explicit
Public Sub Main()
    Dim o As Object
    Dim f As StdFont
    Dim f2 As New StdFont
    Dim s As String
    Dim x As Long
    Set o = Printer
    x = Printer.Page
    x = Printer.FontCount
    s = Printer.Fonts(0)
    s = Printer.DriverName
    x = Printer.TwipsPerPixelX
    x = Printer.TwipsPerPixelY
    Printer.FontName = "Arial"
    s = Printer.FontName
    Printer.FontSize = 12
    x = Printer.FontSize
    Printer.FontBold = True
    Printer.FontItalic = True
    Printer.FontStrikethru = True
    Printer.FontUnderline = True
    Printer.FontTransparent = False
    x = Printer.FontBold
    Printer.DrawStyle = 2
    Printer.FillStyle = 0
    Printer.FillColor = vbBlue
    Printer.DrawMode = 6
    Printer.DrawWidth = 3
    Printer.ForeColor = vbRed
    x = Printer.DrawStyle
    x = Printer.FillStyle
    x = Printer.FillColor
    x = Printer.DrawMode
    Printer.Orientation = 2
    Printer.PaperSize = 5
    Printer.Zoom = 150
    Printer.PaperBin = 1
    Printer.ColorMode = 2
    Printer.Duplex = 1
    Printer.TrackDefault = False
    Printer.RightToLeft = False
    x = Printer.Orientation
    Printer.Scale (0, 0)-(100, 100)
    Printer.Scale
    Printer.ScaleLeft = 1
    Printer.ScaleTop = 2
    Printer.ScaleWidth = 100
    Printer.ScaleHeight = 50
    Printer.ScaleMode = 3
    x = Printer.ScaleLeft
    x = Printer.ScaleWidth
    x = Printer.ScaleMode
    Set f = Printer.Font
    Printer.Font.Size = 10
    Set Printer.Font = f2
    x = o.Page
    x = o.FontCount
    s = o.Fonts(0)
    s = o.DriverName
    x = o.TwipsPerPixelX
    x = o.TwipsPerPixelY
    o.FontName = "Arial"
    s = o.FontName
    o.FontSize = 12
    x = o.FontSize
    o.FontBold = True
    x = o.FontBold
    o.Orientation = 2
    x = o.Orientation
    o.ScaleLeft = 1
    x = o.ScaleLeft
    o.Scale (0, 0)-(10, 10)
    o.Scale
    o.Font = f2
    Set f = o.Font
End Sub
