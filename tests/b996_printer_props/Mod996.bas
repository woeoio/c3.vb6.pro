Attribute VB_Name = "ModB996"
Option Explicit

' b996: _Printer remaining read-only props + Scale custom coordinate system +
' Font*/drawing/setup properties, static (Printer.<m>) and late-bound (o.<m>).
Public Sub Main()
    Dim g As VB.Global
    Dim o As Object
    Dim s As String, s2 As String
    Dim x As Long
    Dim d As Double
    Dim f As StdFont
    Dim f2 As New StdFont
    Dim ok As Boolean

    On Error Resume Next
    Set g = VB.Global
    Set o = Printer
    ok = True

    ' --- read-only properties ---
    Err.Clear
    Debug.Print "B996-PAGE=" & CStr(Printer.Page = o.Page) & "|" & CStr(g.Printer.Page = o.Page) _
        & "|" & CStr(Printer.Page >= 1) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B996-FCNT=" & CStr(Printer.FontCount = o.FontCount) _
        & "|" & CStr(g.Printer.FontCount = Printer.FontCount) _
        & "|" & CStr(Printer.FontCount >= 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    s = Printer.DriverName
    s2 = o.DriverName
    Debug.Print "B996-DRV=" & CStr(s = s2) & "|" & CStr(g.Printer.DriverName = s) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B996-TPX=" & CStr(Printer.TwipsPerPixelX = o.TwipsPerPixelX) _
        & "|" & CStr(Printer.TwipsPerPixelX > 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B996-TPY=" & CStr(Printer.TwipsPerPixelY = o.TwipsPerPixelY) _
        & "|" & CStr(Printer.TwipsPerPixelY > 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    s = Printer.Fonts(0)
    s2 = o.Fonts(0)
    Debug.Print "B996-FONTS=" & CStr(s = s2) & "|" & CStr(g.Printer.Fonts(0) = s) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B996-FONTSX=" & CStr(Len(Printer.Fonts(-1)) = 0) & "|" & CStr(Len(o.Fonts(-1)) = 0) _
        & "|" & CStr(Err.Number = 0)

    ' --- Scale custom coordinate system ---
    Err.Clear
    Printer.ScaleMode = 1
    Printer.ScaleWidth = 200
    Printer.ScaleHeight = 100
    Printer.ScaleLeft = 10
    Printer.ScaleTop = 20
    Debug.Print "B996-SSET=" & CStr(Printer.ScaleMode = 0) & "|" & CStr(Printer.ScaleLeft = 10) _
        & "|" & CStr(Printer.ScaleTop = 20) & "|" & CStr(Printer.ScaleWidth = 200) _
        & "|" & CStr(Printer.ScaleHeight = 100) & "|" & CStr(Err.Number = 0)
    Debug.Print "B996-SLATE=" & CStr(o.ScaleMode = 0) & "|" & CStr(o.ScaleLeft = 10) _
        & "|" & CStr(o.ScaleTop = 20) & "|" & CStr(o.ScaleWidth = 200) _
        & "|" & CStr(o.ScaleHeight = 100) & "|" & CStr(g.Printer.ScaleLeft = 10) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Printer.Scale (0, 0)-(240, 120)
    Debug.Print "B996-SCALE=" & CStr(Printer.ScaleMode = 0) & "|" & CStr(Printer.ScaleLeft = 0) _
        & "|" & CStr(Printer.ScaleTop = 0) & "|" & CStr(Printer.ScaleWidth = 240) _
        & "|" & CStr(Printer.ScaleHeight = 120) & "|" & CStr(Err.Number = 0)
    Err.Clear
    o.Scale (5, 6)-(25, 16)
    Debug.Print "B996-SCALEL=" & CStr(o.ScaleMode = 0) & "|" & CStr(o.ScaleLeft = 5) _
        & "|" & CStr(o.ScaleTop = 6) & "|" & CStr(o.ScaleWidth = 20) _
        & "|" & CStr(o.ScaleHeight = 10) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Printer.Scale
    Debug.Print "B996-SRST=" & CStr(Printer.ScaleMode = 1) & "|" & CStr(Printer.ScaleLeft = 0) _
        & "|" & CStr(Printer.ScaleTop = 0) & "|" & CStr(Printer.ScaleWidth = o.ScaleWidth) _
        & "|" & CStr(Err.Number = 0)
    Err.Clear
    o.Scale
    Debug.Print "B996-SRSTL=" & CStr(o.ScaleMode = 1) & "|" & CStr(o.ScaleLeft = 0) _
        & "|" & CStr(Printer.ScaleMode = 1) & "|" & CStr(Err.Number = 0)

    ' --- Font properties + shared StdFont object ---
    Err.Clear
    Printer.FontName = "Courier New"
    Debug.Print "B996-FNM=" & CStr(Printer.FontName = "Courier New") _
        & "|" & CStr(o.FontName = "Courier New") & "|" & CStr(Err.Number = 0)
    Err.Clear
    o.FontName = "Arial"
    Debug.Print "B996-FNML=" & CStr(Printer.FontName = "Arial") _
        & "|" & CStr(g.Printer.FontName = "Arial") & "|" & CStr(Err.Number = 0)
    Printer.FontSize = 14
    Debug.Print "B996-FSZ=" & CStr(Printer.FontSize = 14) & "|" & CStr(o.FontSize = 14) _
        & "|" & CStr(CLng(Printer.FontSize) = 14) & "|" & CStr(Err.Number = 0)
    Printer.FontBold = True
    Printer.FontItalic = True
    Printer.FontUnderline = True
    Printer.FontStrikethru = True
    Printer.FontTransparent = False
    Debug.Print "B996-FB=" & CStr(Printer.FontBold = True) & "|" & CStr(o.FontBold = True) _
        & "|" & CStr(Printer.FontItalic = True) & "|" & CStr(o.FontItalic = True) _
        & "|" & CStr(Printer.FontUnderline = True) & "|" & CStr(o.FontUnderline = True) _
        & "|" & CStr(Printer.FontStrikethru = True) & "|" & CStr(o.FontStrikethru = True) _
        & "|" & CStr(Printer.FontTransparent = False) & "|" & CStr(o.FontTransparent = False) _
        & "|" & CStr(Err.Number = 0)
    Err.Clear
    Set f = Printer.Font
    Debug.Print "B996-FOBJ=" & CStr(Not f Is Nothing) & "|" & CStr(f.Name = "Arial") _
        & "|" & CStr(CLng(f.Size) = 14) & "|" & CStr(f.Bold = True) & "|" & CStr(Err.Number = 0)
    f.Size = 9
    Debug.Print "B996-FOBJ2=" & CStr(CLng(Printer.FontSize) = 9) & "|" & CStr(CLng(o.FontSize) = 9) _
        & "|" & CStr(Err.Number = 0)
    Printer.Font.Size = 11
    Debug.Print "B996-FOBJ3=" & CStr(CLng(Printer.FontSize) = 11) & "|" & CStr(CLng(o.FontSize) = 11) _
        & "|" & CStr(Err.Number = 0)
    f2.Name = "Times New Roman"
    f2.Size = 12
    Set Printer.Font = f2
    Debug.Print "B996-FSET=" & CStr(Printer.FontName = "Times New Roman") _
        & "|" & CStr(CLng(Printer.FontSize) = 12) & "|" & CStr(Err.Number = 0)
    Set o.Font = f2
    Debug.Print "B996-FSETL=" & CStr(o.FontName = "Times New Roman") _
        & "|" & CStr(Printer.FontName = "Times New Roman") & "|" & CStr(Err.Number = 0)
    Set f = o.Font
    Debug.Print "B996-FGETL=" & CStr(f.Name = "Times New Roman") & "|" & CStr(CLng(f.Size) = 12) _
        & "|" & CStr(Err.Number = 0)
    Err.Clear
    d = Printer.TextWidth("Hello")
    Debug.Print "B996-TWF=" & CStr(d = o.TextWidth("Hello")) & "|" & CStr(d >= 0) _
        & "|" & CStr(Err.Number = 0)

    ' --- drawing state + setup properties ---
    Err.Clear
    Printer.DrawStyle = 2
    Printer.DrawWidth = 3
    Printer.FillStyle = 0
    Printer.FillColor = vbBlue
    Printer.DrawMode = 6
    Printer.ForeColor = vbRed
    Debug.Print "B996-DRAW=" & CStr(Printer.DrawStyle = 2) & "|" & CStr(o.DrawStyle = 2) _
        & "|" & CStr(Printer.DrawWidth = 3) & "|" & CStr(Printer.FillStyle = 0) _
        & "|" & CStr(o.FillStyle = 0) & "|" & CStr(Printer.FillColor = vbBlue) _
        & "|" & CStr(o.FillColor = vbBlue) & "|" & CStr(Printer.DrawMode = 6) _
        & "|" & CStr(o.DrawMode = 6) & "|" & CStr(Printer.ForeColor = vbRed) _
        & "|" & CStr(o.ForeColor = vbRed) & "|" & CStr(Err.Number = 0)
    Err.Clear
    o.FillColor = vbGreen
    o.DrawStyle = 1
    o.DrawWidth = 5
    o.FillStyle = 3
    o.DrawMode = 13
    Debug.Print "B996-DRAWL=" & CStr(Printer.FillColor = vbGreen) & "|" & CStr(Printer.DrawStyle = 1) _
        & "|" & CStr(Printer.DrawWidth = 5) & "|" & CStr(Printer.FillStyle = 3) _
        & "|" & CStr(Printer.DrawMode = 13) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Printer.Orientation = 2
    Printer.PaperSize = 5
    Printer.Zoom = 150
    Printer.PaperBin = 3
    Printer.ColorMode = 2
    Printer.Duplex = 1
    Printer.TrackDefault = False
    Printer.RightToLeft = True
    Debug.Print "B996-SETUP=" & CStr(Printer.Orientation = 2) & "|" & CStr(o.Orientation = 2) _
        & "|" & CStr(Printer.PaperSize = 5) & "|" & CStr(o.PaperSize = 5) _
        & "|" & CStr(Printer.Zoom = 150) & "|" & CStr(o.Zoom = 150) _
        & "|" & CStr(Printer.PaperBin = 3) & "|" & CStr(o.PaperBin = 3) _
        & "|" & CStr(Printer.ColorMode = 2) & "|" & CStr(o.ColorMode = 2) _
        & "|" & CStr(Printer.Duplex = 1) & "|" & CStr(o.Duplex = 1) _
        & "|" & CStr(Printer.TrackDefault = False) & "|" & CStr(o.TrackDefault = False) _
        & "|" & CStr(Printer.RightToLeft = True) & "|" & CStr(o.RightToLeft = True) _
        & "|" & CStr(Err.Number = 0)
    Err.Clear
    o.Orientation = 1
    o.PaperSize = 9
    o.Zoom = 100
    o.PaperBin = 1
    o.ColorMode = 1
    o.Duplex = 0
    o.TrackDefault = True
    o.RightToLeft = False
    Debug.Print "B996-SETUPL=" & CStr(Printer.Orientation = 1) & "|" & CStr(Printer.PaperSize = 9) _
        & "|" & CStr(Printer.Zoom = 100) & "|" & CStr(Printer.PaperBin = 1) _
        & "|" & CStr(Printer.ColorMode = 1) & "|" & CStr(Printer.Duplex = 0) _
        & "|" & CStr(Printer.TrackDefault = True) & "|" & CStr(Printer.RightToLeft = False) _
        & "|" & CStr(Err.Number = 0)

    Debug.Print "B996-OK=" & CStr(ok)
    Debug.Print "B996-DONE"
End Sub
