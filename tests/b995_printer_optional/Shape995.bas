Attribute VB_Name = "ModB995Shape"
Option Explicit
Public Sub Main()
    Dim o As Object
    Dim pic As Object
    Set o = Printer
    Debug.Print CStr(Printer.TextWidth("x"))
    Debug.Print CStr(Printer.TextHeight("x"))
    Printer.KillDoc
    Debug.Print CStr(Printer.ScaleX(1440, vbTwips, vbPixels))
    Debug.Print CStr(Printer.ScaleY(1440, vbTwips, vbPixels))
    Printer.PaintPicture pic, 0, 0
    Debug.Print CStr(o.TextWidth("x"))
    Debug.Print CStr(o.TextHeight("x"))
    o.KillDoc
    Debug.Print CStr(o.ScaleX(1440, 1, 3))
    Debug.Print CStr(o.ScaleY(1440, 1, 3))
    o.PaintPicture pic, 0, 0
End Sub
