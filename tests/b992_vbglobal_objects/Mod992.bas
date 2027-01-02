Attribute VB_Name = "ModB992"
Option Explicit

' b992: VB.Global.Screen / .Printer / .Forms / .Printers late-bound objects.
' b990 returned Empty for these four members; now each is a real IDispatch
' singleton forwarding to the same RTL outlets as the compile-time folded
' Screen.* / Printer.* / Forms.* / Printers.* forms.
Public Sub Main()
    Dim g As VB.Global
    Dim o As Object
    Dim f As Object
    Dim v As Variant
    Dim s1 As String, s2 As String
    Dim p As LongPtr

    Set g = VB.Global

    Set o = g.Screen
    Debug.Print "B992-SCREEN=" & TypeName(o) & "|" & CStr(o.Width = Screen.Width) _
        & "|" & CStr(o.Height = Screen.Height) _
        & "|" & CStr(o.TwipsPerPixelX = Screen.TwipsPerPixelX) _
        & "|" & CStr(o.TwipsPerPixelY = Screen.TwipsPerPixelY)
    o.MousePointer = 11
    Debug.Print "B992-MOUSE=" & CStr(Screen.MousePointer = 11) & "|" & CStr(o.MousePointer = 11)
    Screen.MousePointer = 0

    Set o = g.Printer
    s1 = o.DeviceName
    s2 = Printer.DeviceName
    Debug.Print "B992-PRINTER=" & TypeName(o) & "|" & CStr(s1 = s2) _
        & "|" & CStr(o.Copies = Printer.Copies) & "|" & CStr(o.ScaleMode = 1)
    o.Copies = 3
    Debug.Print "B992-PCOPIES=" & CStr(Printer.Copies) & "|" & CStr(o.Copies)
    Printer.Copies = 1
    p = o.hDC
    Debug.Print "B992-HDC=" & CStr(p = CLngPtr(Printer.hDC))

    Set o = g.Printers
    Debug.Print "B992-PRINTERS=" & TypeName(o) & "|" & CStr(o.Count = Printers.Count)

    Load Form992
    Set o = g.Forms
    Debug.Print "B992-FORMS=" & TypeName(o) & "|" & CStr(o.Count = Forms.Count) & "|" & CStr(o.Count)
    Set f = o.Item(0)
    Debug.Print "B992-ITEM=" & TypeName(f) & "|" & CStr(Not f Is Nothing) & "|" & f.Name
    Set f = o(0)
    Debug.Print "B992-DEFAULT=" & TypeName(f)
    Unload Form992

    Set v = g.Screen
    Debug.Print "B992-VARIANT=" & TypeName(v) & "|" & CStr(v.Width = Screen.Width)
    Debug.Print "B992-NAMES=" & TypeName(g.Screen) & "|" & TypeName(g.Printer) & "|" & TypeName(g.Forms) & "|" & TypeName(g.Printers)
    Debug.Print "B992-DONE"
End Sub
