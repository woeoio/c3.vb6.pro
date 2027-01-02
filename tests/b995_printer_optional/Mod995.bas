Attribute VB_Name = "ModB995"
Option Explicit

' b995: _Printer remaining optional members (ai/120 section 8 boundary 3):
'   KillDoc / PaintPicture / ScaleX / ScaleY / TextWidth / TextHeight
' covered both statically (Printer.<member>) and late-bound (o.<member> / g.Printer.<member>).
Public Sub Main()
    Dim g As VB.Global
    Dim o As Object
    Dim pic As StdPicture
    Dim p As String
    Dim sx As Double, sy As Double
    Dim kd As Boolean

    On Error Resume Next
    Set g = VB.Global
    Set o = Printer

    ' KillDoc before any job: safe no-op (does not open/abort a real print job)
    Err.Clear
    Printer.KillDoc
    kd = (Err.Number = 0)
    Err.Clear
    o.KillDoc
    Debug.Print "B995-KD=" & CStr(kd) & "|" & CStr(Err.Number = 0)

    ' TextWidth/TextHeight: static and late-bound use the same printer-font measure
    Err.Clear
    Debug.Print "B995-TW=" & CStr(o.TextWidth("Hello") = Printer.TextWidth("Hello")) _
        & "|" & CStr(Printer.TextWidth("Hello") >= 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B995-TH=" & CStr(o.TextHeight("Hello") = Printer.TextHeight("Hello")) _
        & "|" & CStr(Printer.TextHeight("Hello") >= 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B995-GTW=" & CStr(g.Printer.TextWidth("Hello") = Printer.TextWidth("Hello")) _
        & "|" & CStr(Err.Number = 0)

    ' ScaleX/ScaleY: 1440 twips -> pixels = screen DPI (> 0); static/late agree
    Err.Clear
    sx = Printer.ScaleX(1440, vbTwips, vbPixels)
    Debug.Print "B995-SX=" & CStr(CLng(sx) = CLng(o.ScaleX(1440, vbTwips, vbPixels))) _
        & "|" & CStr(sx > 0) & "|" & CStr(Err.Number = 0)
    Err.Clear
    sy = Printer.ScaleY(1440, vbTwips, vbPixels)
    Debug.Print "B995-SY=" & CStr(CLng(sy) = CLng(o.ScaleY(1440, vbTwips, vbPixels))) _
        & "|" & CStr(sy > 0) & "|" & CStr(Err.Number = 0)
    ' omitted fromScale (HIMETRIC) and omitted toScale (Printer.ScaleMode = twips):
    ' 2540 HIMETRIC = 1 inch = 1440 twips, both static and late-bound.
    Err.Clear
    Debug.Print "B995-SXDEF=" & CStr(CLng(Printer.ScaleX(2540)) = 1440) _
        & "|" & CStr(CLng(o.ScaleX(2540)) = 1440) & "|" & CStr(Err.Number = 0)
    Err.Clear
    Debug.Print "B995-SYDEF=" & CStr(CLng(Printer.ScaleY(2540)) = 1440) _
        & "|" & CStr(CLng(o.ScaleY(2540)) = 1440) & "|" & CStr(Err.Number = 0)

    ' PaintPicture: static (argv sink) and late-bound (Invoke case) accept StdPicture
    p = App.Path & "\..\tests\ctrlimagelist\il_red.bmp"
    If Dir(p) = "" Then p = App.Path & "\..\..\tests\ctrlimagelist\il_red.bmp"
    If Dir(p) = "" Then p = App.Path & "\..\ctrlimagelist\il_red.bmp"
    Set pic = LoadPicture(p)
    Debug.Print "B995-PIC=" & CStr(Not pic Is Nothing)
    Err.Clear
    Printer.PaintPicture pic, 0, 0
    Debug.Print "B995-PP=" & CStr(Err.Number = 0)
    Err.Clear
    o.PaintPicture pic, 0, 0, 1440, 1440
    Debug.Print "B995-PPL=" & CStr(Err.Number = 0)
    Err.Clear
    g.Printer.PaintPicture pic, 0, 0
    Debug.Print "B995-PPG=" & CStr(Err.Number = 0)
    ' Abort/close any job PaintPicture may have started on a host with a printer
    Err.Clear
    Printer.KillDoc
    Debug.Print "B995-KD2=" & CStr(Err.Number = 0)
    Debug.Print "B995-DONE"
End Sub
