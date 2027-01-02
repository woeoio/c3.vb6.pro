Attribute VB_Name = "ModB997"
Option Explicit

' b997: remaining Printer boundaries from ai/120 section 10:
'   1) Set x = Forms -> Forms collection object (late-bound Count/Item)
'   2) Printers(i) pool object owns its device/DC/job/state (Print/hDC/drawing)
'   3) setup props -> DEVMODE (Orientation/PaperSize/PaperBin/ColorMode/Duplex),
'      Zoom transform, DrawStyle/FillStyle/FillColor/DrawMode consumed by
'      PSet/Line/Circle, Printer.Font HFONT selected in drawing/PaintPicture.
' On Error Resume Next keeps the run deterministic on hosts with 0 printers
' (the printer-only section is guarded by Printers.Count; local=0, CI=1).
Public Sub Main()
    Dim g As VB.Global
    Dim fo As Object
    Dim po As Object
    Dim o As Object
    Dim pic As StdPicture
    Dim p As String
    Dim h As LongPtr
    Dim iso As Boolean

    On Error Resume Next
    Set g = VB.Global

    ' --- Set x = Forms: object context returns the Forms collection, not Count ---
    Err.Clear
    Set fo = Forms
    Debug.Print "B997-FORMS=" & CStr(Err.Number = 0) & "|" & CStr(Not fo Is Nothing) _
        & "|" & CStr(fo.Count = Forms.Count) & "|" & CStr(Forms.Count = 0)

    ' --- Printers(i) pool object: own device/DC/job and own property state ---
    Set po = Nothing
    If Printers.Count > 0 Then Set po = g.Printers.Item(0)
    iso = True
    If Not po Is Nothing Then
        Err.Clear
        iso = iso And (Len(po.DeviceName) > 0)
        Printer.DrawWidth = 1
        po.DrawWidth = 5
        iso = iso And (po.DrawWidth = 5) And (Printer.DrawWidth = 1)
        Printer.FontSize = 8
        po.FontSize = 14
        iso = iso And (po.FontSize = 14) And (Printer.FontSize = 8)
        Printer.Orientation = 1
        po.Orientation = 2
        iso = iso And (po.Orientation = 2) And (Printer.Orientation = 1)
        po.Orientation = 1
        Err.Clear
        po.Print "b997 pool"
        iso = iso And (Err.Number = 0)
        h = po.hDC
        iso = iso And (h <> 0)
        po.DrawStyle = 2
        po.DrawMode = 6
        po.FillStyle = 6
        po.FillColor = vbBlue
        po.ForeColor = vbRed
        po.Line (0, 0)-(200, 200), vbRed, BF
        po.Circle (100, 100), 40
        po.PSet (10, 10)
        po.FontName = "Arial"
        po.Print "after draw"
        po.KillDoc
        iso = iso And (Err.Number = 0)
        po.DrawWidth = 1
        po.FontSize = 8
    End If
    Debug.Print "B997-POOL=" & CStr(iso)

    ' --- default Printer: DEVMODE setup + Zoom + draw state + Font in drawing ---
    iso = True
    If Printers.Count > 0 Then
        Err.Clear
        Printer.Orientation = 2
        Printer.PaperSize = 9
        Printer.PaperBin = 1
        Printer.ColorMode = 2
        Printer.Duplex = 1
        Printer.TrackDefault = True
        Printer.Zoom = 50
        Printer.FontName = "Arial"
        Printer.FontSize = 12
        Printer.FontBold = True
        Printer.FontTransparent = False
        Printer.RightToLeft = True
        Printer.ForeColor = vbRed
        Printer.DrawStyle = 1
        Printer.DrawMode = 6
        Printer.FillStyle = 0
        Printer.FillColor = vbBlue
        Printer.Print "b997 wire"
        Printer.Line (0, 0)-(1000, 1000), , BF
        Printer.Circle (500, 500), 100
        Printer.PSet (10, 10)
        h = Printer.hDC
        iso = iso And (h <> 0)
        Printer.NewPage
        Printer.Print "page2"
        p = App.Path & "\..\tests\ctrlimagelist\il_red.bmp"
        If Dir(p) = "" Then p = App.Path & "\..\..\tests\ctrlimagelist\il_red.bmp"
        If Dir(p) = "" Then p = App.Path & "\..\ctrlimagelist\il_red.bmp"
        Set pic = LoadPicture(p)
        If Not pic Is Nothing Then Printer.PaintPicture pic, 0, 0
        Printer.KillDoc
        iso = iso And (Err.Number = 0)
        Printer.Orientation = 1
        Printer.PaperSize = 9
        Printer.PaperBin = 0
        Printer.ColorMode = 1
        Printer.Duplex = 0
        Printer.Zoom = 0
        Printer.RightToLeft = False
        Printer.DrawStyle = 0
        Printer.DrawMode = 13
        Printer.FillStyle = 1
        Printer.ForeColor = 0
        Printer.FontTransparent = True
        Printer.FontBold = False
    End If
    Debug.Print "B997-WIRE=" & CStr(iso)

    ' --- late-bound Printer (o) sees the same per-slot state/last error ---
    Set o = Printer
    Err.Clear
    Debug.Print "B997-LATE=" & CStr(o.Orientation = Printer.Orientation) _
        & "|" & CStr(o.DrawStyle = Printer.DrawStyle) & "|" & CStr(Err.Number = 0)
    Debug.Print "B997-DONE"
End Sub
