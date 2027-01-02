Attribute VB_Name = "ModB994"
Option Explicit

' b994: VB library remaining boundaries (ai/120 section 7/6)
'   1) Licenses._NewEnum (static Licenses and VB.Global late-bound g.Licenses)
'   2) Printer late-bound drawing methods PSet/Line/Circle/Point/Cls (no 438)
'   3) raw Set x = Screen / Printer / Printers -> real IDispatch singletons
'   4) Printers.Count / Item / For Each via EnumPrintersW (0 or N printers)
' On Error Resume Next keeps old-compiler A/B deterministic (Err.Number = 0 => True).
Public Sub Main()
    Dim g As VB.Global
    Dim o As Object
    Dim p As Object
    Dim lic As Object
    Dim n As Long
    Dim s As String
    Dim s1 As String, s2 As String
    Dim x As Long
    Dim ok As Boolean

    On Error Resume Next
    Set g = VB.Global
    ok = True

    ' --- Licenses._NewEnum ---
    Licenses.Clear
    Licenses.Add "Alpha.Lib", "K1"
    Licenses.Add "Beta.Lib", "K2"
    n = 0
    s = ""
    Err.Clear
    For Each lic In Licenses
        n = n + 1
        s = s & lic.ProgId & "=" & lic.LicenseKey & ";"
    Next
    Debug.Print "B994-LIC=" & CStr(n) & "|" & s & "|" & CStr(Err.Number = 0)

    n = 0
    Err.Clear
    For Each lic In g.Licenses
        n = n + 1
    Next
    Debug.Print "B994-GLIC=" & CStr(n) & "|" & CStr(Err.Number = 0)

    ' --- late-bound Printer drawing methods ---
    Set o = g.Printer
    ' Cls first: EndDoc on a fresh process is a no-op (no DC yet); keeps a host with a
    ' real printer from ending a job that the draw calls below only started in memory.
    Err.Clear
    o.Cls
    Debug.Print "B994-CLS=" & CStr(Err.Number = 0)
    Err.Clear
    o.PSet 10, 20, vbRed
    Debug.Print "B994-PSET=" & CStr(Err.Number = 0)
    Err.Clear
    o.Line (0, 0)-(10, 10), vbRed, BF
    Debug.Print "B994-LINE=" & CStr(Err.Number = 0)
    Err.Clear
    o.Line -(20, 20)
    Debug.Print "B994-LINE2=" & CStr(Err.Number = 0)
    Err.Clear
    o.Circle (5, 5), 3, vbBlue, 0, 3.14, 2
    Debug.Print "B994-CIRCLE=" & CStr(Err.Number = 0)
    Err.Clear
    x = o.Point(10, 20)
    Debug.Print "B994-POINT=" & CStr(Err.Number = 0)

    ' --- raw Set x = Screen / Printer / Printers ---
    Err.Clear
    Set o = Screen
    Debug.Print "B994-SETSCR=" & TypeName(o) & "|" & CStr(Not o Is Nothing) _
        & "|" & CStr(o.Width = Screen.Width)
    Set o = Printer
    s1 = o.DeviceName
    s2 = Printer.DeviceName
    Debug.Print "B994-SETPRN=" & TypeName(o) & "|" & CStr(Not o Is Nothing) _
        & "|" & CStr(s1 = s2)
    Set o = Printers
    Debug.Print "B994-SETPRNS=" & TypeName(o) & "|" & CStr(Not o Is Nothing) _
        & "|" & CStr(o.Count = Printers.Count)

    ' --- Printers count / enumeration / bounds (works with 0 or N printers) ---
    n = 0
    For Each p In g.Printers
        n = n + 1
        If Len(p.DeviceName) = 0 Then ok = False
    Next
    Debug.Print "B994-PEN=" & CStr(n = Printers.Count) & "|" & CStr(n = g.Printers.Count)
    n = 0
    For Each p In Printers
        n = n + 1
    Next
    Debug.Print "B994-PEST=" & CStr(n = Printers.Count)
    Set p = g.Printers.Item(Printers.Count)
    Debug.Print "B994-PBOUND=" & CStr(p Is Nothing)

    Licenses.Clear
    Debug.Print "B994-OK=" & CStr(ok)
    Debug.Print "B994-DONE"
End Sub
