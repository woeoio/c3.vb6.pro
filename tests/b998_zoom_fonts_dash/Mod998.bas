Attribute VB_Name = "Mod998"
Option Explicit

Public Declare Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long

Public Sub Main()
    Dim fc As Long
    Dim po As Object
    Dim g As VB.Global

    On Error Resume Next
    Set g = VB.Global
    Err.Clear

    Form998.Show
    DoEvents

    ' 1) Fonts/FontCount per-device cache (guarded by device count).
    fc = Printer.FontCount
    Debug.Print "B998-FCNT=" & CStr(fc >= 0)
    If Printers.Count > 0 Then
        Set po = g.Printers.Item(0)
        Debug.Print "B998-FDEV=" & CStr(fc = po.FontCount)
    Else
        Debug.Print "B998-FDEV=True"
    End If
    Debug.Print "B998-FOOB=" & CStr(Printer.Fonts(-1) = "")

    ' 2/3/4) Zoom master/cache/quality and wide-pen dashed DrawStyle.
    Form998.RunZoom
    Printer.DrawWidth = 3
    Printer.DrawStyle = 1
    Printer.Line (10, 10)-(200, 10)
    Debug.Print "B998-DONE"
    Unload Form998
    End
End Sub
