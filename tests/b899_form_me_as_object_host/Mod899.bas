Attribute VB_Name = "Mod899"
Option Explicit

Public Sub TestHost(ByVal Frm As Object)
    Frm.ScaleMode = 3
    Frm.BorderStyle = 0
    Debug.Print "B899-BS0=" & (Frm.BorderStyle = 0)
    Frm.Caption = Frm.Caption
    Frm.Width = 800 * 15
    Frm.Height = 600 * 15
    Frm.BorderStyle = 1
    Debug.Print "B899-BS1=" & (Frm.BorderStyle = 1)
    Dim h As LongPtr
    h = Frm.hWnd
    Debug.Print "B899-HWND=" & (h <> 0)
    Frm.Show
    Debug.Print "B899-GEO=" & (Frm.Width > 0 And Frm.Height > 0 And Frm.ScaleWidth > 0 And Frm.ScaleHeight > 0)
    Debug.Print "B899-CAP=" & (Len(Frm.Caption) > 0)
    Debug.Print "B899-DONE"
End Sub