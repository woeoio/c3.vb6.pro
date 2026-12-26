Attribute VB_Name = "Mod936"
Option Explicit

Public Type RECT936
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As RECT936) As Long
Public Declare Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Public Declare Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long

Public Sub Main()
    Dim px As Long
    Form936.Show
    DoEvents
    Form936.RepaintKnob
    px = Form936.ClipPixel()
    Debug.Print "B936-REDBEFORE=" & CStr(px = 255)
    Form936.RepaintTrack
    px = Form936.ClipPixel()
    Debug.Print "B936-REDAFTER=" & CStr(px = 255)
    Debug.Print "B936-STRETCH=" & CStr(Form936.StretchOn())
    Debug.Print "B936-DONE"
    Unload Form936
End Sub