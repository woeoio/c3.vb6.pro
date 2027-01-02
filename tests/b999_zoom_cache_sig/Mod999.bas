Attribute VB_Name = "Mod999"
Option Explicit

Public Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As LongPtr) As LongPtr
Public Declare Function SelectObject Lib "gdi32" (ByVal hdc As LongPtr, ByVal hObject As LongPtr) As LongPtr
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As LongPtr) As Long
Public Declare Function SetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByVal crColor As Long) As Long

Public Sub Main()
    Form999.Show
    DoEvents
    Form999.RunCacheAndSig
    Debug.Print "B999-DONE"
    Unload Form999
    End
End Sub
