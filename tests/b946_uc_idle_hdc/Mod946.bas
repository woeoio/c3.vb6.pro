Attribute VB_Name = "Mod946"
Option Explicit

Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As LongPtr) As LongPtr
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As LongPtr, ByVal cx As Long, ByVal cy As Long) As LongPtr
Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hdc As LongPtr) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long

Public Sub Main()
    Load Form946
    Unload Form946
    Debug.Print "B946-DONE"
End Sub