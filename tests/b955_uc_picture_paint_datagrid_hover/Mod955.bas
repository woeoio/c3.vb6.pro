Attribute VB_Name = "Mod955"
Option Explicit

Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function SetCapture Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function GetCapture Lib "user32" () As LongPtr
Public Declare Function ReleaseCapture Lib "user32" () As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Public Type RECT955
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Public Declare Function GetUpdateRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As RECT955, ByVal bErase As Long) As Long
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongW" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long

Public Sub Main()
    Form955.Show
    DoEvents
    Call Form955.Uc1.RunTest
    Debug.Print "B955-DONE"
    Unload Form955
End Sub