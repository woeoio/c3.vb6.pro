Attribute VB_Name = "mod897"
Option Explicit

Private Type JOYINFOEX
    dwSize As Long
    dwFlags As Long
    dwXpos As Long
    dwYpos As Long
    dwZpos As Long
    dwRpos As Long
    dwUpos As Long
    dwVpos As Long
    dwButtons As Long
    dwButtonNumber As Long
    dwPOV As Long
    dwReserved1 As Long
    dwReserved2 As Long
End Type

Private Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As LongPtr)
Private Declare Function joyGetNumDevs Lib "winmm" () As Long
Private Declare Function joyGetPosEx Lib "winmm" (ByVal uJoyID As Long, pji As JOYINFOEX) As Long

Public Sub Main()
    Dim ji As JOYINFOEX
    Debug.Print "B897-NUM=" & (joyGetNumDevs() >= 0)
    ji.dwSize = 52
    Debug.Print "B897-POS=" & (joyGetPosEx(0, ji) <> 0)
    If False Then mouse_event 0, 0, 0, 0, 0
    Debug.Print "B897-DONE"
End Sub