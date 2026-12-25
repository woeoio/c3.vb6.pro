Attribute VB_Name = "Mod915"
Option Explicit

Public Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Public Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long

Public gTicks As Long
Public gForm As Form

Public Sub Mod915_TimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
    gTicks = gTicks + 1
    If gTicks >= 5 Then
        Call KillTimer(0, idEvent)
        Debug.Print "B915-TICKS=" & CStr(gTicks)
        If Not gForm Is Nothing Then Unload gForm
    End If
End Sub