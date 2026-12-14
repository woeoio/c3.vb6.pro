Attribute VB_Name = "Mod694"
Option Explicit

Private Const GW_OWNER As Long = 4

Private Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr

Public OwnerHwnd As LongPtr

Private m_Timer As Cls694Timer

Public Sub StandInTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal cTimer As Cls694Timer, ByVal dwTime As Long)
    If (Not cTimer Is Nothing) Then cTimer.TimerEventArrived
End Sub

Public Sub StartTest(ByVal formHwnd As LongPtr)

    OwnerHwnd = GetWindow(formHwnd, GW_OWNER)
    If ((OwnerHwnd <> 0) And (OwnerHwnd <> formHwnd)) Then
        Debug.Print "B694-OWNER=OK"
    Else
        Debug.Print "B694-OWNER=BAD"
    End If

    Set m_Timer = New Cls694Timer
    m_Timer.Interval = 25
    m_Timer.StartTimerWith OwnerHwnd
    If (m_Timer.CurrentID = ObjPtr(m_Timer)) Then
        Debug.Print "B694-IDMATCH=True"
    Else
        Debug.Print "B694-IDMATCH=False"
    End If

End Sub

Public Sub CheckDone(ByVal tickCount As Long)
    If (tickCount >= 3) Then
        m_Timer.StopTimer
        Debug.Print "B694-DONE"
        Unload frm694
    End If
End Sub
