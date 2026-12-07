VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cls694Timer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' PhotoDemon Classes/pdTimer.cls 的最小形状：SetTimer(hWnd, ObjPtr(Me), interval,
' AddressOf <标准模块里的 TIMERPROC>)，TIMERPROC 的第三个形参声明成类实例。
' 关键点：hWnd 必须是**本线程的真窗口**（PD 用 OS.ThunderMainHWnd）。
' hWnd = 0 时 SetTimer 走线程计时器，Windows 换发自己的小 ID；PD 的 TIMERPROC
' 把那个小整数当 pdTimer* 解引用，实测 0xC0000005 read 0x7FE8。
' 本夹具用 LongPtr 贯穿句柄/ID，x86/x64 都能跑（Windows 侧 UINT_PTR 本来就这么宽）。

Private Declare Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As LongPtr
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr

Private m_TimerID As LongPtr
Private m_Interval As Long
Private m_Ticks As Long

Friend Property Get Interval() As Long
    Interval = m_Interval
End Property

Friend Property Let Interval(ByVal newInterval As Long)
    If (newInterval <> m_Interval) Then
        m_Interval = newInterval
        If (m_TimerID <> 0) Then Me.StartTimerWith Mod694.OwnerHwnd
    End If
End Property

Friend Property Get Ticks() As Long
    Ticks = m_Ticks
End Property

Friend Property Get CurrentID() As LongPtr
    CurrentID = m_TimerID
End Property

Friend Sub StartTimerWith(ByVal hostHwnd As LongPtr)
    If (m_Interval > 0) Then
        m_TimerID = SetTimer(hostHwnd, ObjPtr(Me), m_Interval, AddressOf Mod694.StandInTimerProc)
    End If
End Sub

Friend Sub StopTimer()
    If (m_TimerID <> 0) Then
        Dim ignored As LongPtr
        ignored = KillTimer(Mod694.OwnerHwnd, m_TimerID)
        m_TimerID = 0
    End If
End Sub

Friend Sub TimerEventArrived()
    If (m_TimerID <> 0) Then
        m_Ticks = m_Ticks + 1
        Debug.Print "B694-TICK=" & CStr(m_Ticks)
        Mod694.CheckDone m_Ticks
    End If
End Sub
