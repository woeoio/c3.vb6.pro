Attribute VB_Name = "mControl"
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 17:04:26
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：mControl
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 17:04:26
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit
'*~ timer and async thread launcher ~*
'*~ Based on an example written by Steve McMahon.. (my hero!) ~*

Private m_lTid                                  As Long
Private c_Run                                   As New Collection
Public c_Counter                                As New Collection
Public c_Storage                                As New Collection
Public c_CForward                               As New Collection
Public c_CReturn                                As New Collection
Public c_CMultiTask                             As New Collection

'/* version structure
Private Type OSVersion
    dwOSVersionInfoSize                         As Long
    dwMajorVersion                              As Long
    dwMinorVersion                              As Long
    dwBuildNumber                               As Long
    dwPlatformId                                As Long
    szCSDVersion                                As String * 128
End Type

Private Declare Function CoLockObjectExternal Lib "ole32" (ByVal pUnk As IUnknown, _
                                                           ByVal fLock As Long, _
                                                           ByVal fLastUnlockReleases As Long) As Long

Private Declare Function SetTimer Lib "user32" (ByVal hwnd As Long, _
                                                ByVal nIDEvent As Long, _
                                                ByVal uElapse As Long, _
                                                ByVal lpTimerFunc As Long) As Long

Private Declare Function KillTimer Lib "user32" (ByVal hwnd As Long, _
                                                 ByVal nIDEvent As Long) As Long

Private Sub Timer_Proc(ByVal lHwnd As Long, _
                       ByVal lMsg As Long, _
                       ByVal lTimerID As Long, _
                       ByVal lTime As Long)
'/* instantiate instance of runnable.tlb

Dim this As Runnable


    With c_Run
        Do While .Count > 0
            Set this = .Item(1)
            .Remove 1
            this.Start
            CoLockObjectExternal this, 0, 1
        Loop
    End With

    '/* release timer
    KillTimer 0, lTimerID
    m_lTid = 0
    Set c_Run = Nothing

End Sub

Public Sub Start(this As Runnable)
'/* start the timer

    CoLockObjectExternal this, 1, 1
    If c_Run Is Nothing Then
        Set c_Run = New Collection
    End If

    c_Run.Add this
    If Not m_lTid Then
        m_lTid = SetTimer(0, 0, 1, AddressOf Timer_Proc)
    End If

End Sub

'Public Sub Main()
'frmTest.Show
'End Sub
