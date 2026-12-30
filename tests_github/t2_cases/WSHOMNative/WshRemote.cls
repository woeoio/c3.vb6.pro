VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshRemote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshRemote 对象（原生实现，PublicNotCreatable）
' 本机执行 CreateScript 给出的命令行（CreateProcess，不依赖任何
' VBS 宿主）。Status: 0=Ready 1=Running 2=Finished 3=Failed。
' 注意：原版 wshom 的远程脚本事件(Start/End/Error)无法在无宿主环境
' 下触发，Error 对象仅在启动失败时携带描述（见 README）。
'=====================================================================
Option Explicit

Private mCmd As String
Private mStarted As Boolean
Private mHProc As Long
Private mPid As Long
Private mFailed As Boolean
Private mErrDesc As String

Friend Sub Init(ByVal strCommand As String)
    mCmd = strCommand
End Sub

Public Sub Execute()
    On Error GoTo Failed
    Dim h As Long, p As Long
    WshStartProcess mCmd, h, p
    mHProc = h
    mPid = p
    mStarted = True
    Exit Sub
Failed:
    mFailed = True
    mErrDesc = Err.Description
End Sub

Public Sub KillRemote()   ' VB6 reserved word: Kill -> KillRemote
    If mHProc <> 0 Then TerminateProcess mHProc, -1&
End Sub

Public Property Get Status() As Long
    If mFailed Then
        Status = 3    ' wshFailed
    ElseIf Not mStarted Then
        Status = 0    ' Ready
    ElseIf mHProc = 0 Then
        Status = 3
    Else
        Dim code As Long
        GetExitCodeProcess mHProc, code
        If code = STILL_ACTIVE Then
            Status = 1    ' Running
        Else
            Status = 2    ' Finished
        End If
    End If
End Property

Public Property Get ProcessID() As Long
    ProcessID = mPid
End Property

Public Property Get Error() As WshRemoteError
    Dim e As New WshRemoteError
    If mFailed Then
        e.SetInfo mErrDesc, 0, 0, "", ""
    End If
    Set Error = e
End Property
