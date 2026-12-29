VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshScriptExec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshScriptExec 对象（原生实现，PublicNotCreatable）
' 由 WshShell.Exec 获得：异步子进程 + stdio 管道重定向。
'=====================================================================
Option Explicit

Private mHProc As Long
Private mPid As Long
Private mHIn As Long     ' 父写 → 子 stdin
Private mHOut As Long    ' 子 stdout → 父读
Private mHErr As Long    ' 子 stderr → 父读
Private mLaunched As Boolean
Private mStdIn As WshTextStream
Private mStdOut As WshTextStream
Private mStdErr As WshTextStream

Friend Sub Launch(ByVal strCommand As String)
    WshCreateExec strCommand, mHProc, mPid, mHIn, mHOut, mHErr
    mLaunched = True
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    If mHProc <> 0 Then CloseHandle mHProc
    If mHIn <> 0 Then CloseHandle mHIn
    If mHOut <> 0 Then CloseHandle mHOut
    If mHErr <> 0 Then CloseHandle mHErr
End Sub

'------------------- 属性 -------------------
Public Property Get ProcessID() As Long
    ProcessID = mPid
End Property

' Status：wshRunning=0 / wshFinished=1 / wshFailed=2
Public Property Get Status() As Long
    If Not mLaunched Or mHProc = 0 Then
        Status = wshFailed
        Exit Property
    End If
    Dim code As Long
    GetExitCodeProcess mHProc, code
    If code = STILL_ACTIVE Then
        Status = wshRunning
    Else
        Status = wshFinished
    End If
End Property

Public Property Get ExitCode() As Long
    If Status <> wshFinished Then
        Err.Raise wshErr_Invalid, "WshScriptExec.ExitCode", "进程尚未结束，不能读取 ExitCode"
    End If
    Dim code As Long
    GetExitCodeProcess mHProc, code
    ExitCode = code
End Property

Public Property Get StdIn() As WshTextStream
    If mStdIn Is Nothing Then
        Set mStdIn = New WshTextStream
        mStdIn.AttachPipe mHIn, True, mHProc
    End If
    Set StdIn = mStdIn
End Property

Public Property Get StdOut() As WshTextStream
    If mStdOut Is Nothing Then
        Set mStdOut = New WshTextStream
        mStdOut.AttachPipe mHOut, False, mHProc
    End If
    Set StdOut = mStdOut
End Property

Public Property Get StdErr() As WshTextStream
    If mStdErr Is Nothing Then
        Set mStdErr = New WshTextStream
        mStdErr.AttachPipe mHErr, False, mHProc
    End If
    Set StdErr = mStdErr
End Property

'------------------- 方法 -------------------
Public Sub Terminate()
    If mHProc = 0 Then Exit Sub
    If TerminateProcess(mHProc, -1&) = 0 Then
        Err.Raise (&H80070000 Or Err.LastDllError), "WshScriptExec.Terminate", "终止进程失败"
    End If
End Sub
