VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WScript"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WScript 对象（原生实现）
' 对齐 wshom.ocx 的 WScript：宿主根对象。
' 用法：Dim ws As New WScript / Set ws = New WScript
'=====================================================================
Option Explicit

Private mInteractive As Boolean
Private mTimeOut As Long
Private mArgs As WshArguments
Private mStdIn As WshTextStream
Private mStdOut As WshTextStream
Private mStdErr As WshTextStream

Private Sub Class_Initialize()
    mInteractive = True
    mTimeOut = -1
End Sub

'------------------- 属性 -------------------
Public Property Get Application() As WScript
    Set Application = Me
End Property

Public Property Get Name() As String
    Name = "Windows Script Host"
End Property

Public Property Get Version() As String
    Version = WSHOM_VERSION
End Property

Public Property Get BuildVersion() As Long
    BuildVersion = WSHOM_BUILD
End Property

' 原生模式：宿主 EXE 充当"脚本宿主"
Public Property Get FullName() As String
    FullName = HostExePath()
End Property

Public Property Get Path() As String
    Dim s As String
    s = HostExePath()
    Path = Left(s, InStrRev(s, "\") - 1)
End Property

Public Property Get ScriptFullName() As String
    ScriptFullName = HostExePath()
End Property

Public Property Get ScriptName() As String
    Dim s As String
    s = HostExePath()
    ScriptName = Mid(s, InStrRev(s, "\") + 1)
End Property

Public Property Get Interactive() As Boolean
    Interactive = mInteractive
End Property

Public Property Let Interactive(ByVal RHS As Boolean)
    mInteractive = RHS
End Property

Public Property Get Timeout() As Long
    If mTimeOut < 0 Then
        Err.Raise wshErr_Invalid, "WScript.Timeout", "尚未设置 Timeout 值"
    End If
    Timeout = mTimeOut
End Property

Public Property Let Timeout(ByVal RHS As Long)
    mTimeOut = RHS
End Property

Public Property Get Arguments() As WshArguments
    If mArgs Is Nothing Then Set mArgs = New WshArguments
    Set Arguments = mArgs
End Property

'------------------- 方法 -------------------
Public Sub Echo(ParamArray a() As Variant)
    Dim s As String, i As Long
    For i = LBound(a) To UBound(a)
        If Len(s) > 0 Then s = s & " "
        s = s & CStr(a(i))
    Next
    If WshHasConsole() Then
        WshConsoleWrite GetStdHandle(STD_OUTPUT_HANDLE), s & vbCrLf
    ElseIf mInteractive Then
        MessageBoxA 0&, s, "Windows Script Host", 0&
    Else
        OutputDebugStringA s
    End If
End Sub

Public Sub Sleep(ByVal ms As Long)
    apiSleep ms
End Sub

' 结束宿主进程。VB6 IDE 内禁止（防止误杀 IDE）。
Public Sub Quit(Optional ByVal code As Long = 0)
    Dim exe As String
    exe = LCase(HostExePath())
    If InStr(exe, "vb6.exe") > 0 Or InStr(exe, "vb.exe") > 0 Then
        Err.Raise wshErr_Invalid, "WScript.Quit", "VB6 IDE 下禁止调用 WScript.Quit（编译后的宿主中才会结束进程）"
    End If
    ExitProcess code
End Sub

' CreateObject：已知 WSH ProgID 直接映射到本库原生对象，其余走系统 COM。
Public Function CreateObject(ByVal strProgID As String, Optional ByVal strPrefix As String = "") As Object
    Select Case LCase(strProgID)
        Case "wscript.shell"
            Set CreateObject = New WshShell
        Case "wscript.network"
            Set CreateObject = New WshNetwork
        Case "wshcontroller", "wscript.controller"
            Set CreateObject = New WshController
        Case Else
            Set CreateObject = VBA.CreateObject(strProgID)
    End Select
    ' strPrefix（事件前缀）：原生对象不触发宿主事件，忽略。见 README「与原版差异」。
End Function

Public Function GetObject(ByVal strPathname As String, Optional ByVal strProgID As String = "") As Object
    If Len(strProgID) > 0 Then
        Set GetObject = VBA.GetObject(strPathname, strProgID)
    Else
        Set GetObject = VBA.GetObject(strPathname, "")
    End If
End Function

' 事件连接：原生对象模型无宿主事件管线，按空操作处理（对齐限制，见 README）。
Public Sub ConnectObject(ByVal objEventSource As Object, ByVal strPrefix As String)
    ' no-op
End Sub

Public Sub DisconnectObject(ByVal obj As Object)
    ' no-op
End Sub

Public Function AppActivate(ByVal title As Variant) As Boolean
    AppActivate = WshAppActivate(CStr(title))
End Function

Public Sub SendKeys(ByVal s As String, Optional ByVal wait As Boolean = True)
    WshSendKeys s, wait
End Sub

'------------------- 标准流（需控制台，cscript 语义） -------------------
Public Property Get StdIn() As WshTextStream
    If mStdIn Is Nothing Then
        If Not WshEnsureConsole() Then
            Err.Raise wshErr_Invalid, "WScript.StdIn", "没有可用的控制台（请从命令行运行宿主程序）"
        End If
        Set mStdIn = New WshTextStream
        mStdIn.AttachConsole GetStdHandle(STD_INPUT_HANDLE), False
    End If
    Set StdIn = mStdIn
End Property

Public Property Get StdOut() As WshTextStream
    If mStdOut Is Nothing Then
        If Not WshEnsureConsole() Then
            Err.Raise wshErr_Invalid, "WScript.StdOut", "没有可用的控制台（请从命令行运行宿主程序）"
        End If
        Set mStdOut = New WshTextStream
        mStdOut.AttachConsole GetStdHandle(STD_OUTPUT_HANDLE), True
    End If
    Set StdOut = mStdOut
End Property

Public Property Get StdErr() As WshTextStream
    If mStdErr Is Nothing Then
        If Not WshEnsureConsole() Then
            Err.Raise wshErr_Invalid, "WScript.StdErr", "没有可用的控制台（请从命令行运行宿主程序）"
        End If
        Set mStdErr = New WshTextStream
        mStdErr.AttachConsole GetStdHandle(STD_ERROR_HANDLE), True
    End If
    Set StdErr = mStdErr
End Property
