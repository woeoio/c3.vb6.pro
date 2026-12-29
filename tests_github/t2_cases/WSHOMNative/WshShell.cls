VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshShell"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshShell 对象（原生实现）
' 注册表 / 环境变量 / 快捷方式 / 进程 / 弹窗 / 事件日志 / SendKeys
'=====================================================================
Option Explicit

Private mSpecial As WshSpecialFolders

'------------------- 属性 -------------------
Public Property Get CurrentDirectory() As String
    Dim s As String
    s = Space(1024)
    Dim n As Long
    n = GetCurrentDirectoryA(1024, s)
    CurrentDirectory = Left(s, n)
End Property

Public Property Let CurrentDirectory(ByVal RHS As String)
    If SetCurrentDirectoryA(RHS) = 0 Then
        Err.Raise (&H80070000 Or Err.LastDllError), "WshShell.CurrentDirectory", "无法切换工作目录：" & RHS
    End If
End Property

Public Property Get Environment(Optional ByVal strType As String = "SYSTEM") As WshEnvironment
    Set Environment = New WshEnvironment
    Environment.Init EnvKind(strType)
End Property

Public Property Get SpecialFolders() As WshSpecialFolders
    If mSpecial Is Nothing Then Set mSpecial = New WshSpecialFolders
    Set SpecialFolders = mSpecial
End Property

'------------------- 方法 -------------------
Public Function CreateShortcut(ByVal strPathname As String) As Object
    Dim ext As String
    ext = LCase(Right(strPathname, 4))
    If ext = ".url" Then
        Dim u As New WshUrlShortcut
        u.SetLnkPath strPathname
        Set CreateShortcut = u
    ElseIf ext = ".lnk" Then
        Dim s As New WshShortcut
        s.SetLnkPath strPathname
        Set CreateShortcut = s
    Else
        Err.Raise wshErr_Invalid, "WshShell.CreateShortcut", "快捷方式路径必须以 .lnk 或 .url 结尾：" & strPathname
    End If
End Function

Public Function ExpandEnvironmentStrings(ByVal strString As String) As String
    ExpandEnvironmentStrings = WshExpandEnv(strString)
End Function

Public Function LogEvent(ByVal intType As Long, ByVal strMessage As String, _
                         Optional ByVal strTarget As String = "") As Boolean
    LogEvent = WshLogEvent(intType, strMessage, strTarget)
End Function

Public Function Popup(ByVal strText As String, _
                      Optional ByVal intSecondsToWait As Long = 0, _
                      Optional ByVal strTitle As String = "", _
                      Optional ByVal intType As Long = 0) As Long
    Popup = WshPopup(strText, intSecondsToWait, strTitle, intType)
End Function

Public Function RegRead(ByVal strName As String) As Variant
    RegRead = RegReadValue(strName)
End Function

Public Sub RegWrite(ByVal strName As String, ByVal anyValue As Variant, _
                    Optional ByVal strType As String = "REG_SZ")
    RegWriteValue strName, anyValue, strType
End Sub

Public Sub RegDelete(ByVal strName As String)
    RegDeleteValueOrKey strName
End Sub

' bWaitOnReturn=True 返回退出码；False 返回 0（对齐 WSH）。
Public Function Run(ByVal strCommand As String, _
                    Optional ByVal intWindowStyle As Long = 1, _
                    Optional ByVal bWaitOnReturn As Boolean = False) As Long
    Run = WshRunProcess(strCommand, intWindowStyle, bWaitOnReturn)
End Function

Public Function Exec(ByVal strCommand As String) As WshScriptExec
    Dim e As New WshScriptExec
    e.Launch strCommand
    Set Exec = e
End Function

Public Function AppActivate(ByVal title As Variant) As Boolean
    AppActivate = WshAppActivate(CStr(title))
End Function

Public Sub SendKeys(ByVal s As String, Optional ByVal wait As Boolean = True)
    WshSendKeys s, wait
End Sub
