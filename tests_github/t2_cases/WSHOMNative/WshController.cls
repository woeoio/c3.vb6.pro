VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshController"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshController 对象（原生实现）
' WshController.CreateScript 创建 WshRemote。远程机器执行在原生模式下
' 不支持（微软自 Vista 起已移除远程 WSH 基础设施）；本机命令行可执行。
'=====================================================================
Option Explicit

Public Function CreateScript(ByVal strCommand As String, _
                             Optional ByVal strMachine As String = "") As WshRemote
    If Len(strMachine) > 0 Then
        If strMachine <> "." And LCase(strMachine) <> "localhost" Then
            Err.Raise wshErr_Invalid, "WshController.CreateScript", _
                "原生模式不支持远程机器执行：" & strMachine & _
                "（远程 WSH 基础设施已被微软移除）"
        End If
    End If
    Dim r As New WshRemote
    r.Init strCommand
    Set CreateScript = r
End Function
