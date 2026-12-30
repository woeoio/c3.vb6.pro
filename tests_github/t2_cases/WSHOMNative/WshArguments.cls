VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshArguments"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshArguments 对象（原生实现，PublicNotCreatable）
' 由 WScript.Arguments 获得；数据来自 modWshom 命令行解析。
'=====================================================================
Option Explicit

Public Property Get Count() As Long
    WshParseArgs
    Count = g_CountAll
End Property

Public Property Get length() As Long
    length = Count
End Property

' Item：默认属性，按原始顺序返回第 Index 个参数（含命名参数原文）
Public Property Get Item(ByVal Index As Long) As String
Attribute Item.VB_UserMemId = 0
    WshParseArgs
    If Index < 0 Or Index >= g_CountAll Then Err.Raise 9, "WshArguments.Item", "下标越界"
    Item = g_Raw(Index)
End Property

Public Property Get Named() As WshNamed
    WshParseArgs
    Set Named = New WshNamed
End Property

Public Property Get Unnamed() As WshUnnamed
    WshParseArgs
    Set Unnamed = New WshUnnamed
End Property

' ShowUsage：原生模式无 <runtime>/<job> usage 块，按空操作处理（对齐限制，见 README）。
Public Sub ShowUsage()
    ' no-op
End Sub
