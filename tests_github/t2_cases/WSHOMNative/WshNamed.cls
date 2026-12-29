VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshNamed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshNamed 对象（原生实现，PublicNotCreatable）
' 命名参数集合：/name:value 或 /name（值=True），名称大小写不敏感。
'=====================================================================
Option Explicit

Public Property Get Count() As Long
    WshParseArgs
    Count = g_CountNamed
End Property

Public Property Get length() As Long
    length = Count
End Property

Public Function Exists(ByVal strName As String) As Boolean
    WshParseArgs
    Dim i As Long
    For i = 0 To g_CountNamed - 1
        If StrComp(g_NamedName(i), strName, vbTextCompare) = 0 Then
            Exists = True
            Exit Function
        End If
    Next
End Function

' Item：默认属性，返回命名参数的值（布尔命名参数返回 True）
Public Property Get Item(ByVal strName As String) As Variant
Attribute Item.VB_UserMemId = 0
    WshParseArgs
    Dim i As Long
    For i = 0 To g_CountNamed - 1
        If StrComp(g_NamedName(i), strName, vbTextCompare) = 0 Then
            If IsObject(g_NamedVal(i)) Then
                Set Item = g_NamedVal(i)
            Else
                Item = g_NamedVal(i)
            End If
            Exit Property
        End If
    Next
    Item = ""    ' 不存在 → 空串（对齐 WSH 语义）
End Property

Public Property Get Unnamed() As WshUnnamed
    WshParseArgs
    Set Unnamed = New WshUnnamed
End Property
