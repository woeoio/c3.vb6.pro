VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshEnvironment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshEnvironment 对象（原生实现，PublicNotCreatable）
' 环境变量集合。来源：SYSTEM(注册表HKLM) / USER(HKCU) /
' VOLATILE(HKCU) / PROCESS(进程环境块)。
' 数字索引返回 "NAME=VALUE"，名称索引返回值本身。
'=====================================================================
Option Explicit

Private mKind As Long

Friend Sub Init(ByVal kind As Long)
    mKind = kind
End Sub

Public Property Get Count() As Long
    Dim list As Variant, lb As Long, ub As Long
    list = EnvList(mKind)
    lb = 0: ub = -1
    On Error Resume Next
    lb = LBound(list): ub = UBound(list)
    On Error GoTo 0
    Count = ub - lb + 1
    If Count < 0 Then Count = 0
End Property

Public Property Get length() As Long
    length = Count
End Property

' Item：默认属性（读）。数字索引 → "NAME=VALUE"；名称 → 值。
Public Property Get Item(ByVal vKey As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    If IsNumeric(vKey) Then
        Dim list As Variant, idx As Long, lb As Long, ub As Long
        list = EnvList(mKind)
        idx = CLng(vKey)
        lb = 0: ub = -1
        On Error Resume Next
        lb = LBound(list): ub = UBound(list)
        On Error GoTo 0
        If idx < lb Or idx > ub Then Err.Raise 9, "WshEnvironment.Item", "下标越界"
        Item = list(idx)
    Else
        Item = EnvReadValue(mKind, CStr(vKey))
    End If
End Property

' Item：默认属性（写）。
Public Property Let Item(ByVal vKey As Variant, ByVal RHS As Variant)
    If IsNumeric(vKey) Then
        Err.Raise wshErr_Invalid, "WshEnvironment.Item", "数字索引只读，请用变量名赋值"
    End If
    EnvWriteValue mKind, CStr(vKey), CStr(RHS)
End Property

Public Sub Remove(ByVal strName As String)
    EnvRemoveValue mKind, strName
End Sub
