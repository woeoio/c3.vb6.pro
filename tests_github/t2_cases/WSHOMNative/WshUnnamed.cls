VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshUnnamed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshUnnamed 对象（原生实现，PublicNotCreatable）
' 未命名参数集合（0 基索引）。也被 EnumNetworkDrives /
' EnumPrinterConnections 复用为"值对集合"容器。
'=====================================================================
Option Explicit

Private mItems() As Variant
Private mN As Long

Friend Sub AddItem(ByVal v As Variant)
    If mN = 0 Then ReDim mItems(0 To 15)
    If mN > UBound(mItems) Then ReDim Preserve mItems(0 To UBound(mItems) * 2 + 1)
    mItems(mN) = v
    mN = mN + 1
End Sub

Public Property Get Count() As Long
    Count = mN
End Property

Public Property Get length() As Long
    length = mN
End Property

' Item：默认属性，0 基索引
Public Property Get Item(ByVal Index As Long) As Variant
Attribute Item.VB_UserMemId = 0
    If Index < 0 Or Index >= mN Then Err.Raise 9, "WshUnnamed.Item", "下标越界"
    If IsObject(mItems(Index)) Then
        Set Item = mItems(Index)
    Else
        Item = mItems(Index)
    End If
End Property
