VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CJ2"
Option Explicit

' 裸名 `As New Dictionary` → 工程类 (字段初始化仍走 vb6_cls_Dictionary_New).
Public RootItem As New Dictionary

Private Sub Class_Initialize()
    RootItem.CompareMode = 0
End Sub

Public Property Get Mode() As Long
    Mode = RootItem.CompareMode
End Property
