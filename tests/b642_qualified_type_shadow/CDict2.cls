VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CDict2"
Option Explicit

' 限定名 + As New + 晚绑定成员 (CompareMode/Add/Count) 三处都要走类型库对象,
' 不能被同名工程类 Dictionary 折返抢走.
Private m As New Scripting.Dictionary

Public Property Let Mode(ByVal v As Long)
    m.CompareMode = v
End Property

Public Sub AddOne(ByVal k As String)
    m.Add k, 1
End Sub

Public Function Count2() As Long
    Count2 = m.Count
End Function
