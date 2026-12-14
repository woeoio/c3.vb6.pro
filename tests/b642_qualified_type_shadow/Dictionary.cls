VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Dictionary"
Option Explicit

' 工程内与 Scripting.Dictionary 同名的类. 裸名 `New Dictionary` / `As New Dictionary`
' 必须解析到本类 (VB6: 工程内声明优先于引用库); `Scripting.Dictionary` 必须解析到
' 类型库 coclass. Count2 = 42 是用来区分两条路径的指纹.
Public Function Count2() As Long
    Count2 = 42
End Function

Public Property Let CompareMode(ByVal v As Long)
End Property

Public Property Get CompareMode() As Long
    CompareMode = 0
End Property
