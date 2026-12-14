VERSION 5.00
Begin VB.UserControl X717Uc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "X717Uc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' b717: 标量返回的公有 Function 必须进 ucMethods 表。
' 现场: PhotoDemon pdButtonToolbox.ctl:504 `Public Function GetWidth() As Long`,
' Toolbar_ToolSelect.frm:898 经 `Dim targetObject As Object` 晚绑定读它 => 438。
' 旧收集闸门是正向名单(只放 Variant/工程类/Object档/Enum), 标量被顺手挡在表外;
' 而同一枚 UC 的 SetWidth(Sub) 在表里 => 写侧通、读侧断。
' b679 夹具当年明确挂起这一档("返回标量/字符串/日期的仍不桥"), 本夹具就是那一档。
Public Function GetWidth() As Long
    GetWidth = 120
End Function

Public Function GetCount() As Integer
    GetCount = 7
End Function

Public Function GetRatio() As Single
    GetRatio = 1.5
End Function

Public Function GetPrecise() As Double
    GetPrecise = 2.25
End Function

' Boolean 原生 int16_t: _Generic 会挑 short 档(VT_I2), 必须显式 vb6_VariantBool。
Public Function GetFlag() As Boolean
    GetFlag = True
End Function

Public Function GetLabel() As String
    GetLabel = "hello"
End Function

' Date 原生 double: _Generic 会挑 double 档(VT_R8), 必须显式 vb6_VariantDate。
Public Function GetStamp() As Date
    GetStamp = #1/2/2020#
End Function

Public Function GetTiny() As Byte
    GetTiny = 9
End Function

' 对照: Sub(无返回类型)本来就在表里, 本刀不得改动它的行为。
Public Sub SetWidth(ByVal w As Long)
    ' 空实现, 只验分派不验副作用
End Sub