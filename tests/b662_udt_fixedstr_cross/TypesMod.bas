Attribute VB_Name = "TypesMod"
Option Explicit

' 跨模块 UDT 定长串: C ABI 是内联 char[N], 没有所有权。
Public Type FixedRec
    Key As String * 4
    Value As String * 4
    Notes As String
    Count As Long
End Type
