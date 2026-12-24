Attribute VB_Name = "DeclType"
Option Explicit

' b862: 跨模块 UDT 的定长串标量字段 (`As String * N`)。
' 声明模块排在调用模块 Form1 之后；Form1 的 With 块与直接字段赋值都必须
' 识别成内联 char[64] 目标, 发 vb6_FixedStrAssign* 而不是 vb6_BSTR_AssignMove。
Public Type TNotif
    szTip As String * 64
    uID As Long
End Type