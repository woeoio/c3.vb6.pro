Attribute VB_Name = "B654Udt"
' 账 §56.58（C2059 族）：Public Type 在 .bas 里，窗体持有该 UDT 的数组，
' 并把数组经 ByRef 数组形参拷出去 —— 发码站在 .c 顶部铸 UDT 深拷贝助手，
' 但该 TU 只有 UDT 的前向声明。PhotoDemon dialog_AutosaveWarning.c 的
' 7 条 C2059（第 7/9/673/677/776/785/801 行）就是这个形状。
Option Explicit

Public Type AutosaveXML
    xmlPath As String
    friendlyName As String
End Type
