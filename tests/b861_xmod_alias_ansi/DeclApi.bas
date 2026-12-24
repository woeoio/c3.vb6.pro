Attribute VB_Name = "DeclApi"
Option Explicit

' b861: VB 名 GetModuleHandle 是 Windows SDK 的 A/W 通用宏 (/DUNICODE 下→W)；
' Alias 指向 ANSI 版 GetModuleHandleA。调用方 Form1 排在声明模块之前。
Public Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long