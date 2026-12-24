Attribute VB_Name = "b848"
Option Explicit

Sub Main()
    Dim v As Long
    Dim w As Long
    ' b848: typelib 库限定常量 Lib.Member 须剥离库名、按已登记裸枚举成员折值,
    '   不再发未声明的 vb6_WinSubHook_MSG_BEFORE。
    v = WinSubHook.MSG_BEFORE
    w = WinSubHook.MSG_AFTER
    Debug.Print "B848=" & v & "/" & w
End Sub
