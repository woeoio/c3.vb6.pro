' Fix 161b-decl-out 夹具: Declare Alias "CreateWindowExA" (显式 A 版)。
' 判据: hwnd<>0 (建窗成功); 修复前 VB 名被 SDK 宏改写成 CreateWindowExW,
' 窄 char* 当 LPCWSTR → 类名乱码 → hwnd=0。

Option Explicit

' 用户的 Declare 形态: 显式 Alias "CreateWindowExA"
Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" _
    (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, _
     ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, _
     ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, _
     ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr

Declare Function GetModuleHandleA Lib "kernel32" (ByVal n As String) As Long
Declare Function DestroyWindow Lib "user32" (ByVal h As LongPtr) As Long

Public Sub Main()
    Dim h As LongPtr
    h = CreateWindowEx(0, "STATIC", "hello", 0, 0, 0, 100, 50, 0, 0, 0, 0)
    Debug.Print "hwnd="; h
    ' 判据必须是稳定标记: hwnd 的绝对值因进程而异, 只断言 0/非 0。
    If h <> 0 Then
        Debug.Print "hwnd-ok=Y"
        DestroyWindow h
    Else
        Debug.Print "hwnd-ok=N"
    End If
End Sub
