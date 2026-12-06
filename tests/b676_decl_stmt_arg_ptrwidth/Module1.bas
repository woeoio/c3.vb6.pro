Attribute VB_Name = "Module1"
Option Explicit

' x64：把 Declare **当语句调用**（`GetTempPathW 260, StrPtr(buf)`）时，实参先求值进临时量 _agN。
' Declare 的 ByVal Long 形参在 extern 里是 intptr_t（Fix 081e：VB6 的 Long 常用来传句柄/指针），
' 临时量却按 VB 的 Long 定成 int32_t —— StrPtr() / VarPtr() 交来的 64 位指针在这里被截成 32 位，
' 调用照发，API 一解引用就是访问违例。
' 函数上下文（`r = GetTempPathW(260, StrPtr(buf))`）的实参是内联求值、直接管到形参类型上，
' 一直是好的；x86 的指针本来就是 32 位，也不受影响。普通 VB 过程的临时量按形参宽度定宽，同样无事。
' 修前：x64 段错误（0xC0000005）；x86 STMT:True FN:True。
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As Long) As Long

Public Sub Main()
    Dim buf As String, r As Long
    buf = String(260, 0)
    GetTempPathW 260, StrPtr(buf)
    r = InStr(buf, "\")
    Debug.Print "STMT:" & (r > 1)
    buf = String(260, 0)
    r = GetTempPathW(260, StrPtr(buf))
    Debug.Print "FN:" & (r > 0)
    Debug.Print "B676-DONE"
End Sub
