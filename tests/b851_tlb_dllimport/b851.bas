Attribute VB_Name = "b851"
Option Explicit

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Sub Main()
    Dim x As Long
    Dim t As Long
    Dim rc As tRECT
    Dim i As Long
    Dim p As Long
    ' 1) ?? typelib [dllimport] ???? (WinSubHook.tlb ? Kernel32/User32)
    t = GetTickCount
    Call CopyMemory(x, t, 4)
    GetWindowRect 0, rc
    ' 2) ????? typelib [dllimport] ????
    x = WinSubHook.CallWindowProc(0, 0, 0, 0, 0)
    Call WinSubHook.CopyMemory(x, t, 4)
    ' 3) LPSTR ?? -> BSTR->ANSI ??
    p = WinSubHook.GetModuleHandle("user32.dll")
    ' 4) ??? PopupMenu + ????????? UBound
    F.PopupMenu F.m1
    For i = 0 To F.mnuArr.UBound
        Debug.Print CStr(i)
    Next i
    Debug.Print CStr(t) & "|" & CStr(x) & "|" & CStr(p)
End Sub
' 5) A4: typelib ????? ObjPtr ??? vb6_VariantToObjectVal
Sub Touch(ByRef o As WinSubHook.iSubclass)
    Dim q As Long
    q = ObjPtr(o)
    Debug.Print CStr(q)
End Sub
' 6) C: ??? Public Declare ??????? (? Option Explicit ????)
Sub ReleaseTest()
    ReleaseCapture
End Sub
