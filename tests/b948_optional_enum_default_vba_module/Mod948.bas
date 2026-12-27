Attribute VB_Name = "Mod948"
Option Explicit

Private Enum eTestWhen
    eTestBefore = 1
    eTestAfter = 2
End Enum

Private Function TakeWhen(Optional ByVal When As eTestWhen = eTestWhen.eTestAfter) As Long
    TakeWhen = When
End Function

Private Declare Function GetModuleHandleA Lib "kernel32" (ByVal lpModuleName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long

Public Sub Main()
    ' b948: (1) Optional enum-member default (eMsgWhen.MSG_AFTER pattern) must be
    ' applied in the callee when the caller omits the argument (Subclasser.AddMsg).
    Debug.Print "B948-ENUMDEFAULT=" & CStr(TakeWhen())

    ' b948: (2) Compiled VB6 EXE has no vba6.dll loaded, so GetModuleHandleA("vba6")
    ' and GetProcAddress(..., "EbMode") must both be 0. A fake non-zero shim made
    ' cSubclasser thunks call EbMode()==0 on the first message and self-free, which
    ' crashed later in UnSubclass during window close.
    Dim hVba As Long
    Dim pEb As Long
    Dim hK32 As Long
    hVba = GetModuleHandleA("vba6")
    pEb = GetProcAddress(hVba, "EbMode")
    hK32 = GetModuleHandleA("kernel32")
    Debug.Print "B948-VBAMOD=" & CStr(hVba)
    Debug.Print "B948-EBMODE=" & CStr(pEb)
    Debug.Print "B948-K32=" & CStr(Abs(CLng(hK32 <> 0)))
    Debug.Print "B948-DONE"
End Sub