Attribute VB_Name = "b853"
Option Explicit

Public Sub HookIt(Owner As WinSubHook.iSubclass)
    Dim q As Long
    q = ObjPtr(Owner)
    Debug.Print CStr(q)
End Sub

Public Sub SetPos(target As Form)
    Dim x As Long
    x = target.Left / 15
    target.Top = x
End Sub