Attribute VB_Name = "Mod690"
Option Explicit

' 接口形参走 ByVal (与 PhotoDemon `VBHacks.StartSubclassing(ByVal hWnd As Long, ByVal Thing As ISubclass, ...)` 同形)。
Public Sub TakeI(ByVal x As ISubclass)
    Dim r As Long
    r = x.WindowMsg(7, 3, 1, 2, 4)
    Debug.Print "B690-CALL=" & CStr(r)
End Sub

' === 复刻 PhotoDemon VB_Hacks.bas 的 AddressOf + ObjPtr 往返 ===
' 接口指针经 ObjPtr 变成整数交给 SetWindowSubclass 的 uIdSubclass, 回调里再以
' `As ISubclass` 收回来调 WindowMsg。这一路要同时验证: (a) ObjPtr(接口) 交出的是
' 薄指针; (b) AddressOf 回调的接口形参原样拿到那根指针。
Private Declare Function SetWindowSubclass Lib "comctl32" Alias "#410" (ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr, ByVal dwRefData As LongPtr) As Long
Private Declare Function RemoveWindowSubclass Lib "comctl32" Alias "#412" (ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal uiMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private Const WM_TEST690 As Long = &H400 + 1  ' WM_USER + 1

Public Function SubclassProc(ByVal hWnd As LongPtr, ByVal uiMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal uIdSubclass As ISubclass, ByVal dwRefData As LongPtr) As LongPtr
    If uiMsg = WM_TEST690 Then
        Debug.Print "B690-SUBCLASS=" & CStr(uIdSubclass.WindowMsg(7, 3, 1, 2, 4))
    End If
    SubclassProc = 0
End Function

Public Sub RoundTrip(ByVal hWnd As LongPtr, ByVal x As ISubclass)
    Dim r As Long
    r = SetWindowSubclass(hWnd, AddressOf SubclassProc, ObjPtr(x), 0)
    Debug.Print "B690-SETSUB=" & CStr(r)
    SendMessageW hWnd, WM_TEST690, 0, 0
    RemoveWindowSubclass hWnd, AddressOf SubclassProc, ObjPtr(x)
    Debug.Print "B690-REMOVED"
End Sub

Sub Main()
    Load Frm690
    Debug.Print "B690-DONE"
End Sub
