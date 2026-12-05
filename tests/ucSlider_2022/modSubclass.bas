Attribute VB_Name = "modSubclass"
Option Explicit

' ----==== LongPtr 兼容垫片 (x64 移植) ====----
#If VBA7 = 0 Then
Enum LongPtr
    [_]
End Enum
#End If

' comctl32 的子类化三件套, 取代 clsSubClass 里那套自造机器码 thunk:
'   #410 SetWindowSubclass / #412 RemoveWindowSubclass / #413 DefSubclassProc
' 这三条从 comctl32 5.8 (XP) 起就有, 32 位与 64 位同名同序; 原过程链由 DefSubclassProc
' 转交, 于是不再需要「保存原 WndProc 地址 + ret N 清栈 + 扫 vtable 找方法地址」那一整套。
'
' 回调的第 5 个槽 uIdSubclass 是 UINT_PTR, 这里直接放对象指针, 形参声明成类引用
' (与 tests/BalloonTooltips/mdlSubclass.bas 同形, 那边用的是接口) —— 于是 thunk 想模拟的
' 「把 hwnd/msg/wParam/lParam 交给某个对象的方法」变成一行普通调用。
Private Declare Function SetWindowSubclass Lib "comctl32" Alias "#410" ( _
    ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr, _
    ByVal dwRefData As LongPtr) As Long

Private Declare Function RemoveWindowSubclass Lib "comctl32" Alias "#412" ( _
    ByVal hWnd As LongPtr, ByVal pfnSubclass As LongPtr, ByVal uIdSubclass As LongPtr) As Long

Private Declare Function DefSubclassProc Lib "comctl32" Alias "#413" ( _
    ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

' 注意形参顺序必须与 SUBCLASSPROC 一致:
'   (HWND, UINT, WPARAM, LPARAM, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
Public Function SubclassWndProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, _
                                ByVal wParam As LongPtr, ByVal lParam As LongPtr, _
                                ByVal Subclass As clsSubClass, ByVal dwRefData As LongPtr) As LongPtr

    Dim bHandled As Boolean
    Dim lRet As LongPtr

    If Subclass Is Nothing Then
        SubclassWndProc = DefSubclassProc(hWnd, uMsg, wParam, lParam)
        Exit Function
    End If

    ' 注: 形参是类引用, 但它是从窗口数据槽里取回来的裸指针 ⇒ 这两行调用走的是
    ' 「接收者不是 IDispatch」的兼容出口, stderr 上会留 [C3_LATEBIND_MISS] site=DispView。
    ' 与 tests/BalloonTooltips/mdlSubclass.bas 同形 (那边用接口), 调用照样落地。
    Subclass.HandleBefore hWnd, uMsg, wParam, lParam, bHandled, lRet

    If bHandled Then
        SubclassWndProc = lRet
    Else
        SubclassWndProc = DefSubclassProc(hWnd, uMsg, wParam, lParam)
        Subclass.HandleAfter hWnd, uMsg, wParam, lParam
    End If

End Function

Public Function AttachSubclass(ByVal hWnd As LongPtr, ByVal oCallback As clsSubClass) As Boolean

    If hWnd = 0 Then Exit Function
    If oCallback Is Nothing Then Exit Function

    AttachSubclass = (SetWindowSubclass(hWnd, AddressOf SubclassWndProc, ObjPtr(oCallback), 0&) <> 0)

End Function

Public Sub DetachSubclass(ByVal hWnd As LongPtr, ByVal oCallback As clsSubClass)

    If hWnd = 0 Then Exit Sub
    If oCallback Is Nothing Then Exit Sub

    Call RemoveWindowSubclass(hWnd, AddressOf SubclassWndProc, ObjPtr(oCallback))

End Sub