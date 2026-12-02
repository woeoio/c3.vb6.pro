VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSubClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'-----------------------------------
'Autor:   Paul Caton
'-----------------------------------
Option Explicit

' ----==== LongPtr 兼容垫片 (x64 移植) ====----
#If VBA7 = 0 Then
Enum LongPtr
    [_]
End Enum
#End If

' 原版是 Paul Caton 的 self-subclass: 现场拼一串 32 位机器码 (push ebp / mov ebx,imm32 /
' call [ebx+off] …), 用 VirtualAlloc(PAGE_RWX) 拿到可执行页, 把 thunk 地址交给
' SetWindowLong(GWL_WNDPROC); 还要用 zAddressOf 按 32 位 vtable 布局扫回调方法地址,
' 用 ret N 清栈, 用 IsBadCodePtr / EbMode 做 IDE 保护。
'
' 那串机器码在 x64 上没有对应物 (寄存器传参 / shadow space / 无 ret N / 指针 8 字节),
' 但它的**目的**在 x64 上根本不需要机器码: 回调里进一个对象的方法, 用 comctl32 的
' SetWindowSubclass + AddressOf 就够, 原过程链由 DefSubclassProc 转交。
' 于是整个 thunk 机器被删掉, 换成 modSubclass 里那三条 API —— 对外接口一行没变:
'   ssc_Subclass / ssc_AddMsg / ssc_DelMsg / ssc_UnSubclass / Event WindowProc
' 32 位与 64 位、真 VB6 与 C3, 编的都是这一份实现。

Public Enum eMsgWhen
    MSG_BEFORE = 1
    MSG_AFTER = 2
    MSG_BEFORE_AFTER = MSG_BEFORE Or MSG_AFTER
End Enum

Public Event WindowProc(bHandled As Boolean, lReturn As Long, hwnd As Long, uMsg As Long, wParam As Long, lParam As Long)

Private Declare Sub CopyMemory Lib "Kernel32.dll" Alias "RtlMoveMemory" ( _
                    ByRef Destination As Any, ByRef Source As Any, ByVal length As Long)

Private m_hwnds  As Collection      ' 已子类化的 hWnd (键 = "h" & Hex)
Private m_before As Collection      ' hWnd -> "|uMsg|uMsg|" 原过程之前回调
Private m_after  As Collection      ' hWnd -> "|uMsg|uMsg|" 原过程之后回调

Private Sub Class_Terminate()

    Dim h As LongPtr
    Dim i As Long

    If m_hwnds Is Nothing Then Exit Sub

    For i = m_hwnds.Count To 1 Step -1
        h = m_hwnds(i)
        Call DetachSubclass(h, Me)
    Next i

    Set m_hwnds = Nothing
    Set m_before = Nothing
    Set m_after = Nothing

End Sub

' Subclass the specified window handle
Public Function ssc_Subclass(ByVal lng_hWnd As LongPtr, _
       Optional ByVal lParamUser As Long = 0, _
       Optional ByVal nOrdinal As Long = 1, _
       Optional ByVal oCallback As Object = Nothing, _
       Optional ByVal bIdeSafety As Boolean = True, _
       Optional ByVal bUnicode As Boolean = False) As Boolean

    ' lParamUser / nOrdinal / bIdeSafety / bUnicode 都是原 thunk 的参数:
    ' 新实现里对象由 uIdSubclass 那一槽直接带过去, 回调方法也不需要按 vtable 序号找,
    ' 所以这几项保留只为接口兼容 (调用点不用改)。

    If lng_hWnd = 0 Then Exit Function

    EnsureTables

    If Not HasKey(m_hwnds, KeyOf(lng_hWnd)) Then
        m_hwnds.Add lng_hWnd, KeyOf(lng_hWnd)
    End If

    ssc_Subclass = AttachSubclass(lng_hWnd, Me)

End Function

' UnSubclass the specified window handle
Public Sub ssc_UnSubclass(ByVal lng_hWnd As Long)

    If m_hwnds Is Nothing Then Exit Sub

    Call DetachSubclass(lng_hWnd, Me)

    On Error Resume Next
    m_hwnds.Remove KeyOf(lng_hWnd)
    On Error GoTo 0

End Sub

' Add the message value to the window handle's specified callback table
Public Sub ssc_AddMsg(ByVal lng_hWnd As Long, ByVal uMsg As Long, Optional ByVal When As eMsgWhen = MSG_AFTER)

    EnsureTables

    If When And MSG_BEFORE Then Call AddMsgTo(m_before, lng_hWnd, uMsg)
    If When And MSG_AFTER Then Call AddMsgTo(m_after, lng_hWnd, uMsg)

End Sub

' Delete the message value from the window handle's specified callback table
Public Sub ssc_DelMsg(ByVal lng_hWnd As Long, ByVal uMsg As Long, Optional ByVal When As eMsgWhen = MSG_AFTER)

    If When And MSG_BEFORE Then Call DelMsgFrom(m_before, lng_hWnd, uMsg)
    If When And MSG_AFTER Then Call DelMsgFrom(m_after, lng_hWnd, uMsg)

End Sub

' ----==== 供 modSubclass 的回调调用 (原 thunk 里由机器码做的事) ====----
' 原过程**之前**: 命中 before 表就发一次事件; 处理器把 bHandled 置 True 时可拦下该消息。
Public Sub HandleBefore(ByVal hWnd As LongPtr, ByVal uMsg As Long, _
                        ByVal wParam As LongPtr, ByVal lParam As LongPtr, _
                        ByRef bHandled As Boolean, ByRef lReturn As LongPtr)

    Dim lRet As Long

    If Not InTable(m_before, hWnd, uMsg) Then Exit Sub

    bHandled = False
    lRet = 0

    RaiseEvent WindowProc(bHandled, lRet, Lo32(hWnd), uMsg, Lo32(wParam), Lo32(lParam))

    If bHandled Then lReturn = lRet

End Sub

' 原过程**之后**: 命中 after 表就发一次事件 (返回值已由 DefSubclassProc 定下)
Public Sub HandleAfter(ByVal hWnd As LongPtr, ByVal uMsg As Long, _
                       ByVal wParam As LongPtr, ByVal lParam As LongPtr)

    Dim bHandled As Boolean
    Dim lRet As Long

    If Not InTable(m_after, hWnd, uMsg) Then Exit Sub

    RaiseEvent WindowProc(bHandled, lRet, Lo32(hWnd), uMsg, Lo32(wParam), Lo32(lParam))

End Sub

' ----==== 表与指针的小工具 ====----
Private Sub EnsureTables()

    If m_hwnds Is Nothing Then Set m_hwnds = New Collection
    If m_before Is Nothing Then Set m_before = New Collection
    If m_after Is Nothing Then Set m_after = New Collection

End Sub

Private Function KeyOf(ByVal h As LongPtr) As String
    KeyOf = "h" & Hex$(h)
End Function

Private Function HasKey(ByVal col As Collection, ByVal k As String) As Boolean

    If col Is Nothing Then Exit Function

    On Error Resume Next
    Dim v As Variant
    v = col(k)
    HasKey = (Err.Number = 0)
    On Error GoTo 0

End Function

Private Sub AddMsgTo(ByVal col As Collection, ByVal h As LongPtr, ByVal uMsg As Long)

    Dim s As String

    s = MsgList(col, h)
    If InStr(1, s, "|" & uMsg & "|") = 0 Then s = s & uMsg & "|"
    SetMsgList col, h, s

End Sub

Private Sub DelMsgFrom(ByVal col As Collection, ByVal h As LongPtr, ByVal uMsg As Long)

    If col Is Nothing Then Exit Sub

    SetMsgList col, h, Replace(MsgList(col, h), "|" & uMsg & "|", "|")

End Sub

Private Function InTable(ByVal col As Collection, ByVal h As LongPtr, ByVal uMsg As Long) As Boolean

    If col Is Nothing Then Exit Function

    ' 原写法 `v = t("m" & uMsg)` + `(Err.Number = 0)` 在真 VB6 里成立 (缺键抛 5),
    ' 但类模块里对 Collection 的默认成员调用在 C3 走晚绑定: 缺键不写 Err ⇒ 恒 True
    ' ⇒ 每条窗口消息都发一次 WindowProc 事件 (实测 x86 启动十条消息即 0xC000041D,
    ' 像素门 pre-drag 轨道绿 2045)。改成字符串表 + InStr, 不依赖错误状态也不枚举。
    InTable = (InStr(1, MsgList(col, h), "|" & uMsg & "|") > 0)

End Function

' 表的读写都走这两个助手: 缺键返回 "|" (不是错误), 写回前先删旧键。
Private Function MsgList(ByVal col As Collection, ByVal h As LongPtr) As String

    Dim v As Variant

    If col Is Nothing Then MsgList = "|": Exit Function

    On Error Resume Next
    v = col(KeyOf(h))
    On Error GoTo 0

    If IsEmpty(v) Then MsgList = "|": Exit Function
    If IsNull(v) Then MsgList = "|": Exit Function
    MsgList = CStr(v)

End Function

Private Sub SetMsgList(ByVal col As Collection, ByVal h As LongPtr, ByVal s As String)

    On Error Resume Next
    col.Remove KeyOf(h)
    On Error GoTo 0
    col.Add s, KeyOf(h)

End Sub

' 事件参数沿用原来的 4 字节 Long (VB6 兼容), 于是把指针宽度值截到低 32 位。
' 用 CopyMemory 而不是 CLng(): 后者在 x64 上遇到高位置 1 的 wParam (滚轮向下就是)
' 会触发「溢出」, 而原版 32 位里那本来就是一个正常的负数。
Private Function Lo32(ByVal p As LongPtr) As Long

    Dim l As Long

    CopyMemory l, p, 4
    Lo32 = l

End Function