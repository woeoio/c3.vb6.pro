Attribute VB_Name = "modIOleInPlaceActiveObject"
Option Explicit

' ----==== LongPtr 兼容垫片 (x64 移植) ====----
' VB6 里没有 LongPtr；VBA7 起才是内建类型。这里借 VB6 允许「把 32 位 Enum 当声明类型」
' 这一点顶上: VBA7 未定义时枚举名 LongPtr 就是 32 位整数, 与原来的 Long 逐个字节等价;
' VBA7 / C3 (预定义 VBA7=True) 下整块被预处理掉, 用的是内建指针宽度类型。
#If VBA7 = 0 Then
Enum LongPtr
    [_]
End Enum
#End If

' ----==== Const ====----
Private Const S_OK As Long = &H0&
Private Const S_FALSE As Long = &H1&
Private Const WM_KEYUP As Long = &H101&
Private Const WM_KEYDOWN As Long = &H100&
Private Const CC_STDCALL As Long = &H4&
Private Const IID_Release As Long = &H8&
Private Const E_NOINTERFACE As Long = &H80004002
Private Const OLEIVERB_UIACTIVATE As Long = &HFFFFFFFC

Private Const IID_IOleObject As String = "{00000112-0000-0000-c000-000000000046}"
Private Const IID_IOleInPlaceSite As String = "{00000119-0000-0000-c000-000000000046}"
Private Const IID_IOleInPlaceActiveObject As String = "{00000117-0000-0000-c000-000000000046}"

' 这一模块是「把指针当整数存」的典型 VB6 手法 (vtable 手搓 + VarPtr/ObjPtr + DispCallFunc)。
' 32 位下 Long 恰好等于指针宽度，64 位下就是截断 + run-time error 6 Overflow
' (实测崩点: InitIPAO 里 `m_IPAO = VarPtr(m_IOleInPlaceActiveObject)`)。
' 移植口径: 凡**装指针/句柄/函数地址**的位置用 LongPtr，凡**计数/HRESULT/位域**保持 Long。
' 结构体里与 Win32 对齐的那几个 (MSG.hwnd/wParam/lParam、OLEINPLACEFRAMEINFO.hwndFrame/haccel)
' 也必须跟着改 —— 它们在 x64 上本来就是 8 字节，用 Long 会把后续字段整体读错位。

Private Enum vtb_Interfaces

    ' IUnknown
    QueryInterface = 0
    
    ' IOleObject
    GetClientSite = 4
    DoVerb = 11
    
    ' IOleInPlaceSite
    GetWindowContext = 8
    
    ' IOleInPlaceFrame / IOleInPlaceUIWindow
    SetActiveObject = 8
    
    ' IOleInPlaceActiveObject
    TranslateAccelerator = 5
    
End Enum

Private Type POINT
    X As Long
    Y As Long
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type MSG
    hwnd As LongPtr
    message As Long
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    pt As POINT
    lPrivate As Long
End Type

Private Type OLEINPLACEFRAMEINFO
    cb As Long
    fMDIApp As Long
    hwndFrame As LongPtr
    haccel As LongPtr
    cAccelEntries As Long
End Type

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type tIOleInPlaceActiveObject
    pVTable As LongPtr
End Type

Private Type tIOleInPlaceActiveObjectVTable
    VTable(0 To 9) As LongPtr
End Type

' ----==== Ole32.dll ====----
Private Declare Sub CoTaskMemFree Lib "Ole32.dll" ( _
                    ByVal hMem As LongPtr)

Private Declare Function StringFromCLSID Lib "Ole32.dll" ( _
                         ByRef pCLSID As GUID, _
                         ByRef lpszProgID As LongPtr) As Long

Private Declare Function CLSIDFromString Lib "Ole32.dll" ( _
                         ByVal pstring As LongPtr, _
                         ByRef pCLSID As GUID) As Long

' ----==== User32.dll ====----
Private Declare Function SendMessageLong Lib "user32.dll" _
                         Alias "SendMessageA" ( _
                         ByVal hwnd As LongPtr, _
                         ByVal wMsg As Long, _
                         ByVal wParam As LongPtr, _
                         ByRef lParam As LongPtr) As LongPtr

' ----==== Kernel32.dll ====----
Private Declare Sub CopyMemory Lib "Kernel32.dll" _
                    Alias "RtlMoveMemory" ( _
                    ByRef Destination As Any, _
                    ByRef Source As Any, _
                    ByVal length As Long)

Private Declare Function lstrlenW Lib "Kernel32.dll" ( _
                         ByVal lpString As LongPtr) As Long

' ----==== Oleaut32.dll Deklarationen ====----
Private Declare Function DispCallFunc Lib "Oleaut32.dll" ( _
                         ByVal pvInstance As LongPtr, _
                         ByVal oVft As Long, _
                         ByVal cc As Long, _
                         ByVal vtReturn As VbVarType, _
                         ByVal cActuals As Long, _
                         ByVal prgvt As LongPtr, _
                         ByVal prgpvarg As LongPtr, _
                         ByRef pvargResult As Variant) As Long


' ----==== Variablen ====----
Private m_IPAO As LongPtr
Private m_RefCount As Long
Private m_IOleInPlaceActiveObject As tIOleInPlaceActiveObject
Private m_IOleInPlaceActiveObjectVTable As tIOleInPlaceActiveObjectVTable

Public Sub InitIPAO()

    If m_IPAO = 0 Then

        ' ----==== Interface IOleInPlaceActiveObject  ====----
        With m_IOleInPlaceActiveObjectVTable
            .VTable(0) = ProcPtr(AddressOf QueryInterface_)
            .VTable(1) = ProcPtr(AddressOf AddRef_)
            .VTable(2) = ProcPtr(AddressOf Release_)
            .VTable(3) = ProcPtr(AddressOf GetWindow_)
            .VTable(4) = ProcPtr(AddressOf ContextSensitiveHelp_)
            .VTable(5) = ProcPtr(AddressOf TranslateAccelerator_)
            .VTable(6) = ProcPtr(AddressOf OnFrameWindowActivate_)
            .VTable(7) = ProcPtr(AddressOf OnDocWindowActivate_)
            .VTable(8) = ProcPtr(AddressOf ResizeBorder_)
            .VTable(9) = ProcPtr(AddressOf EnableModeless_)
        End With

        With m_IOleInPlaceActiveObject
            .pVTable = VarPtr(m_IOleInPlaceActiveObjectVTable)
        End With

        m_IPAO = VarPtr(m_IOleInPlaceActiveObject)
        
    End If

End Sub

Public Sub TerminateIPAO()
    
    Call Release(m_IPAO)
    
End Sub

Public Function SetIPAO(Ctrl As Object)

    Dim pIOleObject As LongPtr
    Dim pIOleClientSite As LongPtr
    Dim pIOleInPlaceSite As LongPtr
    Dim pIOleInPlaceFrame As LongPtr
    Dim pIOleInPlaceUIWindow As LongPtr
    Dim rcPos As RECT
    Dim rcClip As RECT
    Dim uFrameInfo As OLEINPLACEFRAMEINFO
    
    If Invoke(ObjPtr(Ctrl), QueryInterface, VarPtr(Str2Guid(IID_IOleObject)), _
        VarPtr(pIOleObject)) = S_OK Then
        
        If Invoke(pIOleObject, GetClientSite, VarPtr(pIOleClientSite)) = S_OK Then
        
            If Invoke(pIOleClientSite, QueryInterface, VarPtr(Str2Guid(IID_IOleInPlaceSite)), _
                VarPtr(pIOleInPlaceSite)) = S_OK Then
                
                If Invoke(pIOleInPlaceSite, GetWindowContext, _
                    VarPtr(pIOleInPlaceFrame), VarPtr(pIOleInPlaceUIWindow), _
                    VarPtr(rcPos), VarPtr(rcClip), VarPtr(uFrameInfo)) = S_OK Then
                
                    If pIOleInPlaceFrame <> 0 Then
                    
                        If Invoke(pIOleInPlaceFrame, SetActiveObject, _
                            m_IPAO, 0&) = S_OK Then

                        End If
                        
                        Call Release(pIOleInPlaceFrame)
                        
                    End If
            
                    If pIOleInPlaceUIWindow <> 0 Then
                    
                        If Invoke(pIOleInPlaceUIWindow, SetActiveObject, _
                            m_IPAO, 0&) = S_OK Then
    
                        End If
                        
                        Call Release(pIOleInPlaceUIWindow)
                        
                    Else
                
                        If Invoke(pIOleObject, DoVerb, OLEIVERB_UIACTIVATE, 0&, _
                            pIOleInPlaceSite, 0&, 0&, VarPtr(rcPos)) = S_OK Then
                    
                        End If
                    
                    End If
            
            
                End If
            
                Call Release(pIOleInPlaceSite)
            
            End If

            Call Release(pIOleClientSite)

        End If
        
        Call Release(pIOleObject)
        
    End If

End Function

' ----==== Interface IUnknown ====----
Private Function QueryInterface_(ByVal this As LongPtr, _
                                 ByRef riid As GUID, _
                                 ByRef pvObj As LongPtr) As Long

    Dim lRet As Long
    
    Select Case UCase$(Guid2Str(riid))

    Case UCase$(IID_IOleInPlaceActiveObject)

        Call AddRef_(this)
        
        pvObj = m_IPAO
        
        lRet = S_OK

    Case Else
        
        pvObj = 0
        
        lRet = E_NOINTERFACE
    
    End Select

    QueryInterface_ = lRet

End Function

Private Function AddRef_(ByVal this As LongPtr) As Long

    m_RefCount = m_RefCount + 1

    AddRef_ = m_RefCount

End Function

Private Function Release_(ByVal this As LongPtr) As Long
    
    m_RefCount = m_RefCount - 1

    If m_RefCount = 0 Then
        
        ' 原版是 CopyMemory m_IPAO, 0&, 4 —— 4 是 32 位下的指针宽度。
        ' 移植后直接按指针置零 (等价、且不会只清半只槽)。
        m_IPAO = 0
        
    End If
    
    Release_ = m_RefCount

End Function

' ----==== Interface IOleWindow ====----
Private Function GetWindow_(ByVal this As LongPtr, _
                            ByRef phwnd As LongPtr) As Long

End Function

Private Function ContextSensitiveHelp_(ByVal this As LongPtr, _
                                       ByVal fEnterMode As Long) As Long

End Function

' ----==== Interface IOleInPlaceActiveObject ====----
Private Function TranslateAccelerator_(ByVal this As LongPtr, _
                                       ByRef lpMsg As MSG) As Long
    Select Case lpMsg.message
    
        Case WM_KEYDOWN, WM_KEYUP
        
            Select Case lpMsg.wParam
            
                Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, _
                     vbKeyHome, vbKeyEnd, vbKeyPageDown, vbKeyPageUp
                    
                    Call SendMessageLong(lpMsg.hwnd, lpMsg.message, lpMsg.wParam, lpMsg.lParam)
                    
                    TranslateAccelerator_ = S_OK
                
                Case Else
                    
                    TranslateAccelerator_ = S_FALSE
                    
            End Select
            
        Case Else
        
           TranslateAccelerator_ = S_FALSE
        
    End Select

End Function

Private Function OnFrameWindowActivate_(ByVal this As LongPtr, _
                                        ByVal fActivate As Long) As Long

End Function

Private Function OnDocWindowActivate_(ByVal this As LongPtr, _
                                      ByVal fActivate As Long) As Long

End Function

Private Function ResizeBorder_(ByVal this As LongPtr, _
                               prcBorder As RECT, _
                               ByVal puiWindow As LongPtr, _
                               ByVal fFrameWindow As Long) As Long

End Function

Private Function EnableModeless_(ByVal this As LongPtr, _
                                 ByVal fEnable As Long) As Long

End Function

' ----============================================----
Private Function Invoke(ByVal pInterface As LongPtr, _
                        ByVal eInterfaceFunction As vtb_Interfaces, _
                        ParamArray arrParam()) As Variant

    If pInterface <> 0 Then
        
        Invoke = OleInvoke(pInterface, eInterfaceFunction, arrParam)

    End If

End Function

' vtable 偏移 = 序号 × 指针宽度。原版写死 `* 4`（32 位口径），x64 上 vtable 槽是
' 8 字节 —— 照旧发就把第 idx 项读成别的函数（实测 0xC000041D 用户回调致命异常）。
Private Function VtblOff(ByVal idx As Long) As Long
    Dim p As LongPtr
    VtblOff = idx * LenB(p)
End Function

Private Sub Release(ByRef pInterface As LongPtr)

    Dim varRet As Variant

    If pInterface <> 0 Then

        If DispCallFunc(pInterface, VtblOff(2), CC_STDCALL, _
            vbLong, 0&, 0&, 0&, varRet) = S_OK Then

            pInterface = 0

        End If

    End If

End Sub

Private Function OleInvoke(ByVal pInterface As LongPtr, _
                           ByVal lngCmd As Long, _
                           ParamArray arrParam()) As Variant
    
    Dim lngRet As Long
    Dim lngItem As Long
    Dim lngCount As Long
    Dim varRet As Variant
    Dim varParam As Variant
    Dim olePtr(10) As LongPtr
    Dim oleTyp(10) As Integer

    If pInterface <> 0 Then

        If UBound(arrParam) >= 0 Then

            varParam = arrParam

            If IsArray(varParam) Then varParam = varParam(0)

            lngCount = UBound(varParam)

            For lngItem = 0 To lngCount

                oleTyp(lngItem) = VarType(varParam(lngItem))
                olePtr(lngItem) = VarPtr(varParam(lngItem))

            Next

        End If

        lngRet = DispCallFunc(pInterface, VtblOff(lngCmd), CC_STDCALL, vbLong, _
            lngItem, VarPtr(oleTyp(0)), VarPtr(olePtr(0)), varRet)
            
        If lngRet <> S_OK Then
            
            'Debug.Print "Error: 0x" & Hex$(lngRet)
            
            varRet = S_FALSE
            
        End If
        
    End If

    OleInvoke = varRet

End Function

Private Function ProcPtr(ByVal ptr As LongPtr) As LongPtr

    ProcPtr = ptr

End Function

Private Function StrPtr2Str(ByVal lpStrPointer As LongPtr) As String

    Dim lLen As Long
    Dim bBuffer() As Byte

    lLen = lstrlenW(lpStrPointer) * 2

    If lLen > 0 Then

        ReDim bBuffer(lLen - 1)

        Call CopyMemory(bBuffer(0), ByVal lpStrPointer, lLen)

        Call CoTaskMemFree(lpStrPointer)

        StrPtr2Str = bBuffer

    End If

End Function

Private Function Str2Guid(ByVal str As String) As GUID

    Call CLSIDFromString(StrPtr(str), Str2Guid)
    
End Function


Private Function Guid2Str(ByRef tguid As GUID) As String

    Dim lGuid As LongPtr
    
    Call StringFromCLSID(tguid, lGuid)

    Guid2Str = StrPtr2Str(lGuid)

End Function