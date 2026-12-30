VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshShortcut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshShortcut ����ԭ��ʵ�֣�PublicNotCreatable��
' .lnk ��ݷ�ʽ��ͨ��?CoCreateInstance(CLSID_ShellLink) + DispCallFunc
' ֱ�� vtable ���� IShellLinkA / IPersistFile�������κ� COM �Զ�����װ��
'=====================================================================
Option Explicit

' IShellLinkA vtable������������
Private Const SL_SetPath As Long = 20
Private Const SL_GetPath As Long = 3
Private Const SL_SetDescription As Long = 7
Private Const SL_GetDescription As Long = 6
Private Const SL_SetWorkingDirectory As Long = 9
Private Const SL_GetWorkingDirectory As Long = 8
Private Const SL_SetArguments As Long = 11
Private Const SL_GetArguments As Long = 10
Private Const SL_SetHotkey As Long = 13
Private Const SL_GetHotkey As Long = 12
Private Const SL_SetShowCmd As Long = 15
Private Const SL_GetShowCmd As Long = 14
Private Const SL_SetIconLocation As Long = 17
Private Const SL_GetIconLocation As Long = 16
Private Const SL_SetRelativePath As Long = 18

' IPersistFile vtable
Private Const PF_Load As Long = 5
Private Const PF_Save As Long = 6
' IUnknown vtable
Private Const IQI As Long = 0
Private Const IRelease As Long = 2

Private Const CLSID_ShellLink As String = "{00021401-0000-0000-C000-000000000046}"
Private Const IID_IShellLinkA As String = "{000214EE-0000-0000-C000-000000000046}"
Private Const IID_IPersistFile As String = "{0000010B-0000-0000-C000-000000000046}"

Private mLink As Long        ' IShellLinkA*
Private mPF As Long          ' IPersistFile*
Private mPath As String      ' .lnk ����·��
Private mLoaded As Boolean

Private mTarget As String
Private mArgs As String
Private mDesc As String
Private mWorkDir As String
Private mIconPath As String
Private mIconIdx As Long
Private mHotkey As Integer
Private mStyle As Long
Private mRelPath As String

Private Sub Class_Initialize()
    mStyle = 1
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Dim a() As Variant, t() As Integer, r As Variant
    If mPF <> 0 Then VtInvoke mPF, IRelease * 4, 0, a, t, VT_HRESULT, r
    If mLink <> 0 Then VtInvoke mLink, IRelease * 4, 0, a, t, VT_HRESULT, r
    mPF = 0: mLink = 0
End Sub

Friend Sub SetLnkPath(ByVal path As String)
    mPath = path
    EnsureLink
    Dim a(0 To 1) As Variant, t(0 To 1) As Integer, r As Variant
    a(0) = path:                t(0) = VT_BSTR
    a(1) = 0&:                  t(1) = VT_I4      ' STGM_READ
    If VtInvoke(mPF, PF_Load * 4, 2, a, t, VT_HRESULT, r) = 0 Then
        mLoaded = True
        ReadAllFromLink
    End If
    ' ����ʧ�� �� ��Ϊ�½���ݷ�ʽ����������?WSH CreateShortcut ���壩
End Sub

Private Sub EnsureLink()
    Dim hr As Long
    If mLink = 0 Then
        Dim cls As GUID, iid As GUID
        cls = GuidFromStr(CLSID_ShellLink)
        iid = GuidFromStr(IID_IShellLinkA)
        hr = CoCreateInstance(cls, 0&, 1&, iid, mLink)   ' CLSCTX_INPROC_SERVER
        If hr <> 0 Or mLink = 0 Then
            Err.Raise (&H80070000 Or hr), "WshShell.CreateShortcut", "无法创建 IShellLink 实例"
        End If
        ' QueryInterface(IID_IPersistFile)
        Dim iidPF As GUID, ppv As Long
        Dim a(0 To 1) As Variant, t(0 To 1) As Integer, r As Variant
        iidPF = GuidFromStr(IID_IPersistFile)
        a(0) = CLng(VarPtr(iidPF)): t(0) = VT_I4
        a(1) = CLng(VarPtr(ppv)):   t(1) = VT_I4
        hr = VtInvoke(mLink, IQI * 4, 2, a, t, VT_HRESULT, r)
        If ppv = 0 Then
            Err.Raise wshErr_Invalid, "WshShell.CreateShortcut", "无法获取 IPersistFile 接口"
        End If
        mPF = ppv
    End If
End Sub

'------------------- ���أ�Load �� -------------------
Private Function LinkGetStr(ByVal vtblOffset As Long, ByVal cch As Long) As String
    Dim b() As Byte
    ReDim b(0 To cch - 1)
    Dim a(0 To 1) As Variant, t(0 To 1) As Integer, r As Variant
    a(0) = CLng(VarPtr(b(0))): t(0) = VT_I4
    a(1) = CLng(cch):          t(1) = VT_I4
    VtInvoke mLink, vtblOffset, 2, a, t, VT_HRESULT, r
    LinkGetStr = BufToStr(b)
End Function

Private Sub ReadAllFromLink()
    Dim b() As Byte, r As Variant
    Dim a(0 To 3) As Variant, t(0 To 3) As Integer, i As Long

    ' GetPath(buf, cch, WIN32_FIND_DATA*=NULL, flags=0)
    ReDim b(0 To 519)
    a(0) = CLng(VarPtr(b(0))): t(0) = VT_I4
    a(1) = 520&:               t(1) = VT_I4
    a(2) = 0&:                 t(2) = VT_I4
    a(3) = 0&:                 t(3) = VT_I4
    VtInvoke mLink, SL_GetPath * 4, 4, a, t, VT_HRESULT, r
    mTarget = BufToStr(b)

    mDesc = LinkGetStr(SL_GetDescription * 4, 520)
    mWorkDir = LinkGetStr(SL_GetWorkingDirectory * 4, 520)
    mArgs = LinkGetStr(SL_GetArguments * 4, 520)

    ' GetIconLocation(buf, cch, out int*)
    ReDim b(0 To 519)
    Dim idx As Long
    a(0) = CLng(VarPtr(b(0))):     t(0) = VT_I4
    a(1) = 520&:                   t(1) = VT_I4
    a(2) = CLng(VarPtr(idx)):      t(2) = VT_I4
    VtInvoke mLink, SL_GetIconLocation * 4, 3, a, t, VT_HRESULT, r
    mIconPath = BufToStr(b)
    mIconIdx = idx

    ' GetShowCmd(out int*)
    Dim sc As Long
    a(0) = CLng(VarPtr(sc)): t(0) = VT_I4
    VtInvoke mLink, SL_GetShowCmd * 4, 1, a, t, VT_HRESULT, r
    If sc >= 1 Then mStyle = sc

    ' GetHotkey(out WORD*)
    Dim hk As Integer
    a(0) = CLng(VarPtr(hk)): t(0) = VT_I4
    VtInvoke mLink, SL_GetHotkey * 4, 1, a, t, VT_HRESULT, r
    mHotkey = hk
End Sub

'------------------- д�루Save ǰ�� -------------------
Private Sub LinkSetStr(ByVal vtblOffset As Long, ByVal s As String)
    If Len(s) = 0 Then Exit Sub
    Dim b() As Byte
    AnsiWithNullTo s, b
    Dim a(0 To 0) As Variant, t(0 To 0) As Integer, r As Variant
    a(0) = CLng(VarPtr(b(0))): t(0) = VT_I4
    VtInvoke mLink, vtblOffset, 1, a, t, VT_HRESULT, r
End Sub

Private Sub PushAllToLink()
    If Len(mTarget) > 0 Then LinkSetStr SL_SetPath * 4, mTarget
    LinkSetStr SL_SetDescription * 4, mDesc
    LinkSetStr SL_SetWorkingDirectory * 4, mWorkDir
    LinkSetStr SL_SetArguments * 4, mArgs
    If Len(mIconPath) > 0 Then
        Dim b() As Byte
        AnsiWithNullTo mIconPath, b
        Dim a(0 To 1) As Variant, t(0 To 1) As Integer, r As Variant
        a(0) = CLng(VarPtr(b(0))): t(0) = VT_I4
        a(1) = CLng(mIconIdx):     t(1) = VT_I4
        VtInvoke mLink, SL_SetIconLocation * 4, 2, a, t, VT_HRESULT, r
    End If
    If mHotkey <> 0 Then
        Dim a2(0 To 0) As Variant, t2(0 To 0) As Integer, r2 As Variant
        a2(0) = mHotkey: t2(0) = VT_I2
        VtInvoke mLink, SL_SetHotkey * 4, 1, a2, t2, VT_HRESULT, r2
    End If
    Dim a3(0 To 0) As Variant, t3(0 To 0) As Integer, r3 As Variant
    a3(0) = CLng(mStyle): t3(0) = VT_I4
    VtInvoke mLink, SL_SetShowCmd * 4, 1, a3, t3, VT_HRESULT, r3
    If Len(mRelPath) > 0 Then
        Dim b3() As Byte
        AnsiWithNullTo mRelPath, b3
        Dim a4(0 To 1) As Variant, t4(0 To 1) As Integer, r4 As Variant
        a4(0) = CLng(VarPtr(b3(0))): t4(0) = VT_I4
        a4(1) = 0&:                  t4(1) = VT_I4
        VtInvoke mLink, SL_SetRelativePath * 4, 2, a4, t4, VT_HRESULT, r4
    End If
End Sub

'------------------- �������� -------------------
Public Property Get FullName() As String
    FullName = mPath
End Property

Public Property Get TargetPath() As String
    TargetPath = mTarget
End Property

Public Property Let TargetPath(ByVal RHS As String)
    mTarget = RHS
End Property

Public Property Get Arguments() As String
    Arguments = mArgs
End Property

Public Property Let Arguments(ByVal RHS As String)
    mArgs = RHS
End Property

Public Property Get Description() As String
    Description = mDesc
End Property

Public Property Let Description(ByVal RHS As String)
    mDesc = RHS
End Property

Public Property Get WorkingDirectory() As String
    WorkingDirectory = mWorkDir
End Property

Public Property Let WorkingDirectory(ByVal RHS As String)
    mWorkDir = RHS
End Property

Public Property Get RelativePath() As String
    RelativePath = mRelPath
End Property

Public Property Let RelativePath(ByVal RHS As String)
    mRelPath = RHS
End Property

Public Property Get WindowStyle() As Long
    WindowStyle = mStyle
End Property

Public Property Let WindowStyle(ByVal RHS As Long)
    If RHS < 0 Or RHS > 10 Then
        Err.Raise wshErr_Invalid, "WshShortcut.WindowStyle", "�Ƿ�������ʽ��" & RHS
    End If
    mStyle = RHS
End Property

' IconLocation ���� "path,index"
Public Property Get IconLocation() As String
    If Len(mIconPath) = 0 Then
        IconLocation = ""
    Else
        IconLocation = mIconPath & "," & mIconIdx
    End If
End Property

Public Property Let IconLocation(ByVal RHS As String)
    Dim p As Long
    p = InStrRev(RHS, ",")
    If p > 0 Then
        mIconPath = Left(RHS, p - 1)
        If IsNumeric(Mid(RHS, p + 1)) Then mIconIdx = CLng(Mid(RHS, p + 1))
    Else
        mIconPath = RHS
        mIconIdx = 0
    End If
End Property

' Hotkey ���� "Ctrl+Alt+T" / "SHIFT+F5"
Public Property Get Hotkey() As String
    Hotkey = HotkeyToStr(mHotkey)
End Property

Public Property Let Hotkey(ByVal RHS As String)
    mHotkey = HotkeyToVal(RHS)
End Property

'------------------- Save -------------------
Public Sub Save()
    EnsureLink
    If Len(mTarget) = 0 Then
        Err.Raise wshErr_Invalid, "WshShortcut.Save", "TargetPath Ϊ�գ��޷������ݷ�ʽ"
    End If
    PushAllToLink
    Dim a(0 To 1) As Variant, t(0 To 1) As Integer, r As Variant, hr As Long
    a(0) = mPath:  t(0) = VT_BSTR
    a(1) = 1&:     t(1) = VT_I4    ' fRemember = TRUE
    hr = VtInvoke(mPF, PF_Save * 4, 2, a, t, VT_HRESULT, r)
    If hr <> 0 Then
        Err.Raise (&H80070000 Or hr), "WshShortcut.Save", "�����ݷ�ʽʧ�ܣ�HRESULT=&H" & Hex(hr) & "����" & mPath
    End If
End Sub

'------------------- �ȼ������?-------------------
Private Function HotkeyToStr(ByVal w As Integer) As String
    Dim mods As Long, key As Long, s As String
    mods = (w \ 256) And &HFF
    key = w And &HFF
    If mods And 1 Then s = s & "Shift+"
    If mods And 2 Then s = s & "Ctrl+"
    If mods And 4 Then s = s & "Alt+"
    If mods And 8 Then s = s & "Ext+"
    HotkeyToStr = s & VkName(key)
End Function

Private Function HotkeyToVal(ByVal s As String) As Integer
    Dim parts() As String, i As Long, mods As Long, key As Long
    parts = Split(UCase(Trim(s)), "+")
    For i = LBound(parts) To UBound(parts)
        Select Case Trim(parts(i))
            Case "SHIFT": mods = mods Or 1
            Case "CTRL", "CONTROL": mods = mods Or 2
            Case "ALT": mods = mods Or 4
            Case "EXT": mods = mods Or 8
            Case ""
            Case Else
                If key = 0 Then key = VkByName(Trim(parts(i)))
        End Select
    Next
    If key = 0 Then Err.Raise wshErr_Invalid, "WshShortcut.Hotkey", "�޷������ȼ���" & s
    HotkeyToVal = key + mods * 256
End Function

Private Function VkByName(ByVal nm As String) As Long
    If Len(nm) = 1 Then
        VkByName = Asc(nm)
        Exit Function
    End If
    If Left(nm, 1) = "F" And IsNumeric(Mid(nm, 2)) Then
        Dim n As Long
        n = CLng(Mid(nm, 2))
        If n >= 1 And n <= 16 Then VkByName = &H70 + n - 1
        Exit Function
    End If
    Select Case nm
        Case "DEL", "DELETE": VkByName = 46
        Case "INS", "INSERT": VkByName = 45
        Case "END": VkByName = 35
        Case "HOME": VkByName = 36
        Case "LEFT": VkByName = 37
        Case "UP": VkByName = 38
        Case "RIGHT": VkByName = 39
        Case "DOWN": VkByName = 40
        Case "PGUP": VkByName = 33
        Case "PGDN": VkByName = 34
        Case "ENTER", "RETURN": VkByName = 13
        Case "ESC": VkByName = 27
        Case "TAB": VkByName = 9
        Case "SPACE": VkByName = 32
        Case "BS", "BACKSPACE": VkByName = 8
        Case "PAUSE": VkByName = 19
        Case "CAPSLOCK": VkByName = 20
        Case "NUMLOCK": VkByName = 144
        Case "SCROLLLOCK": VkByName = 145
        Case "PRTSC": VkByName = 44
    End Select
End Function

Private Function VkName(ByVal vk As Long) As String
    If vk >= &H70 And vk <= &H7F Then
        VkName = "F" & (vk - &H70 + 1)
        Exit Function
    End If
    Select Case vk
        Case 46: VkName = "DEL"
        Case 45: VkName = "INS"
        Case 35: VkName = "END"
        Case 36: VkName = "HOME"
        Case 37: VkName = "LEFT"
        Case 38: VkName = "UP"
        Case 39: VkName = "RIGHT"
        Case 40: VkName = "DOWN"
        Case 33: VkName = "PGUP"
        Case 34: VkName = "PGDN"
        Case 13: VkName = "ENTER"
        Case 27: VkName = "ESC"
        Case 9: VkName = "TAB"
        Case 32: VkName = "SPACE"
        Case 8: VkName = "BS"
        Case 19: VkName = "PAUSE"
        Case 20: VkName = "CAPSLOCK"
        Case 144: VkName = "NUMLOCK"
        Case 145: VkName = "SCROLLLOCK"
        Case 44: VkName = "PRTSC"
        Case Else
            If vk >= 32 And vk <= 126 Then VkName = Chr(vk)
    End Select
End Function
