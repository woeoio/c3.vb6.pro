VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshSpecialFolders"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshSpecialFolders ����ԭ��ʵ�֣�PublicNotCreatable��
' �����ļ��м��ϣ�SHGetSpecialFolderPath����
' ������˳����� wshom.ocx��16 ���ĸ�򣩡�
'=====================================================================
Option Explicit

Private mNames(0 To 15) As String
Private mCsidl(0 To 15) As Long

Private Sub Class_Initialize()
    mNames(0) = "AllUsersDesktop":     mCsidl(0) = &H19   ' CSIDL_COMMON_DESKTOPDIRECTORY
    mNames(1) = "AllUsersStartMenu":   mCsidl(1) = &H16   ' CSIDL_COMMON_STARTMENU
    mNames(2) = "AllUsersPrograms":    mCsidl(2) = &H17   ' CSIDL_COMMON_PROGRAMS
    mNames(3) = "AllUsersStartup":     mCsidl(3) = &H18   ' CSIDL_COMMON_STARTUP
    mNames(4) = "Desktop":             mCsidl(4) = &H10   ' CSIDL_DESKTOPDIRECTORY
    mNames(5) = "Favorites":           mCsidl(5) = 6
    mNames(6) = "Fonts":               mCsidl(6) = &H14   ' CSIDL_FONTS
    mNames(7) = "MyDocuments":         mCsidl(7) = 5      ' CSIDL_PERSONAL
    mNames(8) = "NetHood":             mCsidl(8) = &H13   ' CSIDL_NETHOOD
    mNames(9) = "PrintHood":           mCsidl(9) = &H1B   ' CSIDL_PRINTHOOD
    mNames(10) = "Programs":           mCsidl(10) = 2
    mNames(11) = "Recent":             mCsidl(11) = 8
    mNames(12) = "SendTo":             mCsidl(12) = 9
    mNames(13) = "StartMenu":          mCsidl(13) = &HB   ' CSIDL_STARTMENU
    mNames(14) = "Startup":            mCsidl(14) = 7
    mNames(15) = "Templates":          mCsidl(15) = &H15  ' CSIDL_TEMPLATES
End Sub

Public Property Get Count() As Long
    Count = 16
End Property

Public Property Get length() As Long
    length = 16
End Property

' Item��Ĭ�����ԡ��ַ��� �� ���Ʋ��ң����� �� 0 ��������
' �����ڵ��ļ��з��ؿմ������� WSH����
Public Property Get Item(ByVal vKey As Variant) As String
Attribute Item.VB_UserMemId = 0
    Dim i As Long, csidl As Long
    If IsNumeric(vKey) Then
        i = CLng(vKey)
        If i < 0 Or i > 15 Then Err.Raise 9, "WshSpecialFolders.Item", "�±�Խ��"
        csidl = mCsidl(i)
    Else
        Dim nm As String, found As Boolean
        nm = CStr(vKey)
        For i = 0 To 15
            If StrComp(mNames(i), nm, vbTextCompare) = 0 Then
                csidl = mCsidl(i)
                found = True
                Exit For
            End If
        Next
        If Not found Then
            Item = ""
            Exit Property
        End If
    End If
    Dim s As String
    s = Space(520)
    If SHGetSpecialFolderPathA(0&, s, csidl, 0) <> 0 Then
        Dim z As Long
        z = InStr(s, vbNullChar)
        If z <= 0 Then z = Len(s) + 1   ' C3 侧 String 出参已按首个 NUL 截断，无尾 NUL 可找
        Item = Left(s, z - 1)
    End If
End Property
