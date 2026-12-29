VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "WshNetwork"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=====================================================================
' WSHOMNative - WshNetwork 对象（原生实现）
' 计算机名/用户信息 + 网络驱动器/打印机管理（mpr.dll + winspool）。
'=====================================================================
Option Explicit

Private Const RESOURCETYPE_DISK As Long = 1
Private Const RESOURCETYPE_PRINT As Long = 2
Private Const RESOURCE_CONNECTED As Long = 1
Private Const CONNECT_UPDATE_PROFILE As Long = 1

Private Const PRINTER_ENUM_LOCAL As Long = 2
Private Const PRINTER_ENUM_CONNECTIONS As Long = 4

Private mComputer As String, mUser As String, mDomain As String

'------------------- 属性 -------------------
Public Property Get ComputerName() As String
    If Len(mComputer) = 0 Then mComputer = WshComputerName()
    ComputerName = mComputer
End Property

Public Property Get UserName() As String
    If Len(mUser) = 0 Then mUser = WshUserName()
    UserName = mUser
End Property

Public Property Get UserDomain() As String
    If Len(mDomain) = 0 Then mDomain = WshUserDomain()
    UserDomain = mDomain
End Property

'------------------- 网络驱动器 -------------------
Public Sub MapNetworkDrive(ByVal strLocalName As String, ByVal strRemoteName As String, _
                           Optional ByVal bUpdateProfile As Boolean = False, _
                           Optional ByVal strUser As String = "", _
                           Optional ByVal strPassword As String = "")
    Dim nr As NETRESOURCEA
    nr.dwType = RESOURCETYPE_DISK
    Dim b1() As Byte, b2() As Byte
    AnsiWithNullTo strLocalName, b1
    AnsiWithNullTo strRemoteName, b2
    nr.lpLocalName = VarPtr(b1(0))
    nr.lpRemoteName = VarPtr(b2(0))
    Dim fl As Long
    If bUpdateProfile Then fl = CONNECT_UPDATE_PROFILE
    Dim hr As Long
    If Len(strUser) > 0 Then
        hr = WNetAddConnection2A(nr, ByVal strPassword, ByVal strUser, fl)
    Else
        hr = WNetAddConnection2A(nr, 0&, 0&, fl)
    End If
    If hr <> 0 Then
        Err.Raise (&H80070000 Or hr), "WshNetwork.MapNetworkDrive", _
            "映射网络驱动器失败（错误 " & hr & "）：" & strLocalName & " -> " & strRemoteName
    End If
End Sub

Public Sub RemoveNetworkDrive(ByVal strName As String, _
                              Optional ByVal bForce As Boolean = False, _
                              Optional ByVal bUpdateProfile As Boolean = False)
    Dim fl As Long
    If bUpdateProfile Then fl = CONNECT_UPDATE_PROFILE
    Dim hr As Long
    hr = WNetCancelConnection2A(strName, fl, IIf(bForce, 1, 0))
    If hr <> 0 Then
        Err.Raise (&H80070000 Or hr), "WshNetwork.RemoveNetworkDrive", _
            "断开网络驱动器失败（错误 " & hr & "）：" & strName
    End If
End Sub

' 枚举已连接网络驱动器：0=盘符, 1=UNC, 2=盘符, ...（对齐 WSH 值对布局）
Public Function EnumNetworkDrives() As WshUnnamed
    Dim o As New WshUnnamed
    Dim hEnum As Long
    If WNetOpenEnumA(RESOURCE_CONNECTED, RESOURCETYPE_DISK, 0, 0&, hEnum) = 0 Then
        Dim b() As Byte, cnt As Long, sz As Long
        cnt = 256
        sz = 65536
        ReDim b(0 To sz - 1)
        If WNetEnumResourceA(hEnum, cnt, b(0), sz) = 0 Then
            Dim i As Long, base As Long
            Dim lpLocal As Long, lpRemote As Long
            For i = 0 To cnt - 1
                base = i * 32    ' sizeof(NETRESOURCEA)
                CopyMemA VarPtr(lpLocal), VarPtr(b(base + 16)), 4
                CopyMemA VarPtr(lpRemote), VarPtr(b(base + 20)), 4
                If lpLocal <> 0 And lpRemote <> 0 Then
                    o.AddItem PtrToAnsiStr(lpLocal)
                    o.AddItem PtrToAnsiStr(lpRemote)
                End If
            Next
        End If
        WNetCloseEnum hEnum
    End If
    Set EnumNetworkDrives = o
End Function

'------------------- 打印机 -------------------
' 将远程打印机映射到本地端口（如 "LPT1:"）
Public Sub AddPrinterConnection(ByVal strLocalName As String, ByVal strRemoteName As String)
    Dim nr As NETRESOURCEA
    nr.dwType = RESOURCETYPE_PRINT
    Dim b1() As Byte, b2() As Byte
    AnsiWithNullTo strLocalName, b1
    AnsiWithNullTo strRemoteName, b2
    nr.lpLocalName = VarPtr(b1(0))
    nr.lpRemoteName = VarPtr(b2(0))
    Dim hr As Long
    hr = WNetAddConnection2A(nr, 0&, 0&, 0)
    If hr <> 0 Then
        Err.Raise (&H80070000 Or hr), "WshNetwork.AddPrinterConnection", _
            "连接打印机失败（错误 " & hr & "）：" & strLocalName & " -> " & strRemoteName
    End If
End Sub

' 添加 Windows 打印机连接。UNC 路径直连；本地 INF 驱动安装方式不支持（见 README）。
Public Sub AddWindowsPrinterConnection(ByVal strPrinterPath As String, _
                                       Optional ByVal strDriverName As String = "", _
                                       Optional ByVal strPort As String = "")
    If Left(strPrinterPath, 2) = "\\" Then
        If AddPrinterConnectionA(strPrinterPath) = 0 Then Exit Sub
        Err.Raise (&H80070000 Or Err.LastDllError), "WshNetwork.AddWindowsPrinterConnection", _
            "添加打印机连接失败：" & strPrinterPath
    Else
        Err.Raise wshErr_Invalid, "WshNetwork.AddWindowsPrinterConnection", _
            "原生实现仅支持 UNC 打印机路径（\\server\printer）；本地 INF 驱动安装不受支持"
    End If
End Sub

Public Sub RemovePrinterConnection(ByVal strName As String, _
                                   Optional ByVal bForce As Boolean = False, _
                                   Optional ByVal bUpdateProfile As Boolean = False)
    If Left(strName, 2) = "\\" Then
        Dim hr As Long
        hr = WNetCancelConnection2A(strName, IIf(bUpdateProfile, CONNECT_UPDATE_PROFILE, 0), IIf(bForce, 1, 0))
        If hr <> 0 Then
            Err.Raise (&H80070000 Or hr), "WshNetwork.RemovePrinterConnection", _
                "断开打印机失败（错误 " & hr & "）：" & strName
        End If
    Else
        DeletePrinterConnectionA strName
    End If
End Sub

Public Sub SetDefaultPrinter(ByVal strPrinterName As String)
    If SetDefaultPrinterA(strPrinterName) = 0 Then
        Err.Raise (&H80070000 Or Err.LastDllError), "WshNetwork.SetDefaultPrinter", _
            "设置默认打印机失败：" & strPrinterName
    End If
End Sub

' 枚举打印机连接：0=打印机名, 1=端口, 2=打印机名, ...（PRINTER_INFO_2A）
Public Function EnumPrinterConnections() As WshUnnamed
    Dim o As New WshUnnamed
    Dim need As Long, ret As Long, buf() As Byte
    ' 第一次调用取所需缓冲区大小
    EnumPrintersA PRINTER_ENUM_LOCAL Or PRINTER_ENUM_CONNECTIONS, vbNullString, 2, ByVal 0&, 0, need, ret
    If need > 0 Then
        ReDim buf(0 To need - 1)
        If EnumPrintersA(PRINTER_ENUM_LOCAL Or PRINTER_ENUM_CONNECTIONS, vbNullString, 2, buf(0), need, need, ret) <> 0 Then
            ' PRINTER_INFO_2A = 80 字节；pPrinterName @ +4, pPortName @ +12
            Dim i As Long, base As Long, lpName As Long, lpPort As Long
            For i = 0 To ret - 1
                base = i * 80
                CopyMemA VarPtr(lpName), VarPtr(buf(base + 4)), 4
                CopyMemA VarPtr(lpPort), VarPtr(buf(base + 12)), 4
                If lpName <> 0 Then o.AddItem PtrToAnsiStr(lpName)
                If lpPort <> 0 Then o.AddItem PtrToAnsiStr(lpPort)
            Next
        End If
    End If
    Set EnumPrinterConnections = o
End Function
