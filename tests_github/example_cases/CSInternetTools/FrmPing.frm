VERSION 5.00
Begin VB.Form FrmPing 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ping工具"
   ClientHeight    =   3675
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5985
   Icon            =   "FrmPing.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3675
   ScaleWidth      =   5985
   Begin VB.Frame Frame1 
      Height          =   1335
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   5775
      Begin VB.CommandButton cmdClose 
         Caption         =   "关闭"
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox Host 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   240
         TabIndex        =   1
         Text            =   "127.0.0.1"
         Top             =   450
         Width           =   2295
      End
      Begin VB.CommandButton cmdPing 
         Caption         =   "开始"
         Default         =   -1  'True
         Height          =   375
         Left            =   240
         TabIndex        =   4
         Top             =   840
         Width           =   975
      End
      Begin VB.TextBox lblPingTimes 
         Alignment       =   2  'Center
         Height          =   270
         Left            =   3600
         TabIndex        =   2
         Text            =   "4"
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox lblPacketSize 
         Alignment       =   2  'Center
         Height          =   270
         Left            =   3600
         TabIndex        =   3
         Text            =   "32"
         Top             =   960
         Width           =   1335
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   5040
         Picture         =   "FrmPing.frx":1982
         Top             =   360
         Width           =   480
      End
      Begin VB.Label lblPacket 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "包:"
         Height          =   180
         Left            =   2880
         TabIndex        =   9
         Top             =   960
         Width           =   270
      End
      Begin VB.Label lblPings 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "次数:"
         Height          =   180
         Left            =   2880
         TabIndex        =   8
         Top             =   480
         Width           =   450
      End
      Begin VB.Label lblIpHost 
         AutoSize        =   -1  'True
         BackColor       =   &H8000000B&
         BackStyle       =   0  'Transparent
         Caption         =   "IP地址或主机名:"
         Height          =   180
         Left            =   240
         TabIndex        =   7
         Top             =   180
         Width           =   1350
      End
   End
   Begin VB.TextBox txtStatus 
      Height          =   2175
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1440
      Width           =   5775
   End
End
Attribute VB_Name = "FrmPing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：2008/05/11
'描    述：很专业的网络检测实用工具集源代码
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Dim PingTimes As Integer
Dim Speed As Long
Dim IP As String
Dim KeepGoing As Integer
Dim TotalNum As Long
Dim iReturn As Long, sLowByte As String, sHighByte As String
Dim sMsg As String, HostLen As Long
Dim HOSTENT As HOSTENT, PointerToPointer As Long, ListAddress As Long
Dim WSADATA As WSADATA, DotA As Long, DotAddr As String, ListAddr As Long
Dim MaxUDP As Long, MaxSockets As Long, i As Integer
Dim Description As String, Status As String
Dim ExitTheFor As Integer
' Ping Variables
Dim bReturn As Boolean, hIP As Long
Dim szBuffer As String
Dim addr As Long
Dim RCode As String
Dim RespondingHost As String
' TRACERT Variables
Dim TraceRT As Boolean
Dim TTL As Integer
' WSock32 Constants
Const WS_VERSION_MAJOR = &H101 \ &H100 And &HFF&
Const WS_VERSION_MINOR = &H101 And &HFF&
Const MIN_SOCKETS_REQD = 0
Dim StopMe As Boolean


Private Sub cmdClose_Click()

   StopMe = True
   DoEvents
   DoEvents
   Unload Me

End Sub

Private Sub cmdPing_Click()
'Ping功能
    On Error Resume Next
    '未输入目标主机地址
    If Host.text = "" Then
        MsgBox "Please Enter A Ip/Host To Ping.", vbInformation
        Exit Sub
    End If

    If cmdPing.Caption = "Stop" Then
        StopMe = True
        cmdPing.Caption = "Ping"
        cmdClose.Enabled = True
        Exit Sub
    End If

    cmdPing.Caption = "Stop"
    cmdClose.Enabled = False
    
    '判断域名是否可解析
    If gethostbyname(Host.text) = 0 Then
        txtStatus.text = "Unable To Resolve Host"
        cmdPing.Caption = "Ping"
        cmdClose.Enabled = True
        Exit Sub
    End If
    
    Speed = 0
    PingTimes = 0
    txtStatus = ""
    szBuffer = Space(Val(lblPacketSize))
    vbWSAStartup
    If Len(Host.text) = 0 Then
        vbGetHostName
    End If
    '从主机名获取IP地址
    vbGetHostByName
    vbIcmpCreateFile
    pIPo2.TTL = Trim$(255)
    '尝试连接主机
    For Times = 1 To Val(lblPingTimes.text)
        If ExitTheFor = 1 Then ExitTheFor = 0: Exit For
        If StopMe = True Then
            StopMe = False
            Exit Sub
        End If
        vbIcmpSendEcho
    Next
    '关闭句柄并清理
    vbIcmpCloseHandle
    vbWSACleanup
    Speed = Speed / PingTimes
    txtStatus = txtStatus & vbCrLf & " Average Speed: " & Speed & "."
    txtStatus.SelStart = Len(txtStatus.text)
    cmdPing.Caption = "Ping"
    cmdClose.Enabled = True

End Sub

Public Sub GetRCode()
'获取返回代码，一次判断状态
    On Error GoTo ERROR_GetRCode

    RCode = ""
    If pIPe.Status = 0 Then RCode = "Success"
    If pIPe.Status = 11001 Then RCode = "Buffer too Small"
    If pIPe.Status = 11002 Then RCode = "Destination Unreahable"
    If pIPe.Status = 11003 Then RCode = "Destination Host Not Reachable"
    If pIPe.Status = 11004 Then RCode = "Destination Protocol Not Reachable"
    If pIPe.Status = 11005 Then RCode = "Destination Port Not Reachable"
    If pIPe.Status = 11006 Then RCode = "No Resources Available"
    If pIPe.Status = 11007 Then RCode = "Bad Option"
    If pIPe.Status = 11008 Then RCode = "Hardware Error"
    If pIPe.Status = 11009 Then RCode = "Packet too Big"
    If pIPe.Status = 11010 Then RCode = "Requested Timed Out"
    If pIPe.Status = 11011 Then RCode = "Bad Request"
    If pIPe.Status = 11012 Then RCode = "Bad Route"
    If pIPe.Status = 11014 Then RCode = "TTL Exprd Reassemb"
    If pIPe.Status = 11015 Then RCode = "Parameter Problem"
    If pIPe.Status = 11016 Then RCode = "Source Quench"
    If pIPe.Status = 11017 Then RCode = "Option too Big"
    If pIPe.Status = 11018 Then RCode = "Bad Destination"
    If pIPe.Status = 11019 Then RCode = "Address Deleted"
    If pIPe.Status = 11020 Then RCode = "Spec MTU Change"
    If pIPe.Status = 11021 Then RCode = "MTU Change"
    If pIPe.Status = 11022 Then RCode = "Unload"
    If pIPe.Status = 11050 Then RCode = "General Failure"

    DoEvents

    If RCode <> "" Then
        If RCode = "Success" Then
            '成功连接，则显示速度等信息
            Speed = Speed + Val(Trim$(CStr(pIPe2.RoundTripTime)))
            txtStatus.text = txtStatus.text + " Reply from " + RespondingHost + ": Bytes = " + Trim$(CStr(pIPe2.DataSize)) + " RTT = " + Trim$(CStr(pIPe2.RoundTripTime)) + "ms TTL = " + Trim$(CStr(pIPe2.Options.TTL)) + vbCrLf
            txtStatus.SelStart = Len(txtStatus.text)
            Exit Sub
        End If
        KeepGoing = 1
        txtStatus.text = txtStatus.text & RCode
    Else
        '连接不成功，显示提示信息
        KeepGoing = 1
        txtStatus.text = txtStatus.text & RCode
    End If
    txtStatus.SelStart = Len(txtStatus.text)

EXIT_GetRCode:
   Exit Sub

ERROR_GetRCode:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in GetRCode" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
        Case vbAbort
            Screen.MousePointer = vbDefault
            Resume EXIT_GetRCode
        Case vbRetry
            Resume
        Case vbIgnore
            Resume Next
    End Select
    Resume EXIT_GetRCode

End Sub

Public Sub vbGetHostByName()
'从主机名获取IP地址
    On Error GoTo ERROR_vbGetHostByName

    Dim szString As String
    Host = Trim$(Host.text)
    szString = String(64, &H0)
    Host = Host + Right$(szString, 64 - Len(Host.text))
    
    If gethostbyname(Host) = SOCKET_ERROR Then
        '错误
        sMsg = "Winsock Error" & Str$(WSAGetLastError())
        txtStatus = sMsg
        ExitTheFor = 1
    Else
        '获取指向地址结构的指针
        PointerToPointer = gethostbyname(Host)
        '复制地址数据到VB的结构体中
        CopyMemory HOSTENT.h_name, ByVal _
        PointerToPointer, Len(HOSTENT)
        '获取地址列表
        ListAddress = HOSTENT.h_addr_list
        '复制地址数据到VB的结构体中
        CopyMemory ListAddr, ByVal ListAddress, 4
        '获取地址列表中第一个
        CopyMemory IPLong2, ByVal ListAddr, 4
        CopyMemory addr, ByVal ListAddr, 4
        IP = Trim$(CStr(Asc(IPLong2.Byte4)) + "." + CStr(Asc(IPLong2.Byte3)) _
        + "." + CStr(Asc(IPLong2.Byte2)) + "." + CStr(Asc(IPLong2.Byte1)))
    End If

EXIT_vbGetHostByName:
    Exit Sub

ERROR_vbGetHostByName:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbGetHostByName" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
        Case vbAbort
            Screen.MousePointer = vbDefault
            Resume EXIT_vbGetHostByName
        Case vbRetry
            Resume
        Case vbIgnore
            Resume Next
    End Select
    Resume EXIT_vbGetHostByName

End Sub


Public Sub vbGetHostName()
    '获取主机名
    On Error GoTo ERROR_vbGetHostName
    
    Host = String(64, &H0)
    If gethostname(Host, HostLen) = SOCKET_ERROR Then
        '获取失败
        sMsg = "WSock32 Error" & Str$(WSAGetLastError())
        txtStatus = sMsg
        ExitTheFor = 1
    Else
        '主机名称
        Host = Left$(Trim$(Host), Len(Trim$(Host)) - 1)
        Host.text = Host
    End If

EXIT_vbGetHostName:
    Exit Sub

ERROR_vbGetHostName:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbGetHostName" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
        Case vbAbort
            Screen.MousePointer = vbDefault
            Resume EXIT_vbGetHostName
        Case vbRetry
            Resume
        Case vbIgnore
            Resume Next
    End Select
    Resume EXIT_vbGetHostName

End Sub


Public Sub vbIcmpSendEcho()
    '发送Icmp数据包，获取回音
    On Error GoTo ERROR_vbIcmpSendEcho

    Dim NbrOfPkts As Integer
    For NbrOfPkts = 1 To 1
        DoEvents
        bReturn = IcmpSendEcho(hIP, addr, szBuffer, _
                            Len(szBuffer), pIPo2, pIPe2, _
                            Len(pIPe2) + 8, 2700)
        If bReturn Then
            '成功获取回音，获取IP
            If KeepGoing = 1 Then KeepGoing = 0: Exit For
            PingTimes = PingTimes + 1
            RespondingHost = CStr(pIPe2.Address(0)) + "." _
                + CStr(pIPe2.Address(1)) + "." + _
                CStr(pIPe2.Address(2)) + "." + _
                CStr(pIPe2.Address(3))
            GetRCode
        Else
            '连接超时
            txtStatus.text = txtStatus.text + " Request Timeout" + vbCrLf
            txtStatus.SelStart = Len(txtStatus.text)
        End If
    Next NbrOfPkts

EXIT_vbIcmpSendEcho:
    Exit Sub

ERROR_vbIcmpSendEcho:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbIcmpSendEcho" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
        Case vbAbort
            Screen.MousePointer = vbDefault
            Resume EXIT_vbIcmpSendEcho
        Case vbRetry
            Resume
        Case vbIgnore
            Resume Next
    End Select
    Resume EXIT_vbIcmpSendEcho

End Sub


Sub vbWSAStartup()
'启动WSA(Windows Security Advisor)
    On Error GoTo ERROR_vbWSAStartup

    Dim wsAdata2 As WSADataType
    iReturn = WSAStartup(&H101, wsAdata2)
    If iReturn <> 0 Then
        '启动错误，代表Wsock32.dll出现错误
        txtStatus = "WSock32.dll is Not responding!"
        ExitTheFor = 1
    End If

    If LoByte(wsAdata2.wversion) < WS_VERSION_MAJOR Or _
        (LoByte(wsAdata2.wversion) = WS_VERSION_MAJOR And _
        HiByte(wsAdata2.wversion) < WS_VERSION_MINOR) Then
        'WSock32.dll的版本不对
        sHighByte = Trim$(Str$(HiByte(wsAdata2.wversion)))
        sLowByte = Trim$(Str$(LoByte(wsAdata2.wversion)))
        sMsg = "WinSock Version " & sLowByte & "." & sHighByte
        sMsg = sMsg & " is Not supported "
        txtStatus = sMsg
        ExitTheFor = 1
        End
    End If

    If wsAdata2.iMaxSockets < MIN_SOCKETS_REQD Then
        '最大Socket数不够
        sMsg = "This application requires a minimum of "
        sMsg = sMsg & Trim$(Str$(MIN_SOCKETS_REQD)) & _
            " supported sockets."
            txtStatus = sMsg
            ExitTheFor = 1
        End
    End If
    
    MaxSockets = wsAdata2.iMaxSockets

    If MaxSockets < 0 Then
        MaxSockets = 65536 + MaxSockets
    End If
    MaxUDP = wsAdata2.iMaxUdpDg

    If MaxUDP < 0 Then
        MaxUDP = 65536 + MaxUDP
    End If
    
    Description = ""
    Status = ""

EXIT_vbWSAStartup:
    Exit Sub

ERROR_vbWSAStartup:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & _
        Err.Description & vbCrLf & "in vbWSAStartup" & _
        vbCrLf & "The error occured at line: " & Erl, _
        vbAbortRetryIgnore + vbCritical, "Error")
        Case vbAbort
            Screen.MousePointer = vbDefault
            Resume EXIT_vbWSAStartup
        Case vbRetry
            Resume
        Case vbIgnore
            Resume Next
    End Select
    Resume EXIT_vbWSAStartup

End Sub


Public Function HiByte(ByVal wParam As Integer)

   On Error GoTo ERROR_HiByte

   HiByte = wParam \ &H100 And &HFF&

EXIT_HiByte:
   Exit Function

   ' #VBIDEUtilsERROR#
ERROR_HiByte:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in HiByte" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_HiByte
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_HiByte

End Function


Public Function LoByte(ByVal wParam As Integer)

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_LoByte

    LoByte = wParam And &HFF&

EXIT_LoByte:
   Exit Function

   ' #VBIDEUtilsERROR#
ERROR_LoByte:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in LoByte" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_LoByte
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_LoByte

End Function


Public Sub vbWSACleanup()

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_vbWSACleanup

    iReturn = WSACleanup()

EXIT_vbWSACleanup:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_vbWSACleanup:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbWSACleanup" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_vbWSACleanup
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_vbWSACleanup

End Sub


Public Sub vbIcmpCloseHandle()

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_vbIcmpCloseHandle

    bReturn = IcmpCloseHandle(hIP)

EXIT_vbIcmpCloseHandle:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_vbIcmpCloseHandle:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbIcmpCloseHandle" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_vbIcmpCloseHandle
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_vbIcmpCloseHandle

End Sub


Public Sub vbIcmpCreateFile()

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_vbIcmpCreateFile

    hIP = IcmpCreateFile()

EXIT_vbIcmpCreateFile:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_vbIcmpCreateFile:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in vbIcmpCreateFile" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_vbIcmpCreateFile
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_vbIcmpCreateFile

End Sub


Private Sub Form_Load()

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_Form_Load

   Me.Height = 3870
   Me.Width = 6105

   StopMe = False
   Dim mWSD As WSADataType
   lV = WSAStartup(&H202, mWSD)
   vbWSAStartup
   vbWSACleanup

EXIT_Form_Load:
   Exit Sub

ERROR_Form_Load:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in Form_Load" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_Form_Load
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_Form_Load

End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

   On Error GoTo ERROR_Form_QueryUnload

If cmdPing.Caption = "Stop" Then
Cancel = True
Exit Sub
End If

EXIT_Form_QueryUnload:
   Exit Sub

ERROR_Form_QueryUnload:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in Form_QueryUnload" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_Form_QueryUnload
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_Form_QueryUnload

End Sub

Private Sub Form_Resize()
   On Error Resume Next
   Frame1.Move Me.ScaleWidth / 2 - Frame1.Width / 2, Frame1.Top
   txtStatus.Move txtStatus.Left, txtStatus.Top, Me.ScaleWidth - 200, Me.ScaleHeight - 1300
End Sub

Private Sub Host_KeyDown(KeyCode As Integer, Shift As Integer)

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_Host_KeyDown

   If KeyCode = vbKeyReturn Then
      Call cmdPing_Click
      DoEvents
   End If

EXIT_Host_KeyDown:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_Host_KeyDown:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in Host_KeyDown" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_Host_KeyDown
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_Host_KeyDown

End Sub

Private Sub Host_LostFocus()

On Error Resume Next
Host.text = Replace(Host.text, " ", "", 1, , vbTextCompare)

End Sub

Private Sub lblPacketSize_LostFocus()

On Error Resume Next
lblPacketSize.text = Replace(lblPacketSize.text, " ", "", 1, , vbTextCompare)

End Sub

Private Sub lblPingTimes_LostFocus()


On Error Resume Next
lblPingTimes.text = Replace(lblPingTimes.text, " ", "", 1, , vbTextCompare)

End Sub
