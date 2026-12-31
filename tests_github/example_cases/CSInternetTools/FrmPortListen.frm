VERSION 5.00
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form FrmPortListen 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "端口侦听"
   ClientHeight    =   3795
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4530
   Icon            =   "FrmPortListen.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3795
   ScaleWidth      =   4530
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1695
      Left            =   120
      TabIndex        =   6
      Top             =   0
      Width           =   4335
      Begin VB.CommandButton cmdConnect 
         Caption         =   "开始"
         Default         =   -1  'True
         Height          =   375
         Left            =   3000
         TabIndex        =   3
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdDisconnect 
         Caption         =   "停止"
         Enabled         =   0   'False
         Height          =   375
         Left            =   3000
         TabIndex        =   4
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optTCP 
         Caption         =   "TCP/IP"
         Height          =   195
         Left            =   840
         TabIndex        =   1
         Top             =   960
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optUDP 
         Caption         =   "UDP"
         Height          =   195
         Left            =   840
         TabIndex        =   2
         Top             =   1320
         Width           =   735
      End
      Begin VB.TextBox port3 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   600
         MaxLength       =   5
         TabIndex        =   0
         Text            =   "1979"
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Close 
         Caption         =   "关闭"
         Height          =   375
         Left            =   3000
         TabIndex        =   5
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "FrmPortListen.frx":1D12
         Top             =   960
         Width           =   480
      End
      Begin VB.Label Label2 
         Caption         =   "协议:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "端口:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.TextBox txtStatus 
      BackColor       =   &H80000009&
      ForeColor       =   &H80000007&
      Height          =   1815
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   1800
      Width           =   4335
   End
   Begin MSWinsockLib.Winsock ws1 
      Left            =   4080
      Top             =   480
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmPortListen"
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
Private Sub Close_Click()

   On Error GoTo ERROR_Close_Click

   Unload Me

EXIT_Close_Click:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_Close_Click:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in Close_Click" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_Close_Click
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_Close_Click

End Sub

Private Sub cmdConnect_Click()
'开始监听端口
    On Error GoTo ERROR_cmdConnect_Click

    If port3.text = "" Then
        '未输入正确的端口号
        MsgBox "Please Enter A Port Number", vbCritical
        Exit Sub
    End If

    cmdConnect.Enabled = False
    port3.Enabled = False
    cmdDisconnect.Enabled = True
    txtStatus = ""
    '确定是TCP协议还是UDP协议
    If optTCP = True Then
       ws1.protocol = 0 ' sckTCPProtocol (OCX typelib may be absent on GA runner)
    End If
    If optUDP = True Then
       ws1.protocol = 1 ' sckUDPProtocol (OCX typelib may be absent on GA runner)
    End If
    On Error GoTo PortIsOpen
    ws1.Close
    ws1.LocalPort = port3.text
    '开始监听
    ws1.listen
    Exit Sub
PortIsOpen:
    ws1.Close
    If Err.Number = 10048 Then
        '端口已经打开
        txtStatus = "The port " & port3.text & " is already open."
    Else
        '其他错误
        txtStatus = "Error: " & Err.Number & vbCrLf & "   " & Err.Description
    End If
    cmdDisconnect.Enabled = False
    port3.Enabled = True
    cmdConnect.Enabled = True
    
EXIT_cmdConnect_Click:
    Exit Sub
    
ERROR_cmdConnect_Click:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in cmdConnect_Click" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
       Case vbAbort
          Screen.MousePointer = vbDefault
          Resume EXIT_cmdConnect_Click
       Case vbRetry
          Resume
       Case vbIgnore
          Resume Next
    End Select
    Resume EXIT_cmdConnect_Click

End Sub

Private Sub cmdDisconnect_Click()
    '停止端口侦听
    On Error GoTo ERROR_cmdDisconnect_Click
    '关闭Winsock控件
    ws1.Close
    cmdDisconnect.Enabled = False
    port3.Enabled = True
    cmdConnect.Enabled = True

EXIT_cmdDisconnect_Click:
    Exit Sub
    
ERROR_cmdDisconnect_Click:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in cmdDisconnect_Click" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
       Case vbAbort
          Screen.MousePointer = vbDefault
          Resume EXIT_cmdDisconnect_Click
       Case vbRetry
          Resume
       Case vbIgnore
          Resume Next
    End Select
    Resume EXIT_cmdDisconnect_Click

End Sub


Private Sub Form_Load()

Me.Height = 3855
Me.Width = 4650

optTCP = True

End Sub


Private Sub Form_Resize()

On Error Resume Next
Frame1.Move Me.ScaleWidth / 2 - Frame1.Width / 2, Frame1.Top
txtStatus.Move txtStatus.Left, txtStatus.Top, Me.ScaleWidth - 200, Me.ScaleHeight - 1600

End Sub

Private Sub port3_KeyDown(KeyCode As Integer, Shift As Integer)

   ' #VBIDEUtilsERROR#
   On Error GoTo ERROR_port3_KeyDown

   If KeyCode = vbKeyReturn Then
      Call cmdConnect_Click
      DoEvents
   End If

EXIT_port3_KeyDown:
   Exit Sub

   ' #VBIDEUtilsERROR#
ERROR_port3_KeyDown:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in port3_KeyDown" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_port3_KeyDown
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_port3_KeyDown

End Sub

Private Sub port3_LostFocus()

   On Error GoTo ERROR_port3_LostFocus

   port3.text = Replace(port3.text, " ", "", 1, , vbTextCompare)

EXIT_port3_LostFocus:
   Exit Sub

ERROR_port3_LostFocus:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in port3_LostFocus" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_port3_LostFocus
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_port3_LostFocus

End Sub

Private Sub ws1_ConnectionRequest(ByVal requestID As Long)
   On Error GoTo ERROR_ws1_ConnectionRequest

   txtStatus.text = txtStatus.text & vbCrLf & "Connection" & " - " & Date & " " & Time

EXIT_ws1_ConnectionRequest:
   Exit Sub

ERROR_ws1_ConnectionRequest:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in ws1_ConnectionRequest" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_ws1_ConnectionRequest
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_ws1_ConnectionRequest

End Sub

Private Sub ws1_DataArrival(ByVal bytesTotal As Long)

   On Error GoTo ERROR_ws1_DataArrival

   Dim strdata As String
   ws1.GetData strdata
   txtStatus.text = txtStatus.text & vbCrLf & " - " & strdata & " - " & Date & " " & Time

EXIT_ws1_DataArrival:
   Exit Sub

ERROR_ws1_DataArrival:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in ws1_DataArrival" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_ws1_DataArrival
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_ws1_DataArrival

End Sub

Private Sub ws1_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)

   On Error GoTo ERROR_ws1_Error

txtStatus = txtStatus.text & vbCrLf & "Winsock Error: " & Number & vbCrLf & "   " & descriptoin & " - " & Date & " " & Time

EXIT_ws1_Error:
   Exit Sub

ERROR_ws1_Error:
   Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in ws1_Error" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
      Case vbAbort
         Screen.MousePointer = vbDefault
         Resume EXIT_ws1_Error
      Case vbRetry
         Resume
      Case vbIgnore
         Resume Next
   End Select
   Resume EXIT_ws1_Error

End Sub
