VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmNetStat1 
   Caption         =   "端口查看(API函数调用)"
   ClientHeight    =   4875
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7710
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmNetStat1.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   4875
   ScaleWidth      =   7710
   Begin VB.Timer Timer2 
      Interval        =   1000
      Left            =   6480
      Top             =   4080
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   5280
      TabIndex        =   2
      Text            =   "60"
      Top             =   4080
      Width           =   375
   End
   Begin VB.CheckBox Check1 
      Caption         =   "更新时间"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3720
      TabIndex        =   1
      Top             =   4080
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "更新列表"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6360
      TabIndex        =   0
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   0
      Top             =   4440
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   3975
      Left            =   135
      TabIndex        =   3
      Top             =   0
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   7011
      View            =   3
      Sorted          =   -1  'True
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   5
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "本地 IP"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   1
         Text            =   "本地端口"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   2
         Text            =   "远程 IP"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   3
         Text            =   "远程端口"
         Object.Width           =   2540
      EndProperty
      BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   2
         SubItemIndex    =   4
         Text            =   "状态"
         Object.Width           =   2540
      EndProperty
   End
   Begin VB.Label Label3 
      Caption         =   "秒."
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5760
      TabIndex        =   6
      Top             =   4080
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "列表中数量:"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   5
      Top             =   4095
      Width           =   2760
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   135
      TabIndex        =   4
      Top             =   4560
      Width           =   7455
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   120
      Picture         =   "FrmNetStat1.frx":030A
      Top             =   4080
      Width           =   480
   End
End
Attribute VB_Name = "FrmNetStat1"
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
Dim X As Long
Private Sub Command1_Click()
    '获取端口信息
    On Error GoTo ERROR_Command1_Click
    'TcpTable结构体
    Dim pTcpTable As MIB_TCPTABLE
    Dim pdwSize As Long
    Dim bOrder As Long
    Dim nRet As Long
    Dim i As Integer, s As String
    ListView1.ListItems.Clear
    DoEvents
    '调用GetTcpTable函数，获取TcpTable信息
    nRet = GetTcpTable(pTcpTable, pdwSize, bOrder)
    nRet = GetTcpTable(pTcpTable, pdwSize, bOrder)
    '在ListView中显示返回结果
    For i = 0 To pTcpTable.dwNumEntries - 1
       If pTcpTable.table(i).dwState - 1 <> MIB_TCP_STATE_LISTEN Then
          Set Item = ListView1.ListItems.Add(, , c_ip(pTcpTable.table(i).dwLocalAddr))
          '本地端口
          Item.SubItems(1) = c_port(pTcpTable.table(i).dwLocalPort)
          '远程地址
          Item.SubItems(2) = c_ip(pTcpTable.table(i).dwRemoteAddr)
          '远程端口
          Item.SubItems(3) = c_port(pTcpTable.table(i).dwRemotePort)
          Item.SubItems(4) = c_state(pTcpTable.table(i).dwState - 1)
        Else
          Set Item = ListView1.ListItems.Add(, , c_ip(pTcpTable.table(i).dwLocalAddr))
          Item.SubItems(1) = c_port(pTcpTable.table(i).dwLocalPort)
          Item.SubItems(2) = c_ip(pTcpTable.table(i).dwRemoteAddr)
          Item.SubItems(3) = "0"
          Item.SubItems(4) = c_state(pTcpTable.table(i).dwState - 1)
       End If
    Next
    DoEvents
    Me.MousePointer = vbNormal
    Label2.Caption = "列表更新于: " & Date & " " & Time
    Command1.Enabled = True
    
EXIT_Command1_Click:
    Exit Sub
    
ERROR_Command1_Click:
    '错误处理
    Select Case MsgBox("Error " & Err.Number & ": " & Err.Description & vbCrLf & "in Command1_Click" & vbCrLf & "The error occured at line: " & Erl, vbAbortRetryIgnore + vbCritical, "Error")
       Case vbAbort
          Screen.MousePointer = vbDefault
          Resume EXIT_Command1_Click
       Case vbRetry
          Resume
       Case vbIgnore
          Resume Next
    End Select
    Resume EXIT_Command1_Click

End Sub

Private Sub Form_Load()

X = 0
Call Command1_Click

End Sub

Private Sub Form_Resize()
   On Error Resume Next
   ListView1.Move 100, 100, Me.ScaleWidth - 200, Me.ScaleHeight - 1000
   DoEvents
   ListView1.ColumnHeaders(1).Width = Me.ListView1.Width / 5 - 63
   ListView1.ColumnHeaders(2).Width = Me.ListView1.Width / 5 - 63
   ListView1.ColumnHeaders(3).Width = Me.ListView1.Width / 5 - 63
   ListView1.ColumnHeaders(4).Width = Me.ListView1.Width / 5 - 63
   ListView1.ColumnHeaders(5).Width = Me.ListView1.Width / 5 - 63
   DoEvents
   Command1.Move Me.ScaleWidth - 1350, ListView1.Height + 150, Command1.Width, Command1.Height
   Label3.Move Me.ScaleWidth - 1965, ListView1.Height + 150, Label3.Width, Label3.Height
   Text1.Move Me.ScaleWidth - 2400, ListView1.Height + 150, Text1.Width, Text1.Height
   Check1.Move Me.ScaleWidth - 3855, ListView1.Height + 150, Check1.Width, Check1.Height
   Image1.Move Image1.Left, ListView1.Height + 150, Image1.Width, Image1.Height
   Label1.Move 650, ListView1.Height + 150, Label1.Width, Label1.Height
   Label2.Move 0, Me.ScaleHeight - 300, Me.ScaleWidth, Label2.Height
End Sub

Private Sub Timer1_Timer()

Label1.Caption = "Total In List: " & ListView1.ListItems.Count

End Sub


Private Sub Timer2_Timer()

On Error Resume Next

   If Check1.Value = 1 Then
      X = X + 1
      If X >= Text1.text Then
         Command1_Click
         X = 0
      End If
   Else
      X = 0
   End If
End Sub
