VERSION 5.00
Begin VB.Form frmQuery 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "驱动器索引选项"
   ClientHeight    =   3645
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5565
   Icon            =   "frmQuery.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3645
   ScaleWidth      =   5565
   StartUpPosition =   2  '屏幕中心
   Begin VB.CommandButton cmdSet 
      Caption         =   "开始索引"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Index           =   0
      Left            =   3870
      TabIndex        =   0
      Top             =   2910
      Width           =   1515
   End
   Begin VB.CheckBox chkIndex 
      Caption         =   "允许自动创建索引"
      Height          =   225
      Left            =   150
      TabIndex        =   16
      Top             =   840
      Width           =   2205
   End
   Begin VB.PictureBox picOptions 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   150
      ScaleHeight     =   1215
      ScaleWidth      =   2505
      TabIndex        =   10
      Top             =   1140
      Width           =   2505
      Begin VB.ComboBox cbDays 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmQuery.frx":038A
         Left            =   840
         List            =   "frmQuery.frx":038C
         TabIndex        =   11
         Text            =   "Combo1"
         Top             =   870
         Width           =   1335
      End
      Begin VB.OptionButton optIndex 
         Caption         =   "12 小时"
         Height          =   225
         Index           =   0
         Left            =   0
         TabIndex        =   14
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton optIndex 
         Caption         =   "24 小时"
         Height          =   225
         Index           =   1
         Left            =   0
         TabIndex        =   13
         Top             =   630
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optIndex 
         Caption         =   "每隔:"
         Height          =   225
         Index           =   2
         Left            =   0
         TabIndex        =   12
         Top             =   960
         Width           =   1065
      End
      Begin VB.Label lblNotice 
         AutoSize        =   -1  'True
         Caption         =   "间隔:"
         Height          =   180
         Left            =   0
         TabIndex        =   15
         Top             =   60
         Width           =   450
      End
   End
   Begin VB.CheckBox chkStart 
      Caption         =   "在系统托盘中"
      Height          =   225
      Left            =   180
      TabIndex        =   9
      Top             =   2790
      Value           =   1  'Checked
      Width           =   2685
   End
   Begin VB.CommandButton cmdSet 
      Caption         =   "完成"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Index           =   1
      Left            =   3870
      TabIndex        =   5
      Top             =   2910
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.DriveListBox Drive1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3240
      TabIndex        =   1
      Top             =   1230
      Width           =   1965
   End
   Begin VB.Label lblInfo 
      AutoSize        =   -1  'True
      Caption         =   "状态: 正在扫描驱动器"
      Height          =   180
      Index           =   1
      Left            =   135
      TabIndex        =   17
      Top             =   3390
      Width           =   1800
   End
   Begin VB.Label lblStats 
      AutoSize        =   -1  'True
      Caption         =   "估计用时:"
      Height          =   180
      Index           =   2
      Left            =   2640
      TabIndex        =   8
      Top             =   2340
      Width           =   810
   End
   Begin VB.Label lblStats 
      AutoSize        =   -1  'True
      Caption         =   "已用空间:"
      Height          =   180
      Index           =   1
      Left            =   2790
      TabIndex        =   7
      Top             =   2070
      Width           =   810
   End
   Begin VB.Label lblStats 
      AutoSize        =   -1  'True
      Caption         =   "驱动器:"
      Height          =   180
      Index           =   0
      Left            =   3240
      TabIndex        =   6
      Top             =   1800
      Width           =   630
   End
   Begin VB.Label lblInfo 
      AutoSize        =   -1  'True
      Caption         =   "开始索引"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   7.5
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   150
      Index           =   4
      Left            =   1650
      TabIndex        =   4
      Top             =   510
      Width           =   600
   End
   Begin VB.Label lblInfo 
      Caption         =   "您的驱动器还没有创建索引。您可以选择现在，和指定周期性的扫描来保持数据库及时更新。选择一个选项，并选择开始扫描。"
      Height          =   795
      Index           =   3
      Left            =   180
      TabIndex        =   3
      Top             =   90
      Width           =   5115
   End
   Begin VB.Label lblInfo 
      AutoSize        =   -1  'True
      Caption         =   "选择驱动器"
      Height          =   180
      Index           =   2
      Left            =   3240
      TabIndex        =   2
      Top             =   1020
      Width           =   900
   End
End
Attribute VB_Name = "frmQuery"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:38:34
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：frmQuery
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:38:34
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

Private m_lCount                As Long
Private m_lRefNum               As Long
Private m_dStatCnt              As Double
Private m_bSaveIndex            As Boolean
Private m_bChange               As Boolean


Private Sub chkIndex_Click()
'/* scheduler switch

    frmMain.chkIndex.Value = Me.chkIndex.Value
    If chkIndex.Value Then
        If chkIndex.Value Then
            Select Case True
            Case optIndex(0).Value
                Schedule_Add 1
            Case optIndex(1).Value
                Schedule_Add 2
            Case optIndex(2).Value
                Schedule_Add 3, cbDays.ListIndex
            End Select
        End If
    Else
        Schedule_Remove
    End If

End Sub

Private Sub chkStart_Click()

    frmMain.chkStart(2).Value = Me.chkStart.Value
    
End Sub

Private Sub cmdSet_Click(Index As Integer)

Dim sPath As String

    Select Case Index
    Case 0
    '/* start indexing
    sPath = left$(Drive1.Drive, 2) & Chr$(92)
    lblInfo(1).Visible = True
    lblInfo(1).Caption = "状态: 正在搜索驱动器 " & sPath
    cmdSet(0).Enabled = False
    
    '/* store last indexed drive
    With New clsLightning
        .Write_DWord HKEY_CURRENT_USER, m_sRegPath, "lstidx", Drive1.ListIndex
        .Write_String HKEY_CURRENT_USER, m_sRegPath, "drvpath", left$(Drive1.Drive, 2) & Chr$(92)
    End With
    
    '/* set save flag and start indexing
    With frmMain
        .Progress_Load
        .Index_Start sPath
    End With

    '/* unload
    Case 1
        cmdSet(0).Visible = True
        cmdSet(0).Enabled = True
        cmdSet(1).Visible = False
        frmMain.SetFocus
        Unload Me
    End Select
    
End Sub

Public Sub Drive_Reflect()

    m_bChange = True
    Me.Drive1.ListIndex = frmMain.Drive1.ListIndex
    Me.chkStart.Value = frmMain.chkStart(2).Value
    
End Sub

Private Sub Drive1_Change()

Dim sIndPath As String

On Error Resume Next

    '/* mirror drive changes
    If Not m_bChange Then
        frmMain.Drive_Reflect
    Else
        Get_Stats
        m_bChange = False
        Exit Sub
    End If

    sIndPath = App.Path & "\index" & CInt(Drive1.ListIndex) & ".dat"
    frmMain.txtPath.Text = left$(Drive1.Drive, 2) & Chr$(92)
    '/* loader switch
    If m_bChange Then Exit Sub

    '/* test for index, if exists, load
    '/* if not, invoke indexing dialog
    If File_Exists(sIndPath) Then
        cmdSet(0).Enabled = False
        lblInfo(1).Caption = "索引驱动器: " & left$(Drive1.Drive, 2) & Chr$(92) & " 已载入."
        cmdSet(0).Visible = False
        cmdSet(1).Visible = True
    Else
        lblInfo(1).Caption = "当前驱动器没有建立索引: " & left$(Drive1.Drive, 2) & Chr$(92)
        Get_Stats
        cmdSet(0).Visible = True
        cmdSet(0).Enabled = True
        cmdSet(1).Visible = False
    End If

On Error GoTo 0

End Sub

Private Sub Get_Stats()

Dim lEstimate   As Long

    '/* get a rough scan time estimate
    '/* based on partition size, I will
    '/* add processor speed to equation lator
    m_lRefNum = Drive_Used(left$(Drive1.Drive, 2) & Chr$(92))
    lEstimate = m_lRefNum / 190
    lblStats(0).Caption = "驱动器: " & left$(Drive1.Drive, 2) & Chr$(92)
    lblStats(1).Caption = "已用空间: " & m_lRefNum & " MB"
    lblStats(2).Caption = "估计扫描用时: " & lEstimate & " 秒"
    
End Sub

Private Sub Form_Load()

Dim i   As Integer

    lblInfo(1).Caption = "请选择一个驱动器执行索引磁盘."
    m_lRefNum = Drive_Used(left$(Drive1.Drive, 2) & Chr$(92))
    
    Me.Drive1.ListIndex = frmMain.Drive1.ListIndex
    Me.chkIndex.Value = frmMain.chkIndex.Value
    Me.optIndex(0).Value = frmMain.optIndex(0).Value
    Me.optIndex(1).Value = frmMain.optIndex(1).Value
    Me.optIndex(2).Value = frmMain.optIndex(2).Value
    
    '/* sched days
    With cbDays
        .AddItem "星期一", 0
        .AddItem "星期二", 1
        .AddItem "星期三", 2
        .AddItem "星期四", 3
        .AddItem "星期五", 4
        .AddItem "星期六", 5
        .AddItem "星期日", 6
        .ListIndex = 0
    End With
    
    Get_Stats

End Sub

Private Sub optIndex_Click(Index As Integer)

    If Not Forms = 1 Then
        frmMain.optIndex(Index).Value = True
    End If
    
End Sub
