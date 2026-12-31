VERSION 5.00
Begin VB.Form FrmNetStat 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "查看本地计算机各端口"
   ClientHeight    =   4650
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4050
   Icon            =   "FrmNetStat.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   4650
   ScaleWidth      =   4050
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4455
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   3855
      Begin VB.OptionButton Option1 
         Caption         =   "使用API调用方式查看"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   3120
      End
      Begin VB.OptionButton Option2 
         Caption         =   "使用Windows命令方式查看"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   2
         Top             =   2160
         Width           =   3120
      End
      Begin VB.CommandButton Command1 
         Caption         =   "确定"
         Height          =   375
         Left            =   780
         TabIndex        =   0
         Top             =   3960
         Width           =   1095
      End
      Begin VB.CommandButton Command2 
         Caption         =   "取消"
         Height          =   375
         Left            =   1980
         TabIndex        =   3
         Top             =   3960
         Width           =   1095
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   3240
         Picture         =   "FrmNetStat.frx":030A
         Top             =   240
         Width           =   480
      End
      Begin VB.Image Image2 
         Height          =   480
         Left            =   3240
         Picture         =   "FrmNetStat.frx":0614
         Top             =   2160
         Width           =   480
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "When using this option you will use Netstat used with direct API calls to Windows."
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   735
         Left            =   180
         TabIndex        =   6
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   $"FrmNetStat.frx":1F96
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   975
         Left            =   120
         TabIndex        =   5
         Top             =   2760
         Width           =   3615
      End
   End
End
Attribute VB_Name = "FrmNetStat"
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
Private Sub Command1_Click()

If Option1.Value = True Then
   FrmNetStat1.Show
   FrmNetStat1.SetFocus
End If

If Option2.Value = True Then
   FrmNetStat2.Show
   FrmNetStat2.SetFocus
End If

Unload Me

End Sub

Private Sub Command2_Click()
   Unload Me
End Sub

Private Sub Form_Load()
   Me.Height = 5130
   Me.Width = 4140
End Sub

Private Sub Form_Resize()
   On Error Resume Next
   Frame1.Move Me.ScaleWidth / 2 - Frame1.Width / 2, Me.ScaleHeight / 2 - Frame1.Height / 2
End Sub
