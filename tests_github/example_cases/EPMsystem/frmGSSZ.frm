VERSION 5.00
Begin VB.Form frmGSXX 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4575
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6960
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4575
   ScaleWidth      =   6960
   StartUpPosition =   2  '屏幕中心
   Begin VB.CommandButton cmdBC 
      Caption         =   "保  存"
      Height          =   345
      Left            =   5160
      TabIndex        =   16
      Top             =   4080
      Width           =   1095
   End
   Begin VB.CommandButton cmdBJ 
      Caption         =   "新  增"
      Height          =   345
      Left            =   3840
      TabIndex        =   15
      Top             =   4080
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4575
      Left            =   0
      ScaleHeight     =   4515
      ScaleWidth      =   1755
      TabIndex        =   1
      Top             =   0
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "公司信息"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3615
      Left            =   2040
      TabIndex        =   0
      Top             =   240
      Width           =   4695
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Left            =   120
         ScaleHeight     =   3135
         ScaleWidth      =   4455
         TabIndex        =   2
         Top             =   240
         Width           =   4455
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   5
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   8
            Top             =   2640
            Width           =   2775
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   4
            Left            =   1320
            MaxLength       =   30
            TabIndex        =   7
            Top             =   2160
            Width           =   2775
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   3
            Left            =   1320
            MaxLength       =   10
            TabIndex        =   6
            Top             =   1680
            Width           =   2775
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   2
            Left            =   1320
            MaxLength       =   6
            TabIndex        =   5
            Top             =   1200
            Width           =   2775
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   1
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   4
            Top             =   720
            Width           =   2775
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   0
            Left            =   1320
            MaxLength       =   50
            TabIndex        =   3
            Top             =   240
            Width           =   2775
         End
         Begin VB.Label Label1 
            Caption         =   "移动电话"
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
            Index           =   5
            Left            =   360
            TabIndex        =   14
            Top             =   2700
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "联系电话"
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
            Index           =   4
            Left            =   360
            TabIndex        =   13
            Top             =   2220
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "负 责 人"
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
            Index           =   3
            Left            =   360
            TabIndex        =   12
            Top             =   1740
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "邮政编码"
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
            Index           =   2
            Left            =   360
            TabIndex        =   11
            Top             =   1260
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "公司地址"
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
            Index           =   1
            Left            =   360
            TabIndex        =   10
            Top             =   780
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "公司名称"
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
            Index           =   0
            Left            =   360
            TabIndex        =   9
            Top             =   300
            Width           =   855
         End
      End
   End
End
Attribute VB_Name = "frmGSXX"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/12/17
'描    述：企事业单位人事管理系统 Ver 2007
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************



Private Sub cmdBC_Click()
If Me.Text1(0).Text = "" Then
    MsgBox "请填写公司名称！", 48, "提示"
    Exit Sub
End If

If Me.cmdBJ.Caption = "新  增" Then
    Call OpenConn
    SQL = "select * from 公司信息"
    rs.Open SQL, cn, 3, 3
    rs.AddNew
    For i = 0 To 5
        rs.Fields(i) = Me.Text1(i).Text
    Next
    rs.Update
    Call CloseConn
Else
    Call OpenConn
    SQL = "select * from 公司信息"
    rs.Open SQL, cn, 3, 3
    For i = 0 To 5
        rs.Fields(i) = Me.Text1(i).Text
    Next
    rs.Update
    Call CloseConn
End If

MsgBox "公司信息已保存！", 64, "提示"

Me.Frame1.Enabled = False
Me.cmdBC.Enabled = False
Me.cmdBJ.Enabled = True
Me.cmdBJ.Caption = "编  辑"

End Sub

Private Sub cmdBJ_Click()
Me.Frame1.Enabled = True
Me.cmdBC.Enabled = True
Me.cmdBJ.Enabled = False
End Sub

Private Sub Form_Load()
Me.Caption = gXtmc
Me.Icon = MDIfrm.Icon
Me.Picture1.Picture = LoadPicture(App.Path & "\bg\bg2.jpg")

Call OpenConn
SQL = "select * from 公司信息"
rs.Open SQL, cn, 1, 1
If rs.RecordCount > 0 Then
    For i = 0 To 5
        Me.Text1(i).Text = rs.Fields(i)
    Next
    Me.cmdBJ.Caption = "编  辑"
End If
Call CloseConn

Me.Frame1.Enabled = False
Me.cmdBC.Enabled = False
End Sub

Private Sub Form_Initialize()
Call InitCommonControls 'XP效果
End Sub
