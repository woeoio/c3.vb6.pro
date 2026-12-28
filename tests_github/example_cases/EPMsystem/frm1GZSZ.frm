VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frm1GZSZ 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "工资设置"
   ClientHeight    =   8160
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11400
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
   ScaleHeight     =   8160
   ScaleWidth      =   11400
   StartUpPosition =   2  '屏幕中心
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   5040
      Top             =   4320
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":0354
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":06A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":09FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":0D50
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":10A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":13F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZSZ.frx":1670
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "个人工资信息"
      Enabled         =   0   'False
      Height          =   3255
      Left            =   120
      TabIndex        =   21
      Top             =   4800
      Width           =   11175
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   2895
         Left            =   120
         ScaleHeight     =   2895
         ScaleWidth      =   10935
         TabIndex        =   22
         Top             =   240
         Width           =   10935
         Begin VB.CommandButton cmdXZ 
            Caption         =   "..."
            Height          =   345
            Left            =   2300
            TabIndex        =   46
            Top             =   120
            Width           =   345
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   16
            Left            =   9960
            TabIndex        =   15
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   15
            Left            =   8400
            TabIndex        =   14
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   14
            Left            =   6720
            TabIndex        =   13
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   13
            Left            =   5280
            TabIndex        =   12
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   12
            Left            =   3840
            TabIndex        =   11
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   11
            Left            =   2400
            TabIndex        =   10
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   10
            Left            =   960
            TabIndex        =   9
            Text            =   "0"
            Top             =   2040
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   9
            Left            =   7440
            TabIndex        =   8
            Text            =   "0"
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   8
            Left            =   5760
            TabIndex        =   7
            Text            =   "0"
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   7
            Left            =   4080
            TabIndex        =   6
            Text            =   "0"
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   6
            Left            =   2400
            TabIndex        =   5
            Text            =   "0"
            Top             =   1080
            Width           =   735
         End
         Begin VB.TextBox Text1 
            Alignment       =   1  'Right Justify
            ForeColor       =   &H00800000&
            Height          =   345
            Index           =   5
            Left            =   960
            TabIndex        =   4
            Text            =   "0"
            Top             =   1080
            Width           =   735
         End
         Begin VB.ComboBox comKHYH 
            Height          =   345
            Left            =   960
            TabIndex        =   2
            Top             =   520
            Width           =   1695
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   4
            Left            =   3600
            TabIndex        =   3
            Top             =   520
            Width           =   1815
         End
         Begin VB.TextBox Text1 
            BackColor       =   &H80000018&
            Enabled         =   0   'False
            Height          =   345
            Index           =   3
            Left            =   8880
            TabIndex        =   18
            Top             =   120
            Width           =   1935
         End
         Begin VB.TextBox Text1 
            BackColor       =   &H80000018&
            Enabled         =   0   'False
            Height          =   345
            Index           =   2
            Left            =   6240
            TabIndex        =   17
            Top             =   120
            Width           =   1935
         End
         Begin VB.TextBox Text1 
            BackColor       =   &H80000018&
            Enabled         =   0   'False
            Height          =   345
            Index           =   1
            Left            =   3600
            TabIndex        =   16
            Top             =   120
            Width           =   1815
         End
         Begin VB.TextBox Text1 
            Height          =   345
            Index           =   0
            Left            =   960
            TabIndex        =   1
            Top             =   120
            Width           =   1335
         End
         Begin VB.Label labYKHJ 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   8505
            TabIndex        =   42
            Top             =   2595
            Width           =   2415
         End
         Begin VB.Label labYFHJ 
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000C000&
            Height          =   255
            Left            =   8505
            TabIndex        =   41
            Top             =   1635
            Width           =   2415
         End
         Begin VB.Label Label1 
            Caption         =   "代扣税"
            Height          =   255
            Index           =   17
            Left            =   9240
            TabIndex        =   40
            Top             =   2085
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "其它应扣"
            Height          =   255
            Index           =   16
            Left            =   7560
            TabIndex        =   39
            Top             =   2085
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "房水电"
            Height          =   255
            Index           =   15
            Left            =   6120
            TabIndex        =   38
            Top             =   2085
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "公积金"
            Height          =   255
            Index           =   14
            Left            =   4680
            TabIndex        =   37
            Top             =   2085
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "医保金"
            Height          =   255
            Index           =   13
            Left            =   3240
            TabIndex        =   36
            Top             =   2085
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "失业金"
            Height          =   255
            Index           =   12
            Left            =   1800
            TabIndex        =   35
            Top             =   2085
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "养老金"
            Height          =   255
            Index           =   11
            Left            =   315
            TabIndex        =   34
            Top             =   2085
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "其它应发"
            Height          =   255
            Index           =   10
            Left            =   6600
            TabIndex        =   33
            Top             =   1125
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "效益工资"
            Height          =   255
            Index           =   9
            Left            =   4920
            TabIndex        =   32
            Top             =   1125
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "加班工资"
            Height          =   255
            Index           =   8
            Left            =   3240
            TabIndex        =   31
            Top             =   1125
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "补贴"
            Height          =   255
            Index           =   7
            Left            =   1920
            TabIndex        =   30
            Top             =   1125
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "岗位工资"
            Height          =   255
            Index           =   6
            Left            =   120
            TabIndex        =   29
            Top             =   1125
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "银行帐号"
            Height          =   255
            Index           =   5
            Left            =   2760
            TabIndex        =   28
            Top             =   555
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "开户银行"
            Height          =   255
            Index           =   4
            Left            =   120
            TabIndex        =   27
            Top             =   555
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "部门"
            Height          =   255
            Index           =   3
            Left            =   8400
            TabIndex        =   26
            Top             =   165
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "单位"
            Height          =   255
            Index           =   2
            Left            =   5760
            TabIndex        =   25
            Top             =   165
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "职务"
            Height          =   255
            Index           =   1
            Left            =   3120
            TabIndex        =   24
            Top             =   165
            Width           =   495
         End
         Begin VB.Label Label1 
            Caption         =   "姓名"
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   23
            Top             =   165
            Width           =   495
         End
         Begin VB.Shape Shape2 
            BorderColor     =   &H00C0C0C0&
            Height          =   615
            Left            =   0
            Top             =   1920
            Width           =   10935
         End
         Begin VB.Shape Shape1 
            BorderColor     =   &H00C0C0C0&
            Height          =   615
            Left            =   0
            Top             =   960
            Width           =   10935
         End
      End
   End
   Begin MSComctlLib.ListView lvwGZXX 
      Height          =   3975
      Left            =   120
      TabIndex        =   20
      Top             =   600
      Width           =   11175
      _ExtentX        =   19711
      _ExtentY        =   7011
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   555
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   979
      ButtonWidth     =   1614
      ButtonHeight    =   926
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "新增"
            Key             =   "tolXZ"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "修改"
            Key             =   "tolXG"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "保存"
            Key             =   "tolBC"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "删除"
            Key             =   "tolSC"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "银行设置"
            Key             =   "tolYHSZ"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "导出Excel"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "退出"
            Key             =   "tolTC"
            ImageIndex      =   6
         EndProperty
      EndProperty
      BorderStyle     =   1
      Begin VB.ComboBox comXM 
         Height          =   345
         Left            =   8160
         Style           =   2  'Dropdown List
         TabIndex        =   45
         Top             =   90
         Width           =   1215
      End
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         Height          =   255
         Left            =   7800
         Picture         =   "frm1GZSZ.frx":1C0A
         ScaleHeight     =   255
         ScaleWidth      =   255
         TabIndex        =   44
         Top             =   120
         Width           =   255
      End
      Begin VB.CommandButton cmdCZ 
         Caption         =   "查"
         Height          =   345
         Left            =   10680
         TabIndex        =   43
         Top             =   90
         Width           =   345
      End
      Begin VB.TextBox txtCZ 
         Height          =   345
         Left            =   9435
         TabIndex        =   19
         Top             =   90
         Width           =   1140
      End
   End
   Begin VB.Label labCOUNT 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   8700
      TabIndex        =   47
      Top             =   4620
      Width           =   2475
   End
End
Attribute VB_Name = "frm1GZSZ"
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

Dim addLVW As ListItem
Dim SQL As String
Dim GZIDCD As Integer '工资ID传递
Dim GZGIDCD As Integer '职工ID传递



Private Sub cmdCZ_Click() '查找记录
SQL = "select gzid,gzgid,姓名,职务,单位,部门,开户银行,银行帐号 from 工资管理表 where " & Me.comXM.Text & " like '%" & Me.txtCZ & "%'"
Call addGZXX
End Sub

Private Sub cmdXZ_Click()
If Index = 0 Then frm1GZSZXZ.Show 1 '打开选择窗口
End Sub

Private Sub Form_Initialize()
Call InitCommonControls 'XP效果
End Sub




Private Sub Form_Load()
Me.Icon = MDIfrm.Icon '图标
'添加combo
Me.comXM.AddItem "姓名"
Me.comXM.AddItem "单位"
Me.comXM.AddItem "部门"
Me.comXM.ListIndex = 0

'添加银行名称
Call OpenConn
SQL1 = "select 银行名称 from 银行设置"
rs.Open SQL1, cn, 1, 1
Do While Not rs.EOF
    Me.comKHYH.AddItem rs!银行名称
    rs.MoveNext
Loop
Call CloseConn

'设定工具栏
Me.Toolbar1.Buttons(2).Enabled = False
Me.Toolbar1.Buttons(3).Enabled = False
Me.Toolbar1.Buttons(4).Enabled = False

'初始化列表

With Me.lvwGZXX
    .ColumnHeaders.Add = "序号"
    .ColumnHeaders.Add = "gzid"
    .ColumnHeaders.Add = "gzgid"
    .ColumnHeaders.Add = "姓名"
    .ColumnHeaders.Add = "职务"
    .ColumnHeaders.Add = "单位"
    .ColumnHeaders.Add = "部门"
    .ColumnHeaders.Add = "开户银行"
    .ColumnHeaders.Add = "银行帐号"
    .ColumnHeaders(1).Width = 1000
    .ColumnHeaders(2).Width = 0
    .ColumnHeaders(3).Width = 0
    .ColumnHeaders(9).Width = 2500
    
End With

SQL = "select gzid,gzgid,姓名,职务,单位,部门,开户银行,银行帐号 from 工资管理表"

Call addGZXX '添加lvwGZXX列表信息

End Sub



Private Sub lvwGZXX_Click()
If Me.lvwGZXX.ListItems.Count <= 0 Then Exit Sub

Me.Toolbar1.Buttons(1).Enabled = True
Me.Toolbar1.Buttons(2).Enabled = True
Me.Toolbar1.Buttons(3).Enabled = False
Me.Toolbar1.Buttons(4).Enabled = True
Me.Frame1.Enabled = False

GZIDCD = Me.lvwGZXX.SelectedItem.SubItems(1)

SQL = "select * from 工资管理表 where gzid=" & GZIDCD
Call OpenConn
    rs.Open SQL, cn, 1, 1
            GZGIDCD = rs!gzgid
            Me.Text1(0).Text = rs!姓名
            Me.Text1(1).Text = rs!职务
            Me.Text1(2).Text = rs!单位
            Me.Text1(3).Text = rs!部门
            Me.comKHYH.Text = rs!开户银行
            Me.Text1(4).Text = rs!银行帐号
            For i = 5 To 16
                 Me.Text1(i).Text = rs.Fields(i + 3)
            Next
Call CloseConn


End Sub

Private Sub Text1_Change(Index As Integer)
If Index = 0 Then
    Me.Text1(1).Text = ""
    Me.Text1(2).Text = ""
    Me.Text1(3).Text = ""
    Me.Tag = 0
End If
    
If Index >= 5 Then
    If IsNumeric(Me.Text1(Index).Text) = False Then
            Me.Text1(Index).Text = 0
    End If
        Me.labYFHJ.Caption = "应发合计：" & Format(Val(Me.Text1(5).Text) + Val(Me.Text1(6).Text) + Val(Me.Text1(7).Text) + Val(Me.Text1(8).Text) + Val(Me.Text1(9).Text), "0.00")
        Me.labYKHJ.Caption = "应扣合计：" & Format(Val(Me.Text1(10).Text) + Val(Me.Text1(11).Text) + Val(Me.Text1(12).Text) + Val(Me.Text1(13).Text) + Val(Me.Text1(14).Text) + Val(Me.Text1(15).Text) + Val(Me.Text1(16).Text), "0.00")
End If
End Sub


Private Sub Text1_GotFocus(Index As Integer)
If Index >= 5 Then
    Me.Text1(Index).SelStart = 0  '文本框中的文本全部选中
    Me.Text1(Index).SelLength = Len(Me.Text1(Index).Text)
End If
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.Index

    Case Is = 1 '新增按钮
        Me.Frame1.Enabled = True
        For i = 0 To 16
            Me.Text1(i).Text = ""
        Next
        Me.comKHYH.Text = ""
        Me.Toolbar1.Buttons(1).Enabled = False
        Me.Toolbar1.Buttons(2).Enabled = False
        Me.Toolbar1.Buttons(3).Enabled = True
        Me.Toolbar1.Buttons(4).Enabled = False
        GZIDCD = 0
        
    Case Is = 2 '修改按钮
        Me.Frame1.Enabled = True
        Me.Toolbar1.Buttons(1).Enabled = False
        Me.Toolbar1.Buttons(2).Enabled = False
        Me.Toolbar1.Buttons(3).Enabled = True
        Me.Toolbar1.Buttons(4).Enabled = False
        
    Case Is = 3 '保存按钮
    
        If Me.Text1(0).Text = "" Then
            MsgBox "保存失败，姓名不能为空！", 48, "提示"
            'Me.Text1(0).SetFocus
            Exit Sub
        End If
        If Me.Text1(2).Text = "" Or Me.Text1(3).Text = "" Then
            MsgBox "保存失败，请选择单位和部门！", 48, "提示"
            Exit Sub
        End If
        
        If GZIDCD = 0 Then '如果是新记录
            SQL = "select * from 工资管理表"
            Call OpenConn
                rs.Open SQL, cn, 3, 3
                rs.AddNew
                rs!gzgid = Me.Tag
                rs!姓名 = Me.Text1(0).Text
                rs!职务 = Me.Text1(1).Text
                rs!单位 = Me.Text1(2).Text
                rs!部门 = Me.Text1(3).Text
                rs!开户银行 = Me.comKHYH.Text
                rs!银行帐号 = Me.Text1(4).Text
                For i = 5 To 16
                    rs.Fields(i + 3) = Me.Text1(i).Text
                Next
                rs.Update
            Call CloseConn
             MsgBox "保存成功！", 64, "提示"
        Else '如果是修改记录
            SQL = "select * from 工资管理表 where gzid=" & GZIDCD
            Call OpenConn
                rs.Open SQL, cn, 3, 3
                rs!gzgid = GZGIDCD
                rs!姓名 = Me.Text1(0).Text
                rs!职务 = Me.Text1(1).Text
                rs!单位 = Me.Text1(2).Text
                rs!部门 = Me.Text1(3).Text
                rs!开户银行 = Me.comKHYH.Text
                rs!银行帐号 = Me.Text1(4).Text
                For i = 5 To 16
                    rs.Fields(i + 3) = Me.Text1(i).Text
                Next
                rs.Update
            Call CloseConn
             MsgBox "保存成功！", 64, "提示"
         End If
            For i = 0 To 16 '清空
                Me.Text1(i).Text = ""
            Next
            Me.comKHYH.Text = "" '清空
            
            Me.Frame1.Enabled = False
            
            SQL = "select gzid,gzgid,姓名,职务,单位,部门,开户银行,银行帐号 from 工资管理表 where " & Me.comXM.Text & " like '%" & Me.txtCZ & "%'"
            Call addGZXX
            
            Me.Toolbar1.Buttons(1).Enabled = True
            Me.Toolbar1.Buttons(2).Enabled = False
            Me.Toolbar1.Buttons(3).Enabled = False
            Me.Toolbar1.Buttons(4).Enabled = False

    Case Is = 4 '删除记录按钮
        If GZIDCD = 0 Then
            MsgBox "请选择要删除的记录！", 48, "提示"
            Exit Sub
        End If
        msg = MsgBox("确定要删除该记录吗？", vbYesNo + 64, "询问")
        If msg = vbNo Then Exit Sub
        Call OpenConn
            cn.Execute ("delete * from 工资管理表 where gzid=" & GZIDCD)
        Call CloseConn
        
        SQL = "select gzid,gzgid,姓名,职务,单位,部门,开户银行,银行帐号 from 工资管理表 where " & Me.comXM.Text & " like '%" & Me.txtCZ & "%'"
        Call addGZXX
        
        For i = 0 To 16
            Me.Text1(i).Text = ""
        Next
        Me.comKHYH.Text = ""
        
        Me.Toolbar1.Buttons(1).Enabled = True
        Me.Toolbar1.Buttons(2).Enabled = False
        Me.Toolbar1.Buttons(3).Enabled = False
        Me.Toolbar1.Buttons(4).Enabled = False
        
        GZIDCD = 0
        
    Case Is = 6
        frm1YHSZ.Show 1
        
    Case Is = 7 '导出Excel
        Call openXLT("dagz.xlt")
        Call OpenConn
        SQL1 = "select * from 工资管理表"
        rs.Open SQL1, cn, 1, 1
        i = 4
        Do While Not rs.EOF
            For j = 1 To 18
                xlsheet.Cells(i, j) = rs.Fields(j + 1)
            Next
            rs.MoveNext
            i = i + 1
        Loop
        Call CloseConn
        Call closeXLT
        
    Case Is = 8
        Unload Me
        
End Select
End Sub

Private Sub addGZXX() '添加lvwZGXX列表过程

Me.lvwGZXX.ListItems.Clear

Call OpenConn
i = 1
    rs.Open SQL, cn, 1, 1
    Do While Not rs.EOF
        Set addLVW = Me.lvwGZXX.ListItems.Add(, , i, , 5)
            addLVW.SubItems(1) = rs!GZID
            addLVW.SubItems(2) = rs!gzgid
            addLVW.SubItems(3) = rs!姓名
            addLVW.SubItems(4) = rs!职务
            addLVW.SubItems(5) = rs!单位
            addLVW.SubItems(6) = rs!部门
            addLVW.SubItems(7) = rs!开户银行
            addLVW.SubItems(8) = rs!银行帐号
            rs.MoveNext
            i = i + 1
    Loop
    Me.labCOUNT.Caption = "符合条件记录： " & rs.RecordCount & " 条"
Call CloseConn
End Sub
