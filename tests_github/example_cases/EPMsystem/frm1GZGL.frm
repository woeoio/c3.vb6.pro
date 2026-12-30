VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frm1GZGL 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Form1"
   ClientHeight    =   7785
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11160
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frm1GZGL.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   7785
   ScaleWidth      =   11160
   WindowState     =   2  'Maximized
   Begin VB.PictureBox picLOAD 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   3480
      ScaleHeight     =   465
      ScaleWidth      =   4905
      TabIndex        =   17
      Top             =   1800
      Visible         =   0   'False
      Width           =   4935
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "正在处理数据，请稍候......"
         Height          =   255
         Left            =   1320
         TabIndex        =   18
         Top             =   120
         Width           =   2175
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1680
      Top             =   3600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZGL.frx":038A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZGL.frx":0924
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frm1GZGL.frx":0EBE
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   7275
      Left            =   2880
      TabIndex        =   3
      Top             =   480
      Width           =   8265
      _ExtentX        =   14579
      _ExtentY        =   12832
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      GridLines       =   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImageList3"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   0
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
   Begin VB.PictureBox PicLEFT 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   7275
      Left            =   0
      ScaleHeight     =   7245
      ScaleWidth      =   2790
      TabIndex        =   0
      Top             =   480
      Width           =   2820
      Begin MSComctlLib.ImageList ImageList3 
         Left            =   1725
         Top             =   4545
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   16
         ImageHeight     =   16
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   1
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm1GZGL.frx":1258
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin MSComctlLib.ImageList ImageList2 
         Left            =   1680
         Top             =   3840
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   24
         ImageHeight     =   24
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   4
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm1GZGL.frx":1678
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm1GZGL.frx":1D72
               Key             =   ""
            EndProperty
            BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm1GZGL.frx":246C
               Key             =   ""
            EndProperty
            BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frm1GZGL.frx":2B66
               Key             =   ""
            EndProperty
         EndProperty
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H00FFFFFF&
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
         Left            =   2490
         TabIndex        =   1
         Top             =   2145
         Width           =   255
      End
      Begin MSComctlLib.TreeView TreeView1 
         Height          =   4575
         Left            =   0
         TabIndex        =   2
         Top             =   2580
         Width           =   2790
         _ExtentX        =   4921
         _ExtentY        =   8070
         _Version        =   393217
         Indentation     =   529
         LabelEdit       =   1
         LineStyle       =   1
         Style           =   7
         ImageList       =   "ImageList1"
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label labCONUT 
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
         ForeColor       =   &H00000080&
         Height          =   255
         Left            =   1560
         TabIndex        =   7
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "当前记录："
         Height          =   255
         Left            =   600
         TabIndex        =   6
         Top             =   720
         Width           =   975
      End
      Begin VB.Image Image5 
         Height          =   240
         Left            =   240
         Picture         =   "frm1GZGL.frx":327A
         Top             =   720
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   360
         Left            =   0
         Picture         =   "frm1GZGL.frx":366D
         Top             =   240
         Width           =   360
      End
      Begin VB.Image Image2 
         Height          =   360
         Left            =   15
         Picture         =   "frm1GZGL.frx":3BF8
         Top             =   2160
         Width           =   360
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   135
         Index           =   0
         Left            =   390
         Top             =   480
         Width           =   2355
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "统计信息"
         Height          =   255
         Left            =   420
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H00E0E0E0&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   135
         Index           =   1
         Left            =   390
         Top             =   2400
         Width           =   2340
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "部门导航"
         Height          =   255
         Left            =   420
         TabIndex        =   4
         Top             =   2145
         Width           =   1110
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   480
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   11160
      _ExtentX        =   19685
      _ExtentY        =   847
      ButtonWidth     =   2223
      ButtonHeight    =   794
      Appearance      =   1
      Style           =   1
      TextAlignment   =   1
      ImageList       =   "ImageList2"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "工资设置"
            Key             =   "tolGZSZ"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "工资发放"
            Key             =   "tolGZFF"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "分类汇总"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "导出Excel"
            ImageIndex      =   4
         EndProperty
      EndProperty
      BorderStyle     =   1
      Begin VB.PictureBox Picture1 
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
         Height          =   495
         Left            =   6510
         ScaleHeight     =   495
         ScaleWidth      =   4575
         TabIndex        =   11
         Top             =   0
         Width           =   4575
         Begin VB.CommandButton cmdSSSSSSX 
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
            Left            =   600
            TabIndex        =   16
            Top             =   120
            Visible         =   0   'False
            Width           =   255
         End
         Begin VB.CheckBox Check1 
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
            Left            =   360
            TabIndex        =   15
            Top             =   120
            Value           =   1  'Checked
            Width           =   255
         End
         Begin VB.TextBox txtCZ 
            Height          =   330
            Left            =   2760
            TabIndex        =   14
            ToolTipText     =   "输入职工姓名"
            Top             =   60
            Width           =   1215
         End
         Begin VB.CommandButton cmdCZ 
            Caption         =   "查"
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
            Left            =   4080
            TabIndex        =   13
            Top             =   60
            Width           =   330
         End
         Begin VB.ComboBox Combo1 
            Height          =   345
            Left            =   960
            Style           =   2  'Dropdown List
            TabIndex        =   12
            ToolTipText     =   "选择发放月度"
            Top             =   60
            Width           =   1335
         End
         Begin VB.Image Image4 
            Height          =   240
            Left            =   0
            Picture         =   "frm1GZGL.frx":419A
            ToolTipText     =   "显示\关闭网格线"
            Top             =   120
            Width           =   240
         End
         Begin VB.Image Image3 
            Height          =   240
            Left            =   2400
            Picture         =   "frm1GZGL.frx":4724
            ToolTipText     =   "搜索"
            Top             =   120
            Width           =   240
         End
      End
   End
   Begin VB.Image Image6 
      Height          =   240
      Left            =   240
      Picture         =   "frm1GZGL.frx":4CAE
      Top             =   1200
      Width           =   240
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "当前记录："
      Height          =   255
      Left            =   360
      TabIndex        =   9
      Top             =   0
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00000080&
      Height          =   255
      Left            =   1320
      TabIndex        =   8
      Top             =   0
      Width           =   1095
   End
End
Attribute VB_Name = "frm1GZGL"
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

Dim SQL As String
Dim addLVW As ListItem
Dim Dqyd As String



Private Sub Check1_Click()
Me.ListView1.Gridlines = Me.Check1.Value
End Sub

Private Sub Check2_Click()
If Me.Check2.Value = 1 Then
    For i = 1 To Me.TreeView1.Nodes.Count
        Me.TreeView1.Nodes(i).Expanded = True
    Next
Else
    For i = 1 To Me.TreeView1.Nodes.Count
        Me.TreeView1.Nodes(i).Expanded = False
    Next
End If
End Sub



Private Sub cmdCZ_Click()
If Trim(Me.txtCZ.Text) = "" Then
    MsgBox "请输入要查找的职工姓名！", 48, "提示"
    Me.txtCZ.SetFocus
    Exit Sub
End If
SQL = "select * from 工资发放表 where 姓名 like '%" & Me.txtCZ.Text & "%'"
Call addLIST
End Sub

Private Sub cmdSSSSSSX_Click()
Call addLIST '用于刷新本窗体

End Sub

Private Sub Combo1_Click()
SQL = "select * from 工资发放表 where 月度='" & Me.Combo1.Text & "'"
Call addLIST
End Sub

Private Sub Form_Load()
Me.Caption = gXtmc


'树视图-------------------------
Call addTVW(Me.TreeView1)


'设置lvw--------------------------
With Me.ListView1
.ColumnHeaders.Add = "月度"
.ColumnHeaders.Add = "FFID"
.ColumnHeaders.Add = "姓名"
.ColumnHeaders.Add = "职务"
.ColumnHeaders.Add = "单位"
.ColumnHeaders.Add = "部门"
.ColumnHeaders.Add = "开户银行"
.ColumnHeaders.Add = "银行帐号"
.ColumnHeaders.Add = "实发工资"
.ColumnHeaders(1).Width = 1200
.ColumnHeaders(2).Width = 0
.ColumnHeaders(3).Width = 1200
.ColumnHeaders(4).Width = 1200
.ColumnHeaders(7).Width = 1700
.ColumnHeaders(8).Width = 2300
End With



'添加combo---------------------
Dqyd = Format(Date, "yyyymm") '当前月度

Me.Combo1.AddItem Dqyd
Call OpenConn
SQL = "select DISTINCT 月度 from 工资发放表"
rs.Open SQL, cn, 1, 1
Do While Not rs.EOF
    Me.Combo1.AddItem rs!月度
    rs.MoveNext
Loop
Call CloseConn

Me.Combo1.ListIndex = 0 '已经触发了combo1的click事件

End Sub

Private Sub Form_Initialize()
Call InitCommonControls 'XP效果
End Sub


Private Sub Form_Resize()  '窗体内控件尺寸
If Me.ScaleHeight > 8295 Or Me.ScaleWidth > 11280 Then
   Me.ListView1.Height = Me.ScaleHeight - Me.ListView1.Top
   Me.ListView1.Width = Me.ScaleWidth - Me.ListView1.Left
   Me.picLEFT.Height = Me.ScaleHeight - Me.picLEFT.Top
End If
Me.Picture1.Left = Me.ScaleWidth - Me.Picture1.Width - 240
End Sub



Private Sub ListView1_DblClick()
If Me.ListView1.ListItems.Count <= 0 Then Exit Sub
gGzid = Me.ListView1.SelectedItem.SubItems(1)
frm1GZFF.Show 1
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.Index
    Case Is = 2 '工资设置
        frm1GZSZ.Show 1
        
    Case Is = 3 '工资发放
        gGzid = 0
        frm1GZFF.Show 1
        
    Case Is = 4 '分类汇总
        frm1DWFFTJ.Show
        
    Case Is = 5 '导出excel
        Me.picLOAD.Left = (Me.ScaleWidth + Me.picLEFT.Width - Me.picLOAD.Width) / 2
        Me.picLOAD.Top = Me.ScaleHeight / 2 - Me.picLOAD.Height
        Me.picLOAD.Visible = True
        DoEvents '释放控制权
    
        Call openXLT("gzff.xlt")
            Call OpenConn
            SQL1 = "select * from 工资发放表 where 月度='" & Me.Combo1.Text & "'"
            rs.Open SQL1, cn, 1, 1
            i = 4
            Do While Not rs.EOF
                xlsheet.Cells(i, 1) = rs!姓名
                xlsheet.Cells(i, 2) = rs!职务
                xlsheet.Cells(i, 3) = rs!月度
                xlsheet.Cells(i, 4) = rs!单位
                xlsheet.Cells(i, 5) = rs!部门
                xlsheet.Cells(i, 6) = rs!开户银行
                xlsheet.Cells(i, 7) = rs!银行帐号
                xlsheet.Cells(i, 8) = rs!岗位工资
                xlsheet.Cells(i, 9) = rs!补贴
                xlsheet.Cells(i, 10) = rs!加班工资
                xlsheet.Cells(i, 11) = rs!效益工资
                xlsheet.Cells(i, 12) = rs!其它应发
                xlsheet.Cells(i, 13) = Val(rs!岗位工资) + Val(rs!补贴) + Val(rs!加班工资) + Val(rs!效益工资) + Val(rs!其它应发)
                xlsheet.Cells(i, 14) = rs!养老金
                xlsheet.Cells(i, 15) = rs!失业金
                xlsheet.Cells(i, 16) = rs!医保金
                xlsheet.Cells(i, 17) = rs!公积金
                xlsheet.Cells(i, 18) = rs!房水电
                xlsheet.Cells(i, 19) = rs!其它应扣
                xlsheet.Cells(i, 20) = rs!代扣税
                xlsheet.Cells(i, 21) = Val(rs!养老金) + Val(rs!失业金) + Val(rs!医保金) + Val(rs!公积金) + Val(rs!房水电) + Val(rs!其它应扣) + Val(rs!代扣税)
                xlsheet.Cells(i, 22) = (Val(rs!岗位工资) + Val(rs!补贴) + Val(rs!加班工资) + Val(rs!效益工资) + Val(rs!其它应发)) - (Val(rs!养老金) + Val(rs!失业金) + Val(rs!医保金) + Val(rs!公积金) + Val(rs!房水电) + Val(rs!其它应扣) + Val(rs!代扣税))
                xlsheet.Cells(i, 23) = rs!记录人
                xlsheet.Cells(i, 24) = rs!备注
                rs.MoveNext
                i = i + 1
            Loop
            Call CloseConn
            Call closeXLT
            
        Me.picLOAD.Visible = False
End Select
End Sub

Private Sub addLIST()
Me.picLOAD.Left = (Me.ScaleWidth + Me.picLEFT.Width - Me.picLOAD.Width) / 2
Me.picLOAD.Top = Me.ScaleHeight / 2 - Me.picLOAD.Height
Me.picLOAD.Visible = True
DoEvents '释放控制权

Me.ListView1.ListItems.Clear
Call OpenConn
rs.Open SQL, cn, 1, 1
Do While Not rs.EOF
    Set addLVW = Me.ListView1.ListItems.Add(, , rs!月度, , 1)
        addLVW.SubItems(1) = rs!ffid
        addLVW.SubItems(2) = rs!姓名
        addLVW.SubItems(3) = rs!职务
        addLVW.SubItems(4) = rs!单位
        addLVW.SubItems(5) = rs!部门
        addLVW.SubItems(6) = rs!开户银行
        addLVW.SubItems(7) = rs!银行帐号
        addLVW.SubItems(8) = Format((Val(rs!岗位工资) + Val(rs!补贴) + Val(rs!加班工资) + Val(rs!效益工资) + Val(rs!其它应发)) - (Val(rs!养老金) + Val(rs!失业金) + Val(rs!医保金) + Val(rs!公积金) + Val(rs!房水电) + Val(rs!其它应扣) + Val(rs!代扣税)), "currency")
        rs.MoveNext
Loop
Me.labCONUT.Caption = rs.RecordCount
Call CloseConn

Me.picLOAD.Visible = False
End Sub




Private Sub TreeView1_NodeClick(ByVal Node As MSComctlLib.Node)

Dim treeFlag As String
treeFlag = Left(Node.Key, 1)


Select Case treeFlag
    Case Is = "A"
            SQL = "select * from 工资发放表 where 月度='" & Me.Combo1.Text & "'"
            Call addLIST
    Case Is = "B"
            SQL = "select * from 工资发放表 where 单位='" & Node.Text & "' and 月度 = '" & Me.Combo1.Text & "'"
            Call addLIST
    Case Is = "C"
            treepath = TreeView1.SelectedItem.FullPath 'tree完整路径
            a = InStr(1, treepath, "\") '找第一个\分隔位置
            b = InStr(a + 1, treepath, "\") '找第二个 \分隔位置
            c = Mid(treepath, a + 1, b - a - 1) '将单位取出
            SQL = "select * from 工资发放表 where 单位='" & c & "' and 部门='" & Node.Text & "' and 月度='" & Me.Combo1.Text & "'"
            Call addLIST
End Select
End Sub
