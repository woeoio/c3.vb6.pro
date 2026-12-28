VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frm1GZSZXZ 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "请选择职工"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7455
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
   ScaleHeight     =   5460
   ScaleWidth      =   7455
   StartUpPosition =   2  '屏幕中心
   Begin VB.PictureBox Picture1 
      BackColor       =   &H8000000D&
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
      Left            =   0
      ScaleHeight     =   495
      ScaleWidth      =   7455
      TabIndex        =   1
      Top             =   0
      Width           =   7455
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "双击选择职工"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   10.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   120
         Width           =   1695
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1260
      Top             =   855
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
            Picture         =   "frm1GZSZXZ.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvwZG 
      Height          =   4695
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   8281
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      SmallIcons      =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      NumItems        =   0
   End
End
Attribute VB_Name = "frm1GZSZXZ"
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
Private Sub Form_Load()
Me.Icon = MDIfrm.Icon '图标

With Me.lvwZG
.ColumnHeaders.Add = "姓名"
.ColumnHeaders.Add = "ZGID"
.ColumnHeaders.Add = "职务"
.ColumnHeaders.Add = "单位"
.ColumnHeaders.Add = "部门"
.ColumnHeaders(2).Width = 0
.ColumnHeaders(4).Width = 1900
.ColumnHeaders(5).Width = 1900
End With

Call OpenConn
SQL = "select zgid,姓名,职务,单位,部门 from 基础档案表 where 姓名 like '%" & frm1GZSZ.Text1(0).Text & "%'"
rs.Open SQL, cn, 1, 1
Do While Not rs.EOF
    Set addLVW = Me.lvwZG.ListItems.Add(, , rs!姓名, , 1)
        addLVW.SubItems(1) = rs!ZGID
        addLVW.SubItems(2) = rs!职务
        addLVW.SubItems(3) = rs!单位
        addLVW.SubItems(4) = rs!部门
        rs.MoveNext
Loop
Call CloseConn
End Sub



Private Sub lvwZG_DblClick()
If Me.lvwZG.ListItems.Count <= 0 Then Exit Sub
frm1GZSZ.Text1(0).Text = Me.lvwZG.SelectedItem
frm1GZSZ.Tag = Me.lvwZG.SelectedItem.SubItems(1)
frm1GZSZ.Text1(1).Text = Me.lvwZG.SelectedItem.SubItems(2)
frm1GZSZ.Text1(2).Text = Me.lvwZG.SelectedItem.SubItems(3)
frm1GZSZ.Text1(3).Text = Me.lvwZG.SelectedItem.SubItems(4)
Unload Me
End Sub
