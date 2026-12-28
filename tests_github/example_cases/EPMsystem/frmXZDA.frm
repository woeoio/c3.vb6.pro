VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form frmXZDA 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   7560
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11280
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
   ScaleHeight     =   7560
   ScaleWidth      =   11280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '屏幕中心
   Begin MSComctlLib.ImageList ImageList2 
      Left            =   6600
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   20
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":00B3
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":0310
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   6000
      Top             =   480
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":0712
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":0A66
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":0DBA
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":110E
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":1462
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmXZDA.frx":17B6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6855
      Left            =   120
      TabIndex        =   37
      Top             =   600
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   12091
      _Version        =   393216
      Style           =   1
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      TabCaption(0)   =   "基础信息"
      TabPicture(0)   =   "frmXZDA.frx":1B0A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "家庭成员"
      TabPicture(1)   =   "frmXZDA.frx":1B26
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lvwJTCY"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "个人简历"
      TabPicture(2)   =   "frmXZDA.frx":1B42
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "lvwGRJL"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "所获荣誉"
      TabPicture(3)   =   "frmXZDA.frx":1B5E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "lvwSHRY"
      Tab(3).ControlCount=   1
      Begin MSComctlLib.ListView lvwSHRY 
         Height          =   6135
         Left            =   -74880
         TabIndex        =   75
         Top             =   480
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   10821
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         _Version        =   393217
         SmallIcons      =   "ImageList2"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin MSComctlLib.ListView lvwGRJL 
         Height          =   6135
         Left            =   -74880
         TabIndex        =   74
         Top             =   480
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   10821
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         _Version        =   393217
         SmallIcons      =   "ImageList2"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin MSComctlLib.ListView lvwJTCY 
         Height          =   6135
         Left            =   -74880
         TabIndex        =   73
         Top             =   480
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   10821
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         _Version        =   393217
         SmallIcons      =   "ImageList2"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin VB.Frame Frame1 
         Enabled         =   0   'False
         Height          =   6375
         Left            =   120
         TabIndex        =   38
         Top             =   360
         Width           =   10815
         Begin VB.PictureBox Picture1 
            BorderStyle     =   0  'None
            Height          =   6015
            Left            =   120
            ScaleHeight     =   6015
            ScaleWidth      =   10605
            TabIndex        =   39
            Top             =   240
            Width           =   10600
            Begin VB.CommandButton cmdDELPHO 
               Caption         =   "清除照片(&D)"
               Height          =   375
               Left            =   8760
               TabIndex        =   36
               Top             =   3120
               Width           =   1815
            End
            Begin VB.CommandButton cmdADDPHO 
               Caption         =   "添加照片(&N)"
               Height          =   375
               Left            =   8760
               TabIndex        =   35
               Top             =   2640
               Width           =   1815
            End
            Begin VB.ComboBox Combo1 
               Height          =   345
               Left            =   6720
               Style           =   2  'Dropdown List
               TabIndex        =   1
               Top             =   3120
               Visible         =   0   'False
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   14
               Left            =   6720
               Locked          =   -1  'True
               TabIndex        =   16
               Top             =   2160
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   13
               Left            =   3840
               Locked          =   -1  'True
               TabIndex        =   15
               Top             =   2160
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   6
               Left            =   3000
               Locked          =   -1  'True
               TabIndex        =   8
               Top             =   960
               Width           =   855
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   5
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   7
               Top             =   960
               Width           =   1095
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   28
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   30
               Top             =   5040
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   27
               Left            =   6720
               Locked          =   -1  'True
               TabIndex        =   29
               Top             =   4560
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   26
               Left            =   3840
               Locked          =   -1  'True
               TabIndex        =   28
               Top             =   4560
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   25
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   27
               Top             =   4560
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   24
               Left            =   6720
               Locked          =   -1  'True
               TabIndex        =   26
               Top             =   4080
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   23
               Left            =   3840
               Locked          =   -1  'True
               TabIndex        =   25
               Top             =   4080
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   22
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   24
               Top             =   4080
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   20
               Left            =   3840
               Locked          =   -1  'True
               TabIndex        =   22
               Top             =   3600
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   19
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   21
               Top             =   3600
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   12
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   14
               Top             =   2160
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   9
               Left            =   960
               Locked          =   -1  'True
               TabIndex        =   11
               Top             =   1380
               Width           =   1095
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   8
               Left            =   6720
               Locked          =   -1  'True
               TabIndex        =   10
               Top             =   960
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   31
               Left            =   3840
               TabIndex        =   34
               Top             =   5520
               Width           =   4695
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   30
               Left            =   6720
               MaxLength       =   10
               TabIndex        =   32
               ToolTipText     =   "合同终止日期"
               Top             =   5040
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Enabled         =   0   'False
               Height          =   345
               Index           =   32
               Left            =   960
               TabIndex        =   33
               Top             =   5520
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   29
               Left            =   3840
               MaxLength       =   10
               TabIndex        =   31
               ToolTipText     =   "合同开始日期"
               Top             =   5040
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   21
               Left            =   6720
               MaxLength       =   50
               TabIndex        =   23
               Top             =   3600
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   18
               Left            =   3840
               MaxLength       =   10
               TabIndex        =   20
               ToolTipText     =   "进入本单位时间"
               Top             =   3120
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   17
               Left            =   960
               MaxLength       =   10
               TabIndex        =   19
               ToolTipText     =   "参加工作时间"
               Top             =   3120
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   16
               Left            =   3840
               MaxLength       =   20
               TabIndex        =   18
               Top             =   2640
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   15
               Left            =   960
               MaxLength       =   20
               TabIndex        =   17
               Top             =   2640
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   11
               Left            =   6720
               MaxLength       =   10
               TabIndex        =   13
               Top             =   1380
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   10
               Left            =   3000
               MaxLength       =   18
               TabIndex        =   12
               Top             =   1380
               Width           =   2655
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   7
               Left            =   4800
               MaxLength       =   10
               TabIndex        =   9
               Top             =   960
               Width           =   855
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   4
               Left            =   6720
               MaxLength       =   6
               TabIndex        =   6
               Top             =   540
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   3
               Left            =   960
               MaxLength       =   50
               TabIndex        =   5
               Top             =   540
               Width           =   4695
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   2
               Left            =   6720
               MaxLength       =   50
               TabIndex        =   4
               Top             =   120
               Width           =   1815
            End
            Begin VB.TextBox text1 
               Height          =   345
               Index           =   1
               Left            =   3840
               MaxLength       =   10
               TabIndex        =   3
               Top             =   120
               Width           =   1815
            End
            Begin VB.TextBox text1 
               BackColor       =   &H00FFFFFF&
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C000C0&
               Height          =   345
               Index           =   0
               Left            =   960
               MaxLength       =   10
               TabIndex        =   2
               Top             =   120
               Width           =   1815
            End
            Begin VB.Image Image1 
               Appearance      =   0  'Flat
               Height          =   2400
               Left            =   8760
               Picture         =   "frmXZDA.frx":1B7A
               Stretch         =   -1  'True
               ToolTipText     =   "照片比例：120*160"
               Top             =   120
               Width           =   1800
            End
            Begin VB.Line Line2 
               BorderColor     =   &H00E0E0E0&
               X1              =   8640
               X2              =   8640
               Y1              =   0
               Y2              =   6000
            End
            Begin VB.Line Line1 
               BorderColor     =   &H00E0E0E0&
               X1              =   0
               X2              =   8640
               Y1              =   1920
               Y2              =   1920
            End
            Begin VB.Label Label1 
               Caption         =   "备注"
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
               Index           =   32
               Left            =   3360
               TabIndex        =   72
               Top             =   5595
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "建档人"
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
               Index           =   31
               Left            =   240
               TabIndex        =   71
               Top             =   5595
               Width           =   615
            End
            Begin VB.Label Label1 
               Caption         =   "合同终止日"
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
               Index           =   30
               Left            =   5760
               TabIndex        =   70
               Top             =   5115
               Width           =   975
            End
            Begin VB.Label Label1 
               Caption         =   "合同开始日"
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
               Index           =   29
               Left            =   2880
               TabIndex        =   69
               Top             =   5115
               Width           =   975
            End
            Begin VB.Label Label1 
               Caption         =   "用工形式"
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
               Index           =   28
               Left            =   120
               TabIndex        =   68
               Top             =   5115
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "来源"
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
               Index           =   27
               Left            =   6240
               TabIndex        =   67
               Top             =   4635
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "职称"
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
               Index           =   26
               Left            =   3360
               TabIndex        =   66
               Top             =   4635
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "职务"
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
               Index           =   25
               Left            =   480
               TabIndex        =   65
               Top             =   4635
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "档次"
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
               Index           =   24
               Left            =   6240
               TabIndex        =   64
               Top             =   4155
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "岗别"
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
               Index           =   23
               Left            =   3360
               TabIndex        =   63
               Top             =   4155
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "岗位"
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
               Index           =   22
               Left            =   480
               TabIndex        =   62
               Top             =   4155
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "毕业院校"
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
               Index           =   21
               Left            =   5880
               TabIndex        =   61
               Top             =   3675
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "最高学历"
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
               Index           =   20
               Left            =   3000
               TabIndex        =   60
               Top             =   3675
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "曾经学历"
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
               Index           =   19
               Left            =   120
               TabIndex        =   59
               Top             =   3675
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "入本单位"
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
               Index           =   18
               Left            =   3000
               TabIndex        =   58
               Top             =   3195
               Width           =   855
            End
            Begin VB.Label Label1 
               Caption         =   "参加工作"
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
               Index           =   17
               Left            =   120
               TabIndex        =   57
               Top             =   3195
               Width           =   735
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
               Index           =   16
               Left            =   3000
               TabIndex        =   56
               Top             =   2715
               Width           =   735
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
               Index           =   15
               Left            =   120
               TabIndex        =   55
               Top             =   2715
               Width           =   975
            End
            Begin VB.Label Label1 
               Caption         =   "部门"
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
               Index           =   14
               Left            =   6240
               TabIndex        =   54
               Top             =   2235
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "单位"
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
               Index           =   13
               Left            =   3240
               TabIndex        =   53
               Top             =   2235
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "职工类型"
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
               Index           =   12
               Left            =   120
               TabIndex        =   52
               Top             =   2235
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "出生日期"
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
               Index           =   11
               Left            =   5880
               TabIndex        =   51
               Top             =   1440
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "身份证号"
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
               Index           =   10
               Left            =   2160
               TabIndex        =   50
               Top             =   1440
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "政治面貌"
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
               Index           =   9
               Left            =   120
               TabIndex        =   49
               Top             =   1440
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "民族"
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
               Index           =   8
               Left            =   6240
               TabIndex        =   48
               Top             =   1035
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "健康状况"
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
               Index           =   7
               Left            =   3960
               TabIndex        =   47
               Top             =   1035
               Width           =   735
            End
            Begin VB.Label Label1 
               Caption         =   "婚否"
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
               Index           =   6
               Left            =   2520
               TabIndex        =   46
               Top             =   1035
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "性别"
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
               Left            =   480
               TabIndex        =   45
               Top             =   1035
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "邮编"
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
               Left            =   6240
               TabIndex        =   44
               Top             =   600
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "住址"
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
               Left            =   480
               TabIndex        =   43
               Top             =   600
               Width           =   375
            End
            Begin VB.Label Label1 
               Caption         =   "籍贯"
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
               Left            =   6240
               TabIndex        =   42
               Top             =   195
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "姓名"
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
               Left            =   3360
               TabIndex        =   41
               Top             =   195
               Width           =   495
            End
            Begin VB.Label Label1 
               Caption         =   "编号"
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
               Left            =   480
               TabIndex        =   40
               Top             =   195
               Width           =   375
            End
         End
      End
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   8760
         Top             =   -120
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         DialogTitle     =   "选择照片"
         Filter          =   "图片文件(*.BMP;*.JPG;*.GIF)|*.BMP;*.JPG;*.GIF"
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   555
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11280
      _ExtentX        =   19897
      _ExtentY        =   979
      ButtonWidth     =   1455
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
            Caption         =   "参数设置"
            Key             =   "tolCSSZ"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "退出"
            Key             =   "tolTC"
            ImageIndex      =   6
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
End
Attribute VB_Name = "frmXZDA"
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

Dim phoPath As String '照片路径
Dim tFlag As Integer 'text1索引标记
Dim SQL As String
Dim addlvwJTCY As ListItem '家庭成员
Dim addlvwGRJL As ListItem '个人简历
Dim addlvwSHRY As ListItem '所荣荣誉
Dim sx As Boolean '判断是否刷新


Private Sub cmdADDPHO_Click() '选择照片过程
Dim yPath As String '文件源路径
Dim newPath As String '新文件路径

If Me.Text1(0).Text = "" Or Me.Text1(1).Text = "" Then
   MsgBox "请先录入编号、姓名然后再选择照片！", 64, "提示"
   Exit Sub
End If

On erron GoTo Errline
    Me.CommonDialog1.ShowOpen
    yPath = Me.CommonDialog1.FileName
        If yPath <> "" Then
           newPath = App.Path & "\photos\" & Me.Text1(0).Text & Me.Text1(1).Text & ".jpg"
           FileCopy yPath, newPath
           Me.Image1.Picture = LoadPicture(newPath)
           phoPath = "\photos\" & Me.Text1(0).Text & Me.Text1(1).Text & ".jpg"
        End If
    Exit Sub
Errline:
    MsgBox "操作失败！", 48, "错误"
End Sub



Private Sub cmdDELPHO_Click()
Me.Image1.Picture = LoadPicture(App.Path & "\bg\000.jpg")
phoPath = ""
End Sub

Private Sub Combo1_Click() 'text1赋值
Me.Text1(tFlag).Text = Me.Combo1.Text
Me.Combo1.Visible = False
Me.Text1(tFlag + 1).SetFocus
End Sub

Private Sub Form_Initialize()
Call InitCommonControls 'XP效果
End Sub



Private Sub Form_Load()

Me.Caption = gXtmc
Me.Icon = MDIfrm.Icon '图标

If newFlag <> 0 Then '如果为修改
    Call OpenConn
    SQL = "select * from 基础档案表 where zgid=" & gXhcd
    rs.Open SQL, cn, 1, 1
    For i = 0 To 31
        Me.Text1(i).Text = rs.Fields(i + 1)
    Next
    Me.Text1(32).Text = rs!建档人

    '像片路径---------------
    If rs!像片 <> "" Then
        If Dir(App.Path & rs!像片) <> "" Then '判断像片是否存在
            Me.Image1.Picture = LoadPicture(App.Path & rs!像片)
            phoPath = rs!像片
        End If
    Else
        Me.Image1.Picture = LoadPicture(App.Path & "\bg\000.jpg")
        phoPath = ""
    End If
    '------------------------
    Call CloseConn
    Me.Toolbar1.Buttons(1).Visible = False '新增按钮不可用
    Me.Toolbar1.Buttons(3).Enabled = False
    Me.Toolbar1.Buttons(4).Enabled = False
    

    
Else '如果为新增
    Me.Text1(32).Text = gCzy
    Me.Toolbar1.Buttons(2).Visible = False '新增按钮不可用
    Me.Toolbar1.Buttons(3).Enabled = False
    Me.Toolbar1.Buttons(4).Visible = False
End If
      
'初始化家庭成员列表--------------------------------------------
With Me.lvwJTCY
.ColumnHeaders.Add = "职工姓名"
.ColumnHeaders.Add = "成员姓名"
.ColumnHeaders.Add = "关系"
.ColumnHeaders.Add = "所在单位"
.ColumnHeaders(1).Width = 2000
.ColumnHeaders(2).Width = 2000
.ColumnHeaders(3).Width = 2000
.ColumnHeaders(4).Width = 4700
End With

SQL1 = "select * from 家庭成员表 where czgid=" & gXhcd
Call OpenConn
rs.Open SQL1, cn, 1, 1
Do While Not rs.EOF
Set addlvwJTCY = Me.lvwJTCY.ListItems.Add(, , rs!职工姓名, , 1)
    addlvwJTCY.SubItems(1) = rs!成员姓名
    addlvwJTCY.SubItems(2) = rs!关系
    addlvwJTCY.SubItems(3) = rs!所在单位
    rs.MoveNext
Loop
Call CloseConn
'END-----------------------------------------------------------
    
'初始化个人简历列表--------------------------------------------
With Me.lvwGRJL
.ColumnHeaders.Add = "职工姓名"
.ColumnHeaders.Add = "开始时间"
.ColumnHeaders.Add = "结束时间"
.ColumnHeaders.Add = "所在单位"
.ColumnHeaders.Add = "职务"
.ColumnHeaders.Add = "证明人"
.ColumnHeaders(1).Width = 1500
.ColumnHeaders(2).Width = 1500
.ColumnHeaders(3).Width = 1500
.ColumnHeaders(4).Width = 3200
.ColumnHeaders(5).Width = 1500
.ColumnHeaders(6).Width = 1500
End With

SQL1 = "select * from 个人简历表 where jzgid=" & gXhcd
Call OpenConn
rs.Open SQL1, cn, 1, 1
Do While Not rs.EOF
Set addlvwGRJL = Me.lvwGRJL.ListItems.Add(, , rs!职工姓名, , 2)
    addlvwGRJL.SubItems(1) = rs!开始时间
    addlvwGRJL.SubItems(2) = rs!结束时间
    addlvwGRJL.SubItems(3) = rs!所在单位
    addlvwGRJL.SubItems(4) = rs!职务
    addlvwGRJL.SubItems(5) = rs!证明人
    rs.MoveNext
Loop
Call CloseConn
'END-----------------------------------------------------------

'初始所获荣誉列表--------------------------------------------
With Me.lvwSHRY
.ColumnHeaders.Add = "职工姓名"
.ColumnHeaders.Add = "获得时间"
.ColumnHeaders.Add = "所获称号"
.ColumnHeaders.Add = "颁发单位"
.ColumnHeaders(1).Width = 2000
.ColumnHeaders(2).Width = 2000
.ColumnHeaders(3).Width = 2000
.ColumnHeaders(4).Width = 4700
End With

SQL1 = "select * from 个人荣誉表 where rzgid=" & gXhcd
Call OpenConn
rs.Open SQL1, cn, 1, 1
Do While Not rs.EOF
Set addlvwSHRY = Me.lvwSHRY.ListItems.Add(, , rs!职工姓名, , 3)
    addlvwSHRY.SubItems(1) = rs!获得时间
    addlvwSHRY.SubItems(2) = rs!所获称号
    addlvwSHRY.SubItems(3) = rs!颁发单位
    rs.MoveNext
Loop
Call CloseConn
'END-----------------------------------------------------------



End Sub

Private Sub Form_Unload(Cancel As Integer)
If sx = True Then
    frmJCDA.cmdSSSSSSX = True '刷新frmJCDA的listview
    sx = False
End If
gXhcd = 0
End Sub



Private Sub Image1_DblClick()
If phoPath <> "" Then '双击以后用IE打开像片
    Shell "explorer.exe " & App.Path & phoPath & "", vbNormalFocus
End If
End Sub

Private Sub Text1_GotFocus(Index As Integer) 'text1失去焦点过程，combo运行过程
Select Case Index

Case Is = 5 '性别
        tFlag = 5
        Me.Combo1.Width = Me.Text1(5).Width
        Me.Combo1.Top = Me.Text1(5).Top
        Me.Combo1.Left = Me.Text1(5).Left
        Me.Combo1.Clear
        Me.Combo1.AddItem "男"
        Me.Combo1.AddItem "女"
        Me.Combo1.Visible = True
        'Me.Combo1.SetFocus
        
    Case Is = 6 '婚否
        tFlag = 6
        Me.Combo1.Width = Me.Text1(6).Width
        Me.Combo1.Top = Me.Text1(6).Top
        Me.Combo1.Left = Me.Text1(6).Left
        Me.Combo1.Clear
        Me.Combo1.AddItem "未婚"
        Me.Combo1.AddItem "已婚"
        Me.Combo1.Visible = True
        'Me.Combo1.SetFocus
        
    Case Is = 8 '民族
        tFlag = 8
        Call addCOM(tFlag, "民族")
        
    Case Is = 9 '政治面貌
        tFlag = 9
        Call addCOM(tFlag, "政治面貌")
        
    Case Is = 12 '职工类型
        tFlag = 12
        Call addCOM(tFlag, "职工类型")
        
        
    '------------------单位
    Case Is = 13
        tFlag = 13
        Me.Combo1.Width = Me.Text1(13).Width
        Me.Combo1.Top = Me.Text1(13).Top
        Me.Combo1.Left = Me.Text1(13).Left
        Me.Combo1.Clear
        Call OpenConn
        SQL = "select DISTINCT 单位名称 from 单位设置"
        rs.Open SQL, cn, 1, 1
            Do While Not rs.EOF
                Me.Combo1.AddItem rs!单位名称
                rs.MoveNext
            Loop
        Call CloseConn
        Me.Combo1.Visible = True
    
    Case Is = 14 '部门
        tFlag = 14
        Me.Combo1.Width = Me.Text1(14).Width
        Me.Combo1.Top = Me.Text1(14).Top
        Me.Combo1.Left = Me.Text1(14).Left
        Me.Combo1.Clear
        Call OpenConn
        SQL = "select * from 单位设置 where 单位名称='" & Me.Text1(13).Text & "' and root=1"
        rs.Open SQL, cn, 1, 1
            Do While Not rs.EOF
                Me.Combo1.AddItem rs!部门名称
                rs.MoveNext
            Loop
        Call CloseConn
        Me.Combo1.Visible = True
        
    Case Is = 19
        tFlag = 19
        Call addCOM(tFlag, "学历")
    
    Case Is = 20
        tFlag = 20
        Call addCOM(tFlag, "学历")
        
    Case Is = 22
        tFlag = 22
        Call addCOM(tFlag, "岗位")
        
    Case Is = 23
        tFlag = 23
        Call addCOM(tFlag, "岗别")
        
    Case Is = 24
        tFlag = 24
        Call addCOM(tFlag, "档次")
        
    Case Is = 25
        tFlag = 25
        Call addCOM(tFlag, "职务")
        
    Case Is = 26
        tFlag = 26
        Call addCOM(tFlag, "职称")
        
    Case Is = 27
        tFlag = 27
        Call addCOM(tFlag, "来源")
        
    Case Is = 28
        tFlag = 28
        Call addCOM(tFlag, "用工形式")
    
    Case Else
        Me.Combo1.Visible = False
End Select
End Sub

Private Sub Text1_LostFocus(Index As Integer) 'text1失去焦点后检查编号是否重复，格式化日期
Select Case Index

    Case Is = 0 '检查编号是否重复
        Call OpenConn
        SQL = "select 编号 from 基础档案表 where 编号='" & Me.Text1(0).Text & "'"
        rs.Open SQL, cn, 1, 1
            If rs.RecordCount > 0 Then
                
                msg = MsgBox("该编号已经存在，是否继续？", vbYesNo + 64, "提示")
                
                If msg = vbNo Then
                    Me.Text1(0).Text = ""
                    Me.Text1(0).SetFocus
                End If
                
            End If
        Call CloseConn

    Case Is = 11
        '~~~~~~~~~~日期格式~~~~~~~~~~~~~~~~
        If IsDate(Text1(11).Text) Then
           Text1(11).Text = Format(Text1(11).Text, "yyyy-mm-dd")
        Else
           Text1(11) = ""
        End If
        
    Case Is = 17
        If IsDate(Text1(17).Text) Then
           Text1(17).Text = Format(Text1(17).Text, "yyyy-mm-dd")
        Else
           Text1(17) = ""
        End If
           
    Case Is = 18
        If IsDate(Text1(18).Text) Then
           Text1(18).Text = Format(Text1(18).Text, "yyyy-mm-dd")
        Else
           Text1(18) = ""
        End If
        
    Case Is = 29
        If IsDate(Text1(29).Text) Then
           Text1(29).Text = Format(Text1(29).Text, "yyyy-mm-dd")
        Else
           Text1(29) = ""
        End If
        
    Case Is = 30
        If IsDate(Text1(30).Text) Then
           Text1(30).Text = Format(Text1(30).Text, "yyyy-mm-dd")
        Else
           Text1(30) = ""
        End If
End Select
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button) '按钮组
Select Case Button.Key
    Case Is = "tolXZ" '新增按钮
        Me.Frame1.Enabled = True
        For i = 0 To 31
            Me.Text1(i).Text = ""
        Next
        Me.Image1.Picture = LoadPicture(App.Path & "\bg\000.jpg")
        Me.Toolbar1.Buttons(1).Enabled = False '点击新增按钮后
        Me.Toolbar1.Buttons(3).Enabled = True
        
    Case Is = "tolXG" '修改按钮
        Me.Frame1.Enabled = True
        Me.Toolbar1.Buttons(2).Enabled = False
        Me.Toolbar1.Buttons(3).Enabled = True
        Me.Toolbar1.Buttons(4).Enabled = True
    
    Case Is = "tolBC" '保存按钮
        If Me.Text1(0).Text = "" Then
            MsgBox "保存失败,编号不能为空！", 48, "错误"
            Exit Sub
        End If
        If Me.Text1(1).Text = "" Then
            MsgBox "保存失败,姓名不能为空！", 48, "错误"
            Exit Sub
        End If
        If Me.Text1(12).Text = "" Then
            MsgBox "保存失败,职工类型不能为空！", 48, "错误"
            Exit Sub
        End If
        If Me.Text1(13).Text = "" Then
            MsgBox "保存失败,职工所在单位不能为空！", 48, "错误"
            Exit Sub
        End If
        If Me.Text1(14).Text = "" Then
            MsgBox "保存失效,职工所在部门不能为空！", 48, "错误"
            Exit Sub
        End If
        
        sx = True '是新增记录或是已经修改，需要刷新上一级窗体列表。
        
       If newFlag = 0 Then '如果是新记录
            Call OpenConn
            SQL = "select * from 基础档案表"
            rs.Open SQL, cn, 3, 3
            rs.AddNew
                For i = 0 To 31
                    rs.Fields(i + 1) = Me.Text1(i).Text
                Next
                rs!建档人 = Me.Text1(32).Text
                rs!像片 = phoPath
            rs.Update
            Call CloseConn
            phoPath = "" '清空像片路径
            Me.Frame1.Enabled = False
            MsgBox "记录添加成功！", 64, "提示"
            Me.Toolbar1.Buttons(1).Enabled = True
            Me.Toolbar1.Buttons(3).Enabled = False
        Else '如果是修改记录
             Call OpenConn
            SQL = "select * from 基础档案表 where zgid=" & gXhcd
            rs.Open SQL, cn, 3, 3
                For i = 0 To 31
                    rs.Fields(i + 1) = Me.Text1(i).Text
                Next
                rs!建档人 = gCzy
                rs!像片 = phoPath
            rs.Update
            Call CloseConn
            Me.Frame1.Enabled = False
            MsgBox "记录更新成功！", 64, "提示"
            Me.Toolbar1.Buttons(2).Enabled = True
            Me.Toolbar1.Buttons(3).Enabled = False
            Me.Toolbar1.Buttons(4).Enabled = False
        End If

        
    Case Is = "tolSC" '删除按钮
        msg = MsgBox("是否要删除该记录？", vbYesNo + 64, "提示")
        If msg = vbYes Then
            Call OpenConn
            cn.Execute ("delete * from 基础档案表 where zgid=" & gXhcd)
            Call CloseConn
            MsgBox "记录删除成功！", 64, "提示"
            Unload Me
        End If
    Case Is = "tolCSSZ" '参数设置按钮
        frmXTSZ.Show 1
        
    Case Is = "tolTC" '退出按钮
        Unload Me
End Select
End Sub


Private Sub addCOM(indexFlag As Integer, SQLxm As String) 'combo位置、项目设置过程
        Me.Combo1.Width = Me.Text1(indexFlag).Width
        Me.Combo1.Top = Me.Text1(indexFlag).Top
        Me.Combo1.Left = Me.Text1(indexFlag).Left
        Me.Combo1.Clear
        Call OpenConn
        SQL = "select * from 参数设置表 where 项目='" & SQLxm & "'"
        rs.Open SQL, cn, 1, 1
            Do While Not rs.EOF
                Me.Combo1.AddItem rs!值
                rs.MoveNext
            Loop
        Call CloseConn
        Me.Combo1.Visible = True
End Sub
