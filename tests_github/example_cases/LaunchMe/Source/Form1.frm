VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "*\AOCX\vkUserControlsXP.vbp"
Begin VB.Form Form1 
   Caption         =   "包含17个源码的图形界面控件包  http://www.mndsoft.com"
   ClientHeight    =   7905
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12735
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7905
   ScaleWidth      =   12735
   StartUpPosition =   2  '屏幕中心
   Begin vkUserContolsXP.vkBar vkBar2 
      Height          =   255
      Left            =   3150
      TabIndex        =   48
      Top             =   4200
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   450
      Decimals        =   0
      Max             =   250
      Value           =   1
      BackPicture     =   "Form1.frx":058A
      FrontPicture    =   "Form1.frx":05A6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkLabel vkLabel2 
      Height          =   1095
      Left            =   3165
      TabIndex        =   47
      Top             =   3420
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   1931
      BorderStyle     =   1
      BackColor       =   16777215
      Caption         =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2
   End
   Begin vkUserContolsXP.vkTimer vkTimer1 
      Left            =   3765
      Top             =   5505
      _ExtentX        =   926
      _ExtentY        =   926
      Interval        =   20
      Enabled         =   -1  'True
   End
   Begin vkUserContolsXP.vkSysTray vkSysTray1 
      Left            =   7200
      Top             =   3720
      _ExtentX        =   794
      _ExtentY        =   794
   End
   Begin vkUserContolsXP.vkCommand vkCommand18 
      Height          =   375
      Left            =   120
      TabIndex        =   46
      Top             =   5520
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   661
      BackColorPushed1=   16514043
      BackColorPushed2=   14474460
      Caption         =   "改变 vkTextBox' 滚动条界面"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkTextBox vkTextBox2 
      Height          =   2295
      Left            =   120
      TabIndex        =   45
      Top             =   3120
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   4048
      BeginProperty LegendFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MultiLine       =   -1  'True
      ScrollBars      =   2
      LegendAutosize  =   -1  'True
      LegendForeColor =   12937777
      LegendType      =   2
   End
   Begin vkUserContolsXP.vkTextBox vkTextBox1 
      Height          =   2895
      Left            =   120
      TabIndex        =   44
      Top             =   120
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   5106
      BeginProperty LegendFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MultiLine       =   -1  'True
      ScrollBars      =   2
      LegendText      =   "http://www.mndsoft.com"
      LegendAlignmentY=   2
      LegendBackColor1=   16761024
      LegendBackColor2=   16711680
      LegendGradient  =   2
      LegendForeColor =   16777215
      LegendType      =   1
   End
   Begin vkUserContolsXP.vkListBox lstFile 
      Height          =   1815
      Left            =   4560
      TabIndex        =   35
      Top             =   6000
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   3201
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Sorted          =   0
      StyleCheckBox   =   -1  'True
      ListType        =   1
      Path            =   "C:\"
   End
   Begin vkUserContolsXP.vkListBox vkListBox1 
      Height          =   1335
      Left            =   120
      TabIndex        =   37
      Top             =   6480
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   2355
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Sorted          =   0
      ListType        =   3
      IconSize        =   32
      ShowReadOnlyFiles=   0   'False
   End
   Begin vkUserContolsXP.vkCommand vkCommand12 
      Height          =   375
      Left            =   120
      TabIndex        =   36
      Top             =   6000
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   661
      BackColorPushed1=   16514043
      BackColorPushed2=   14474460
      Caption         =   "改变路径"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkListBox List2 
      Height          =   1815
      Left            =   1920
      TabIndex        =   31
      Top             =   6000
      Width           =   2535
      _ExtentX        =   4471
      _ExtentY        =   3201
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Sorted          =   1
      ListType        =   2
      Path            =   "C:\"
      ShowReadOnlyFiles=   0   'False
   End
   Begin vkUserContolsXP.vkFrame vkFrame4 
      Height          =   2655
      Left            =   7800
      TabIndex        =   21
      Top             =   5160
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   4683
      Caption         =   "vkListBox 控件方法"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin vkUserContolsXP.vkCommand vkCommand11 
         Height          =   375
         Left            =   1440
         TabIndex        =   34
         Top             =   2160
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   661
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "排序"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand10 
         Height          =   375
         Left            =   2640
         TabIndex        =   33
         Top             =   2160
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "反选检查框"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand8 
         Height          =   495
         Left            =   2400
         TabIndex        =   32
         Top             =   1560
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "改变滚动条界面"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand7 
         Height          =   495
         Left            =   2640
         TabIndex        =   30
         Top             =   960
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "反选"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand4 
         Height          =   495
         Left            =   3600
         TabIndex        =   29
         Top             =   360
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "清除"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand6 
         Height          =   495
         Left            =   2040
         TabIndex        =   28
         Top             =   360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "随机记录"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCheck vkCheck4 
         Height          =   255
         Left            =   240
         TabIndex        =   27
         Top             =   2280
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   450
         BackColor       =   16777215
         BackStyle       =   0
         Caption         =   "滚动"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Value           =   1
      End
      Begin vkUserContolsXP.vkCheck vkCheck3 
         Height          =   255
         Left            =   240
         TabIndex        =   26
         Top             =   2040
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   450
         BackColor       =   16777215
         BackStyle       =   0
         Caption         =   "边框"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Value           =   1
      End
      Begin vkUserContolsXP.vkCheck vkCheck2 
         Height          =   255
         Left            =   240
         TabIndex        =   25
         Top             =   1800
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   450
         BackColor       =   16777215
         BackStyle       =   0
         Caption         =   "整行选择"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Value           =   1
      End
      Begin vkUserContolsXP.vkCheck vkCheck1 
         Height          =   255
         Left            =   240
         TabIndex        =   24
         Top             =   1560
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   450
         BackColor       =   16777215
         BackStyle       =   0
         Caption         =   "多选检查框"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand9 
         Height          =   495
         Left            =   240
         TabIndex        =   23
         Top             =   960
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "添加 100 条图标记录"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin vkUserContolsXP.vkCommand vkCommand5 
         Height          =   495
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   873
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "添加 1000 条记录"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
   Begin vkUserContolsXP.vkListBox List 
      Height          =   4875
      Left            =   8040
      TabIndex        =   20
      Top             =   120
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   8599
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Sorted          =   0
      ShowReadOnlyFiles=   0   'False
   End
   Begin vkUserContolsXP.vkLabel vkLabel1 
      Height          =   615
      Left            =   4200
      TabIndex        =   0
      Top             =   120
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   1085
      BorderStyle     =   1
      BackColor       =   16777215
      Caption         =   "欢迎光！"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkOptionButton vkOption1 
      Height          =   255
      Left            =   4200
      TabIndex        =   1
      Top             =   5640
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   450
      BackColor       =   16777215
      BackStyle       =   0
      Caption         =   "单选按钮"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Group           =   1
   End
   Begin vkUserContolsXP.vkCheck vkCheckBox1 
      Height          =   255
      Left            =   5880
      TabIndex        =   2
      Top             =   5640
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   450
      BackColor       =   16777215
      BackStyle       =   0
      Caption         =   "复选按钮"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkBar vkBar1 
      Height          =   375
      Left            =   4200
      TabIndex        =   3
      Top             =   5160
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   661
      DisplayLabel    =   3
      BackPicture     =   "Form1.frx":05C2
      FrontPicture    =   "Form1.frx":05DE
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin vkUserContolsXP.vkCommand vkCommand2 
      Height          =   495
      Left            =   6000
      TabIndex        =   4
      Top             =   4560
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   873
      BackColorPushed1=   16514043
      BackColorPushed2=   14474460
      Caption         =   "灰度图片"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Enabled         =   0   'False
      Picture         =   "Form1.frx":05FA
   End
   Begin vkUserContolsXP.vkCommand vkCommand1 
      Height          =   495
      Left            =   4200
      TabIndex        =   5
      Top             =   4560
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   873
      BackColorPushed1=   16514043
      BackColorPushed2=   14474460
      Caption         =   "按钮标题"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Picture         =   "Form1.frx":0B94
   End
   Begin vkUserContolsXP.vkVScroll vkVScroll1 
      Height          =   3255
      Left            =   7680
      TabIndex        =   6
      Top             =   840
      Width           =   255
      _ExtentX        =   450
      _ExtentY        =   5741
   End
   Begin vkUserContolsXP.vkHScroll vkHScroll1 
      Height          =   255
      Left            =   4200
      TabIndex        =   7
      Top             =   4200
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   450
   End
   Begin vkUserContolsXP.vkFrame vkFrame1 
      Height          =   3255
      Left            =   4080
      TabIndex        =   8
      Top             =   840
      Width           =   3495
      _ExtentX        =   6165
      _ExtentY        =   5741
      Caption         =   "图标和圆角示例"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TitleHeight     =   300
      Picture         =   "Form1.frx":112E
      RoundAngle      =   9
      Begin vkUserContolsXP.vkFrame vkFrame5 
         Height          =   1725
         Left            =   1800
         TabIndex        =   38
         Top             =   1395
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   3043
         Caption         =   "托盘示例"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin vkUserContolsXP.vkCommand vkCommand17 
            Height          =   375
            Left            =   60
            TabIndex        =   43
            Top             =   1200
            Width           =   1395
            _ExtentX        =   2461
            _ExtentY        =   661
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "重启资源管理器"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "宋体"
               Size            =   9
               Charset         =   134
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin vkUserContolsXP.vkCommand vkCommand16 
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   885
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   450
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "移除托盘 2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "宋体"
               Size            =   9
               Charset         =   134
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin vkUserContolsXP.vkCommand vkCommand15 
            Height          =   255
            Left            =   840
            TabIndex        =   41
            Top             =   300
            Width           =   680
            _ExtentX        =   1191
            _ExtentY        =   450
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "托盘 2"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "宋体"
               Size            =   9
               Charset         =   134
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin vkUserContolsXP.vkCommand vkCommand14 
            Height          =   255
            Left            =   120
            TabIndex        =   40
            Top             =   600
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   450
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "移除托盘 1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "宋体"
               Size            =   9
               Charset         =   134
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin vkUserContolsXP.vkCommand vkCommand13 
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   300
            Width           =   680
            _ExtentX        =   1191
            _ExtentY        =   450
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "托盘 1"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "宋体"
               Size            =   9
               Charset         =   134
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin vkUserContolsXP.vkFrame vkFrame3 
         Height          =   975
         Left            =   1800
         TabIndex        =   15
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   1720
         Caption         =   "UpDown控件"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin vkUserContolsXP.vkUpDown vkUpDown4 
            Height          =   255
            Left            =   960
            TabIndex        =   19
            Top             =   600
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
            Direction       =   0
         End
         Begin vkUserContolsXP.vkUpDown vkUpDown3 
            Height          =   255
            Left            =   960
            TabIndex        =   18
            Top             =   320
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   450
         End
         Begin vkUserContolsXP.vkUpDown vkUpDown2 
            Height          =   375
            Left            =   480
            TabIndex        =   17
            Top             =   360
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   661
            Direction       =   0
         End
         Begin vkUserContolsXP.vkUpDown vkUpDown1 
            Height          =   375
            Left            =   120
            TabIndex        =   16
            Top             =   360
            Width           =   255
            _ExtentX        =   450
            _ExtentY        =   661
         End
      End
      Begin vkUserContolsXP.vkToggleButton vkToggleButton1 
         Height          =   375
         Left            =   120
         TabIndex        =   14
         Top             =   480
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   661
         BackColorPushed1=   16514043
         BackColorPushed2=   14474460
         Caption         =   "开关按钮"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Value           =   -1  'True
      End
      Begin vkUserContolsXP.vkFrame vkFrame2 
         Height          =   2055
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   3625
         Caption         =   "Enabled=False"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Begin vkUserContolsXP.vkVScroll vkVScroll2 
            Height          =   1575
            Left            =   120
            TabIndex        =   13
            Top             =   360
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   2778
            Enabled         =   0   'False
         End
         Begin vkUserContolsXP.vkCommand vkCommand3 
            Height          =   495
            Left            =   600
            TabIndex        =   12
            Top             =   360
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   873
            BackColorPushed1=   16514043
            BackColorPushed2=   14474460
            Caption         =   "标题"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
         End
         Begin vkUserContolsXP.vkOptionButton vkOption2 
            Height          =   255
            Left            =   600
            TabIndex        =   11
            Top             =   1080
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   450
            BackColor       =   16777215
            BackStyle       =   0
            Caption         =   "标题"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
            Group           =   2
         End
         Begin vkUserContolsXP.vkOptionButton vkOption3 
            Height          =   255
            Left            =   600
            TabIndex        =   10
            Top             =   1440
            Width           =   975
            _ExtentX        =   1720
            _ExtentY        =   450
            BackColor       =   16777215
            BackStyle       =   0
            Caption         =   "标题"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Enabled         =   0   'False
            Value           =   1
            Group           =   2
         End
      End
   End
   Begin ComctlLib.ImageList IMG 
      Left            =   7080
      Top             =   5400
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   31
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":16C8
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":1A1A
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":1D6C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":20BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":2410
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":2762
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":2AB4
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":2E06
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":3158
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":34AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":37FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":3B4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":3EA0
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":41F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":4544
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":4896
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":4BE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":4F3A
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":528C
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":55DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":5930
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":5C82
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":5FD4
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":6326
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":6678
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":69CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":6D1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":706E
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":73C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":7712
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Form1.frx":7A64
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuPopUp1 
      Caption         =   "menu"
      Visible         =   0   'False
      Begin VB.Menu mnu1 
         Caption         =   "欢迎光临枕善居(&W)"
      End
      Begin VB.Menu tiret 
         Caption         =   "-"
      End
      Begin VB.Menu mnu11 
         Caption         =   "http://mndsoft.com(&M)"
      End
   End
   Begin VB.Menu mnuPopUp2 
      Caption         =   "menu"
      Visible         =   0   'False
      Begin VB.Menu mnu2 
         Caption         =   "欢迎光临枕善居(&W)"
      End
      Begin VB.Menu tiret23 
         Caption         =   "-"
      End
      Begin VB.Menu mnu22 
         Caption         =   "http://mndsoft.com(&M)"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'****************************************************************************
Option Explicit

Private Declare Function GetTickCount Lib "kernel32.dll" () As Long

Private Sub Form_Load()
        
    vkLabel2.Caption = vbNewLine & vbNewLine & "请尝试编译 vkUserControlsXP 后会有更好的性能 ;)" & vbNewLine & "有问题可以联系http://mndsoft.com或者作者! 谢谢 ^^    "
                    
    Randomize

    List.DisplayVScroll = True
    
    List2.Path = App.Path
    'List2.ListType = FolderListBox

    vkListBox1.Path = App.Path
    lstFile.Path = App.Path
    'vkListBox1.ListType = DriveListBox
    'lstFile.ListType = FileListBox
    
    vkTextBox2.Text = "这个是演示 vkTextBox 文本框控件中进行行号标识的例子" & vbNewLine & "这个可以在源代码显示行数." & vbNewLine & "文字示例 : '欢迎光临枕善居VB.NET源码博客，谢谢 ;) 当然你还开始使用 'LineNumberLegend'风格自定义 VerticalScrollbar滚动条和多行模式.'"
    vkTextBox2.Text = vkTextBox2.Text & vbNewLine & "Usercontrol self-sublcassing to update line numbers when you scroll, enter new texte, add a new line ...etc."
    
    vkTextBox1.Text = "这个示例演示多行vkTextBox文本框. 单击可以在窗口标题中显示当前行 !" & vbNewLine & "这个是另外的一行." & vbNewLine & "你还可以尝试 vkTextBox 文本的新方法和属性!" & vbNewLine & "提示 : vkTextBox的水平滚动条暂时关掉: 因为这个还有点小问题... 但是并不影响你的使用 ;)"
    
    Dim x As Long
    vkTextBox2.UnRefreshControl = True
    For x = 1 To 100
        Call vkTextBox2.AppendLine("新建行 ! " & CStr(x))
    Next x
    vkTextBox2.UnRefreshControl = False
    Call vkTextBox2.Refreshnum(True)
        
End Sub

Private Sub List_ItemChek(Item As vkUserContolsXP.vkListItem)
    Me.Caption = "Checked " & Item.Text
End Sub

Private Sub List_ItemClick(Item As vkUserContolsXP.vkListItem)
    'Me.Caption = "Selected " & Item.Text
End Sub

Private Sub List_MouseDown(Button As MouseButtonConstants, Shift As Integer, Control As Integer, x As Long, y As Long)
    If Button = vbMiddleButton Then Me.Caption = List.ListCount
    If Button = vbRightButton Then
        List.Item(List.ListIndex).BackColor = vbRed
    End If
End Sub

Private Sub List2_ItemDblClick(Item As vkUserContolsXP.vkListItem)
    lstFile.Path = Item.tagString1
End Sub

Private Sub vkBar2_ValueIsMax(Value As Double)
    vkTimer1.Enabled = False
    vkLabel2.Visible = False
    Me.vkBar2.Visible = False
End Sub

Private Sub vkCheck1_Change(Value As CheckBoxConstants)
    List.StyleCheckBox = CBool(Value)
End Sub

Private Sub vkCheck2_Change(Value As CheckBoxConstants)
    List.FullRowSelect = CBool(Value)
End Sub

Private Sub vkCheck3_Change(Value As CheckBoxConstants)
    List.DisplayBorder = CBool(Value)
End Sub

Private Sub vkCheck4_Change(Value As CheckBoxConstants)
    List.DisplayVScroll = CBool(Value)
End Sub

Private Sub vkCommand1_Click()
Dim cFil As New clsFile
Dim s() As String

    Call cFil.EnumFolders("k:\", s(), False)
    
    MsgBox UBound(s())
    
    Set cFil = Nothing
End Sub

Private Sub vkCommand10_Click()
    Call List.InvertChecks
End Sub

Private Sub vkCommand11_Click()
Dim l As Long
    Call List.SortItems(Alphabetical)
End Sub

Private Sub vkCommand12_Click()
    List2.Path = BrowseForFolder("Choose a folder", Me.hwnd)
    lstFile.Path = List2.Path
End Sub

Private Sub vkCommand13_Click()
    With vkSysTray1
        .BalloonTipString = "欢迎光临枕善居，托盘示例一!"
        Set .Icon = vkCommand1.Picture
        Call .AddToTray(1)
    End With
    'vkFrame5_MouseDown
End Sub

Private Sub vkCommand14_Click()
    Call vkSysTray1.RemoveFromTray(1)
    'vkFrame5_MouseDown
End Sub

Private Sub vkCommand15_Click()
    With vkSysTray1
        .BalloonTipString = "欢迎光临枕善居，托盘示例一!"
        Set .Icon = vkFrame1.Picture
        Call .AddToTray(2)
    End With
    'vkFrame5_MouseDown
End Sub

Private Sub vkCommand16_Click()
    Call vkSysTray1.RemoveFromTray(2)
    'vkFrame5_MouseDown
End Sub

Private Sub vkCommand17_Click()
    Call KickProcess("explorer.exe")
    Call Shell("explorer.exe")
End Sub

Private Sub vkCommand18_Click()
Dim tVS As New vkPrivateScroll
    
    With tVS
        .ArrowColor = vbYellow
        .DownColor = vbRed
        .Width = 255
        .Enabled = vkTextBox2.VScroll.Enabled
        .FrontColor = .FrontColor - 100
        .MouseInterval = 1
    End With
    
    vkTextBox2.VScroll = tVS
    Call vkTextBox2.Refreshnum(True)
    Set tVS = Nothing
End Sub

Private Sub vkCommand18_MouseDown(Button As MouseButtonConstants, Shift As Integer, Control As Integer, x As Long, y As Long)
    If Button = vbMiddleButton Then Me.vkTextBox2.Refreshnum (True)
End Sub

Private Sub vkCommand2_Click()
    Beep
End Sub

Private Sub vkCommand4_Click()
    Call List.Clear
End Sub

Private Sub vkCommand5_Click()
Dim x As Long
Dim l As Long
Dim l1 As Long
Dim b As Boolean
    
    b = List.AcceptAutoSort
    
    l1 = GetTickCount
    List.UnRefreshControl = True
    List.AcceptAutoSort = False
    For x = 1 To 1000
        List.AddItem Rnd
    Next x
    List.UnRefreshControl = False: List.Refresh
    l1 = GetTickCount - l1
    List.AcceptAutoSort = b
    Me.Caption = l & "    " & l1
End Sub

Private Sub vkCommand6_Click()
Dim it As New vkListItem
Dim tFont As New StdFont

    With tFont
        .Bold = Int(Rnd * 2) - 1
        .Italic = Int(Rnd * 2) - 1
        .Name = IIf(Rnd > 0.66, "宋体", IIf(Rnd < 0.33, "黑体", "Times New Roman"))
        .Size = 9 + Int(Rnd * 6)
        .Underline = Int(Rnd * 2) - 1
    End With
    
    With it
        .Alignment = Int(Rnd * 3)
        .Checked = Int(Rnd * 2) - 1
        .Selected = Int(Rnd * 2) - 1
        .Font = tFont
        .ForeColor = IIf(Rnd > 0.4, IIf(Rnd > 0.8, vbRed, vbBlack), vbBlue)
        .Text = "Random Item !"
        .Height = 290 + Int(Rnd * 200)
        .Key = "key1"
        .Icon = IMG.ListImages.Item(Int(Rnd * 30) + 1).Picture
        .pxlIconHeight = 16
        .pxlIconWidth = 16
        '.SelColor = RGB(255, 180, 158)
        .BackColor = IIf(Rnd > 0.7, RGB(221, 240, 255), vbWhite)
        .BorderSelColor = IIf(Rnd > 0.7, vbGreen, vbBlue)
    End With
    
    Call List.AddItem(Item:=it)
End Sub

Private Sub vkCommand7_Click()
    List.InvertSelection
End Sub

Private Sub vkCommand8_Click()
Dim tVS As New vkPrivateScroll
    
    With tVS
        .ArrowColor = vbYellow
        .DownColor = vbRed
        .Width = 400
        .Value = Int(List.VScroll.Max / 2)
        .FrontColor = .FrontColor - 100
        .MouseInterval = 1
    End With
    
    List.VScroll = tVS
    Set tVS = Nothing
End Sub

Private Sub vkCommand9_Click()
Dim x As Long
Dim l As Long
Dim l1 As Long
Dim t As vkListItem
Dim b As Boolean
    
    b = List.AcceptAutoSort
    List.AcceptAutoSort = False
    l1 = GetTickCount
    List.UnRefreshControl = True
    List.Visible = False
    For x = 1 To 100
        Set t = New vkListItem
        With t
            .pxlIconHeight = 16
            .pxlIconWidth = 16
            .Icon = IMG.ListImages.Item(Int(Rnd * 30) + 1).Picture
            .Height = 420
            .Font = Me.Font
            .BackColor = vbWhite
            .Text = CStr(Rnd)
        End With
        List.AddItem , t
    Next x
    List.Visible = True
    l1 = GetTickCount - l1
    Set t = Nothing
    Me.Caption = l & "    " & l1
    List.AcceptAutoSort = b
    List.UnRefreshControl = False: List.Refresh
End Sub

Private Sub vkFrame5_MouseDown(Button As MouseButtonConstants, Shift As Integer, Control As Integer, x As Long, y As Long)
    Me.Caption = "Premier " & CStr(vkSysTray1.IsInTray(1)) & " Deuxi鑝e : " & CStr(vkSysTray1.IsInTray(2))
End Sub

Private Sub vkHScroll1_Change(Value As Currency)
    Me.Caption = Rnd
End Sub

Private Sub vkListBox1_ItemDblClick(Item As vkUserContolsXP.vkListItem)
    lstFile.Path = Item.tagString1
    List2.Path = Item.tagString1
End Sub

Private Sub vkMouseKeyEvents1_KeyDown(KeyCode As Integer, Shift As Integer)
    Me.Caption = Shift
End Sub

'Private Sub vkMouseKeyEvents1_MouseWheel(Sens As vkUserContolsXP.Wheel_Sens)
'    If Sens = WHEEL_DOWN Then
'        If VScroll1.Value < VScroll1.Max Then VScroll1.Value = VScroll1.Value + 1
'    Else
'        If VScroll1.Value > VScroll1.Min Then VScroll1.Value = VScroll1.Value - 1
'    End If
'End Sub

Private Sub vkSysTray1_MouseUp(Button As MouseButtonConstants, ID As Long)
    If Button = vbRightButton Then
        If ID = 1 Then
            Me.PopupMenu Me.mnuPopUp1
        ElseIf ID = 2 Then
            Me.PopupMenu Me.mnuPopUp2
        End If
    End If
End Sub

Private Sub vkTimer1_Timer()
    vkBar2.Value = vkBar2.Value + 1
End Sub

Private Sub vkTextBox1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    Me.Caption = vkTextBox1.GetLine(vkTextBox1.LineIndex)
End Sub

Private Sub vkVScroll1_Change(Value As Currency)
    Me.Caption = Rnd
End Sub

