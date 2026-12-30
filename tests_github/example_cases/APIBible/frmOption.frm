VERSION 5.00
Begin VB.Form frmOption 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "配置"
   ClientHeight    =   6225
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6555
   Icon            =   "frmOption.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6225
   ScaleWidth      =   6555
   StartUpPosition =   2  '屏幕中心
   Begin VB.Frame faePanel 
      Caption         =   "属性"
      Height          =   4905
      Index           =   4
      Left            =   4215
      TabIndex        =   37
      Top             =   540
      Visible         =   0   'False
      Width           =   6105
      Begin VB.PictureBox Picture4 
         BorderStyle     =   0  'None
         Height          =   4545
         Left            =   135
         ScaleHeight     =   4545
         ScaleWidth      =   5745
         TabIndex        =   62
         Top             =   255
         Width           =   5745
         Begin VB.Frame Frame5 
            Caption         =   "StructLayoutAttribute设置"
            Height          =   2250
            Left            =   0
            TabIndex        =   80
            Top             =   2310
            Width           =   4605
            Begin VB.PictureBox Picture10 
               BorderStyle     =   0  'None
               Height          =   1575
               Left            =   240
               ScaleHeight     =   1575
               ScaleWidth      =   3870
               TabIndex        =   81
               Top             =   360
               Width           =   3870
               Begin VB.CheckBox Check29 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   91
                  Top             =   1320
                  Width           =   720
               End
               Begin VB.CheckBox Check28 
                  Caption         =   "Size"
                  Height          =   225
                  Left            =   840
                  TabIndex        =   90
                  Top             =   1320
                  Width           =   810
               End
               Begin VB.CheckBox Check27 
                  Caption         =   "Pack"
                  Height          =   225
                  Left            =   840
                  TabIndex        =   89
                  Top             =   990
                  Width           =   810
               End
               Begin VB.CheckBox Check26 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   88
                  Top             =   990
                  Width           =   720
               End
               Begin VB.ComboBox Combo7 
                  Height          =   300
                  ItemData        =   "frmOption.frx":000C
                  Left            =   1710
                  List            =   "frmOption.frx":002B
                  Style           =   2  'Dropdown List
                  TabIndex        =   87
                  Top             =   975
                  Width           =   960
               End
               Begin VB.CheckBox Check25 
                  Caption         =   "LayoutKind"
                  Height          =   225
                  Left            =   840
                  TabIndex        =   86
                  Top             =   300
                  Width           =   1245
               End
               Begin VB.ComboBox Combo6 
                  Height          =   300
                  ItemData        =   "frmOption.frx":004F
                  Left            =   2175
                  List            =   "frmOption.frx":005C
                  Style           =   2  'Dropdown List
                  TabIndex        =   85
                  Top             =   285
                  Width           =   1605
               End
               Begin VB.CheckBox Check23 
                  Caption         =   "CharSet"
                  Height          =   225
                  Left            =   840
                  TabIndex        =   84
                  Top             =   645
                  Width           =   1080
               End
               Begin VB.CheckBox Check22 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   83
                  Top             =   630
                  Width           =   720
               End
               Begin VB.ComboBox Combo5 
                  Height          =   300
                  ItemData        =   "frmOption.frx":007C
                  Left            =   1935
                  List            =   "frmOption.frx":0089
                  Style           =   2  'Dropdown List
                  TabIndex        =   82
                  Top             =   630
                  Width           =   1350
               End
               Begin VB.Label Label6 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "注释属性"
                  Height          =   180
                  Left            =   0
                  TabIndex        =   94
                  Top             =   0
                  Width           =   720
               End
               Begin VB.Label Label5 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "添加属性"
                  Height          =   180
                  Left            =   855
                  TabIndex        =   93
                  Top             =   15
                  Width           =   720
               End
               Begin VB.Label Label4 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "属性取值"
                  Height          =   180
                  Left            =   2850
                  TabIndex        =   92
                  Top             =   15
                  Width           =   720
               End
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "DllImportAttribute设置"
            Height          =   2250
            Left            =   0
            TabIndex        =   63
            Top             =   0
            Width           =   4605
            Begin VB.PictureBox Picture5 
               BorderStyle     =   0  'None
               Height          =   1740
               Left            =   240
               ScaleHeight     =   1740
               ScaleWidth      =   4290
               TabIndex        =   64
               Top             =   360
               Width           =   4290
               Begin VB.ComboBox Combo1 
                  Height          =   300
                  ItemData        =   "frmOption.frx":00A3
                  Left            =   2385
                  List            =   "frmOption.frx":00AD
                  Style           =   2  'Dropdown List
                  TabIndex        =   65
                  Top             =   315
                  Width           =   1350
               End
               Begin VB.ComboBox Combo2 
                  Height          =   300
                  ItemData        =   "frmOption.frx":00BE
                  Left            =   1995
                  List            =   "frmOption.frx":00CB
                  Style           =   2  'Dropdown List
                  TabIndex        =   66
                  Top             =   690
                  Width           =   1350
               End
               Begin VB.ComboBox Combo3 
                  Height          =   300
                  ItemData        =   "frmOption.frx":00E5
                  Left            =   2550
                  List            =   "frmOption.frx":00EF
                  Style           =   2  'Dropdown List
                  TabIndex        =   67
                  Top             =   1050
                  Width           =   1350
               End
               Begin VB.ComboBox Combo4 
                  Height          =   300
                  ItemData        =   "frmOption.frx":0100
                  Left            =   2880
                  List            =   "frmOption.frx":010A
                  Style           =   2  'Dropdown List
                  TabIndex        =   68
                  Top             =   1425
                  Width           =   1350
               End
               Begin VB.CheckBox Check21 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   76
                  Top             =   1440
                  Width           =   720
               End
               Begin VB.CheckBox Check20 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   75
                  Top             =   1080
                  Width           =   720
               End
               Begin VB.CheckBox Check19 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   74
                  Top             =   705
                  Width           =   720
               End
               Begin VB.CheckBox Check18 
                  Caption         =   "注释"
                  Height          =   225
                  Left            =   15
                  TabIndex        =   73
                  Top             =   345
                  Width           =   720
               End
               Begin VB.CheckBox Check17 
                  Caption         =   "CallingConvention"
                  Height          =   210
                  Left            =   840
                  TabIndex        =   72
                  Top             =   1440
                  Width           =   2100
               End
               Begin VB.CheckBox Check16 
                  Caption         =   "ExactSpelling"
                  Height          =   210
                  Left            =   840
                  TabIndex        =   71
                  Top             =   1080
                  Width           =   1770
               End
               Begin VB.CheckBox Check15 
                  Caption         =   "CharSet"
                  Height          =   225
                  Left            =   840
                  TabIndex        =   70
                  Top             =   705
                  Width           =   1125
               End
               Begin VB.CheckBox Check14 
                  Caption         =   "SetLastError"
                  Height          =   210
                  Left            =   840
                  TabIndex        =   69
                  Top             =   345
                  Width           =   1605
               End
               Begin VB.Label Label3 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "属性取值"
                  Height          =   180
                  Left            =   2850
                  TabIndex        =   79
                  Top             =   15
                  Width           =   720
               End
               Begin VB.Label Label2 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "添加属性"
                  Height          =   180
                  Left            =   840
                  TabIndex        =   78
                  Top             =   15
                  Width           =   720
               End
               Begin VB.Label Label1 
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "注释属性"
                  Height          =   180
                  Left            =   0
                  TabIndex        =   77
                  Top             =   15
                  Width           =   720
               End
            End
         End
      End
   End
   Begin VB.Frame faePanel 
      Caption         =   "函数中有Any类型"
      Height          =   4905
      Index           =   3
      Left            =   2730
      TabIndex        =   2
      Top             =   540
      Visible         =   0   'False
      Width           =   6105
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         Height          =   4545
         Left            =   120
         ScaleHeight     =   4545
         ScaleWidth      =   5910
         TabIndex        =   8
         Top             =   225
         Width           =   5910
         Begin VB.Frame Frame7 
            Caption         =   "易语言"
            Height          =   1845
            Left            =   15
            TabIndex        =   56
            Top             =   1995
            Width           =   1890
            Begin VB.PictureBox Picture11 
               BorderStyle     =   0  'None
               Height          =   1335
               Left            =   180
               ScaleHeight     =   1335
               ScaleWidth      =   1575
               TabIndex        =   57
               Top             =   315
               Width           =   1575
               Begin VB.OptionButton otnEAnyType 
                  Caption         =   "默认不转换"
                  Height          =   180
                  Index           =   3
                  Left            =   30
                  TabIndex        =   61
                  Top             =   1050
                  Width           =   1530
               End
               Begin VB.OptionButton otnEAnyType 
                  Caption         =   "转换为数值型"
                  Height          =   180
                  Index           =   2
                  Left            =   30
                  TabIndex        =   60
                  Top             =   705
                  Width           =   1530
               End
               Begin VB.OptionButton otnEAnyType 
                  Caption         =   "转换为文本型"
                  Height          =   180
                  Index           =   1
                  Left            =   30
                  TabIndex        =   59
                  Top             =   375
                  Width           =   1530
               End
               Begin VB.OptionButton otnEAnyType 
                  Caption         =   "询问"
                  Height          =   180
                  Index           =   0
                  Left            =   30
                  TabIndex        =   58
                  Top             =   30
                  Value           =   -1  'True
                  Width           =   1530
               End
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "C# 7.x/8.0"
            Height          =   1845
            Left            =   3975
            TabIndex        =   50
            Top             =   15
            Width           =   1905
            Begin VB.PictureBox Picture9 
               BorderStyle     =   0  'None
               Height          =   1440
               Left            =   225
               ScaleHeight     =   1440
               ScaleWidth      =   1620
               TabIndex        =   51
               Top             =   225
               Width           =   1620
               Begin VB.OptionButton otnCS7_8AnyType 
                  Caption         =   "询问"
                  Height          =   180
                  Index           =   0
                  Left            =   15
                  TabIndex        =   55
                  Top             =   120
                  Value           =   -1  'True
                  Width           =   1530
               End
               Begin VB.OptionButton otnCS7_8AnyType 
                  Caption         =   "转换为文本型"
                  Height          =   180
                  Index           =   1
                  Left            =   15
                  TabIndex        =   54
                  Top             =   460
                  Width           =   1530
               End
               Begin VB.OptionButton otnCS7_8AnyType 
                  Caption         =   "转换为数值型"
                  Height          =   180
                  Index           =   2
                  Left            =   15
                  TabIndex        =   53
                  Top             =   800
                  Width           =   1530
               End
               Begin VB.OptionButton otnCS7_8AnyType 
                  Caption         =   "默认不转换"
                  Height          =   180
                  Index           =   3
                  Left            =   15
                  TabIndex        =   52
                  Top             =   1140
                  Width           =   1530
               End
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "VB 7.x/8.0"
            Height          =   1845
            Left            =   1980
            TabIndex        =   44
            Top             =   15
            Width           =   1905
            Begin VB.PictureBox Picture8 
               BorderStyle     =   0  'None
               Height          =   1440
               Left            =   225
               ScaleHeight     =   1440
               ScaleWidth      =   1620
               TabIndex        =   45
               Top             =   225
               Width           =   1620
               Begin VB.OptionButton otnVB7_8AnyType 
                  Caption         =   "默认不转换"
                  Height          =   180
                  Index           =   3
                  Left            =   15
                  TabIndex        =   49
                  Top             =   1140
                  Width           =   1530
               End
               Begin VB.OptionButton otnVB7_8AnyType 
                  Caption         =   "转换为数值型"
                  Height          =   180
                  Index           =   2
                  Left            =   15
                  TabIndex        =   48
                  Top             =   800
                  Width           =   1530
               End
               Begin VB.OptionButton otnVB7_8AnyType 
                  Caption         =   "转换为文本型"
                  Height          =   180
                  Index           =   1
                  Left            =   15
                  TabIndex        =   47
                  Top             =   460
                  Width           =   1530
               End
               Begin VB.OptionButton otnVB7_8AnyType 
                  Caption         =   "询问"
                  Height          =   180
                  Index           =   0
                  Left            =   15
                  TabIndex        =   46
                  Top             =   120
                  Value           =   -1  'True
                  Width           =   1530
               End
            End
         End
         Begin VB.Frame Frame1 
            Caption         =   "VB 6.0"
            Height          =   1845
            Left            =   15
            TabIndex        =   38
            Top             =   30
            Width           =   1890
            Begin VB.PictureBox Picture7 
               BorderStyle     =   0  'None
               Height          =   1335
               Left            =   180
               ScaleHeight     =   1335
               ScaleWidth      =   1575
               TabIndex        =   39
               Top             =   315
               Width           =   1575
               Begin VB.OptionButton otnVB6AnyType 
                  Caption         =   "转换为数值型"
                  Height          =   210
                  Index           =   2
                  Left            =   0
                  TabIndex        =   43
                  Top             =   750
                  Width           =   1590
               End
               Begin VB.OptionButton otnVB6AnyType 
                  Caption         =   "转换为文本型"
                  Height          =   195
                  Index           =   1
                  Left            =   0
                  TabIndex        =   42
                  Top             =   390
                  Width           =   1590
               End
               Begin VB.OptionButton otnVB6AnyType 
                  Caption         =   "询问"
                  Height          =   225
                  Index           =   0
                  Left            =   0
                  TabIndex        =   41
                  Top             =   0
                  Value           =   -1  'True
                  Width           =   1590
               End
               Begin VB.OptionButton otnVB6AnyType 
                  Caption         =   "默认不转换"
                  Height          =   210
                  Index           =   3
                  Left            =   0
                  TabIndex        =   40
                  Top             =   1125
                  Width           =   1590
               End
            End
         End
      End
   End
   Begin VB.Frame faePanel 
      Caption         =   "代码风格"
      Height          =   4905
      Index           =   2
      Left            =   1710
      TabIndex        =   3
      Top             =   540
      Visible         =   0   'False
      Width           =   6105
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   4575
         Left            =   105
         ScaleHeight     =   4575
         ScaleWidth      =   5835
         TabIndex        =   4
         Top             =   225
         Width           =   5835
         Begin VB.OptionButton otnCodeFormat 
            Caption         =   "Option4"
            Height          =   540
            Index           =   1
            Left            =   135
            TabIndex        =   7
            Top             =   1192
            Width           =   2550
         End
         Begin VB.OptionButton otnCodeFormat 
            Caption         =   "Option4"
            Height          =   735
            Index           =   0
            Left            =   135
            TabIndex        =   6
            Top             =   60
            Value           =   -1  'True
            Width           =   2505
         End
         Begin VB.OptionButton otnCodeFormat 
            Caption         =   "Option4"
            Height          =   735
            Index           =   2
            Left            =   135
            TabIndex        =   5
            Top             =   2130
            Width           =   2655
         End
      End
   End
   Begin VB.Frame faePanel 
      Caption         =   "自动化"
      Height          =   4905
      Index           =   1
      Left            =   945
      TabIndex        =   10
      Top             =   570
      Visible         =   0   'False
      Width           =   6105
      Begin VB.PictureBox Picture3 
         BorderStyle     =   0  'None
         Height          =   4380
         Left            =   165
         ScaleHeight     =   4380
         ScaleWidth      =   5865
         TabIndex        =   11
         Top             =   315
         Width           =   5865
         Begin VB.CheckBox Check13 
            Caption         =   "保持函数与函数之间的独立性"
            Height          =   195
            Left            =   2775
            TabIndex        =   31
            Top             =   2250
            Width           =   2955
         End
         Begin VB.CheckBox Check12 
            Caption         =   "把函数与相关类型常数封装为类"
            Height          =   195
            Left            =   2775
            TabIndex        =   30
            Top             =   1885
            Width           =   2940
         End
         Begin VB.CheckBox Check34 
            Caption         =   "VB6声明去除别名"
            Height          =   195
            Left            =   2775
            TabIndex        =   27
            Top             =   1535
            Width           =   2100
         End
         Begin VB.CheckBox Check33 
            Caption         =   "添加为易语言声明时汉化部分参数"
            Height          =   210
            Left            =   2775
            TabIndex        =   26
            Top             =   1155
            Width           =   3090
         End
         Begin VB.CheckBox Check32 
            Caption         =   "显示声明VB.NET常量"
            Height          =   210
            Left            =   0
            TabIndex        =   25
            Top             =   3955
            Width           =   2145
         End
         Begin VB.CheckBox Check31 
            Caption         =   "显示声明VB6常量"
            Height          =   210
            Left            =   0
            TabIndex        =   24
            Top             =   3564
            Width           =   2235
         End
         Begin VB.CheckBox Check30 
            Caption         =   "自动添加Option Explieit"
            Height          =   210
            Left            =   0
            TabIndex        =   23
            Top             =   3173
            Width           =   2370
         End
         Begin VB.CheckBox Check1 
            Caption         =   "自动添加函数中的类型"
            Height          =   210
            Left            =   0
            TabIndex        =   22
            Top             =   0
            Width           =   2115
         End
         Begin VB.CheckBox Check2 
            Caption         =   "自动添加类型中的类型"
            Height          =   210
            Left            =   0
            TabIndex        =   21
            Top             =   391
            Width           =   2115
         End
         Begin VB.CheckBox Check3 
            Caption         =   "自动添加常数中的常数"
            Height          =   210
            Left            =   0
            TabIndex        =   20
            Top             =   1173
            Width           =   2115
         End
         Begin VB.CheckBox Check5 
            Caption         =   "自动整理声明"
            Height          =   210
            Left            =   0
            TabIndex        =   19
            Top             =   1564
            Width           =   2115
         End
         Begin VB.CheckBox Check9 
            Caption         =   "自动感知类型/常数"
            Height          =   255
            Left            =   0
            TabIndex        =   18
            Top             =   1955
            Width           =   2115
         End
         Begin VB.CheckBox Check4 
            Caption         =   "自动添加类型中的常数"
            Height          =   210
            Left            =   0
            TabIndex        =   17
            Top             =   782
            Width           =   2115
         End
         Begin VB.CheckBox Check11 
            Caption         =   "自动添加注释"
            Height          =   195
            Left            =   2775
            TabIndex        =   16
            Top             =   60
            Width           =   2115
         End
         Begin VB.CheckBox Check6 
            Caption         =   "C#/VB.net结构体添加为类"
            Height          =   210
            Left            =   0
            TabIndex        =   15
            Top             =   2391
            Width           =   2415
         End
         Begin VB.ComboBox Combo8 
            Height          =   300
            ItemData        =   "frmOption.frx":011E
            Left            =   3600
            List            =   "frmOption.frx":0128
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   345
            Width           =   1695
         End
         Begin VB.ComboBox Combo9 
            Height          =   300
            ItemData        =   "frmOption.frx":0141
            Left            =   3600
            List            =   "frmOption.frx":0151
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   705
            Width           =   1695
         End
         Begin VB.CheckBox Check24 
            Caption         =   "自动添加Imports/using"
            Height          =   210
            Left            =   0
            TabIndex        =   12
            Top             =   2782
            Width           =   2415
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "C#"
            Height          =   180
            Left            =   3225
            TabIndex        =   29
            Top             =   750
            Width           =   180
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "VB6"
            Height          =   180
            Left            =   3180
            TabIndex        =   28
            Top             =   390
            Width           =   270
         End
      End
   End
   Begin API_Bible.MyButton mbnCancel 
      Height          =   360
      Left            =   3780
      TabIndex        =   1
      Top             =   5745
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   635
      Icon            =   "frmOption.frx":0177
      Style           =   8
      Caption         =   " 取消 "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin API_Bible.MyButton mbnOK 
      Height          =   360
      Left            =   1590
      TabIndex        =   0
      Top             =   5745
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   635
      Icon            =   "frmOption.frx":0193
      Style           =   8
      Caption         =   " 确定 "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin VB.Frame faePanel 
      Caption         =   "设置"
      Height          =   4905
      Index           =   0
      Left            =   210
      TabIndex        =   32
      Top             =   570
      Width           =   6105
      Begin VB.PictureBox Picture6 
         BorderStyle     =   0  'None
         Height          =   4395
         Left            =   165
         ScaleHeight     =   4395
         ScaleWidth      =   5820
         TabIndex        =   33
         Top             =   330
         Width           =   5820
         Begin VB.CheckBox Check7 
            Caption         =   "记忆窗口大小"
            Height          =   195
            Left            =   0
            TabIndex        =   36
            Top             =   15
            Width           =   1830
         End
         Begin VB.CheckBox Check8 
            Caption         =   "记忆窗口位置"
            Height          =   225
            Left            =   0
            TabIndex        =   35
            Top             =   360
            Width           =   1830
         End
         Begin VB.CheckBox Check10 
            Caption         =   "启动时显示logo"
            Height          =   210
            Left            =   0
            TabIndex        =   34
            Top             =   735
            Width           =   1830
         End
      End
   End
   Begin API_Bible.ctlTabs ctlTabs 
      Height          =   5460
      Left            =   75
      TabIndex        =   9
      Top             =   135
      Width           =   6360
      _ExtentX        =   11218
      _ExtentY        =   9631
      TABWIDE         =   70
      TABHIGH         =   20
      TABCOUNT        =   5
      TABSELECTED     =   1
      TABSTYLE        =   0
      CAPTIONSTYLE    =   4
      FOCUSRECT       =   0   'False
      TABCAPTION1     =   "设置"
      TABCAPTION2     =   "自动化"
      TABCAPTION3     =   "代码风格"
      TABCAPTION4     =   "特殊类型"
      TABCAPTION5     =   "属性"
      BeginProperty TABFONT {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty TABFONTACTIVE {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TABCOLOR        =   -2147483632
      TABCOLORACTIVE  =   -2147483633
      TEXTCOLOR       =   -2147483628
      TEXTCOLORACTIVE =   -2147483630
   End
End
Attribute VB_Name = "frmOption"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/07/04
'描    述： 超强中文API函数浏览器 Ver 3.5.2
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Option Explicit

Private Sub ctlTabs_TabClick(OldTab As Integer, NewTab As Integer)
    faePanel(OldTab - 1).Visible = False
    faePanel(NewTab - 1).Visible = True
End Sub

Private Sub Form_Load()
    Dim lngIndex As Long
    For lngIndex = 1 To faePanel.UBound
        faePanel(lngIndex).Move faePanel(0).Left, faePanel(0).Top
    Next lngIndex
    
    otnCodeFormat(0).Caption = "public class Win32API()" _
                                & vbCrLf _
                                & "{" _
                                & vbCrLf _
                                & Space$(4) _
                                & "// 声明" _
                                & vbCrLf _
                                & "}"
    otnCodeFormat(1).Caption = "public class Win32API(){" _
                                & vbCrLf _
                                & Space$(4) _
                                & "// 声明" _
                                & vbCrLf _
                                & "}"
                                
    otnCodeFormat(2).Caption = "public class Win32API()" _
                                & vbCrLf _
                                & Space$(4) _
                                & "{" _
                                & vbCrLf _
                                & Space$(4) _
                                & "// 声明" _
                                & vbCrLf _
                                & Space$(4) _
                                & "}"
    
    
    '读取设置
    
    '显示logo
    Check10.Value = ReadOption(1)
    
    '自动添加函数中的类型
    Check1.Value = ReadOption(2)
    
    '自动添加类型中的类型
    Check2.Value = ReadOption(3)
    
    '自动添加类型中的常数
    Check4.Value = ReadOption(4)
    
    '自动添加常数中的常数
    Check3.Value = ReadOption(5)
    
    '自动整理声明
    Check5.Value = ReadOption(6)
    
    '自动感知类型/常数
    Check9.Value = ReadOption(7)
    
    'C#/VB.net结构体添加为类
    Check6.Value = ReadOption(8)
    
    '自动添加Imports/using
    Check24.Value = ReadOption(9)
    
    '自动添加注释
    Check11.Value = ReadOption(10)
    
    'VB6注释样式
    Combo8.ListIndex = ReadOption(11)
    
    'C#注释样式
    Combo9.ListIndex = ReadOption(12)
    
    '花括号样式
    otnCodeFormat(ReadOption(13)).Value = True
    
    '函数中有Any类型
    otnVB6AnyType(ReadOption(14)).Value = True
    otnVB7_8AnyType(ReadOption(51)).Value = True
    otnCS7_8AnyType(ReadOption(52)).Value = True
    otnEAnyType(ReadOption(53)).Value = True
    
    'DllImport设置----------------------------
    Check14.Value = ReadOption(15)
    Check15.Value = ReadOption(16)
    Check16.Value = ReadOption(17)
    Check17.Value = ReadOption(18)
    
    Combo1.ListIndex = ReadOption(19)
    Combo2.ListIndex = ReadOption(20)
    Combo3.ListIndex = ReadOption(21)
    Combo4.ListIndex = ReadOption(22)

    Check18.Value = ReadOption(23)
    Check19.Value = ReadOption(24)
    Check20.Value = ReadOption(25)
    Check21.Value = ReadOption(26)

    'StructLayout设置-------------------------

    Check25.Value = ReadOption(27)
    Check23.Value = ReadOption(28)
    Check27.Value = ReadOption(29)
    Check28.Value = ReadOption(30)

    Combo6.ListIndex = ReadOption(31)
    Combo5.ListIndex = ReadOption(32)
    Combo7.ListIndex = ReadOption(33)

    Check22.Value = ReadOption(34)
    Check26.Value = ReadOption(35)
    Check29.Value = ReadOption(36)
    
    '保持函数与函数之间的独立性
    Check13.Value = ReadOption(37)
    
    '把函数类型常量封装为类
    Check12.Value = ReadOption(38)
    
    '记忆窗口位置
    Check7.Value = ReadOption(39)
    
    '记忆窗口大小
    Check8.Value = ReadOption(40)
    
    '自动添加Option Explicit
    Check30.Value = ReadOption(46)
    
    '显示声明VB常量
    Check31.Value = ReadOption(47)
    
    '显示声明VB.NET常量
    Check32.Value = ReadOption(48)
    
    '添加为易语言声明时汉化部分参数
    Check33.Value = ReadOption(49)

    'VB声明去除别名
    Check34.Value = ReadOption(50)
    
End Sub
Private Sub mbnCancel_Click()
    Unload Me
End Sub
Private Sub mbnOK_Click()
    '写设置
    
    '显示logo
    WriteOption 1, Check10.Value
    
    '自动添加函数中的类型
    WriteOption 2, Check1.Value
    
    '自动添加类型中的类型
    WriteOption 3, Check2.Value
    
    '自动添加类型中的常数
    WriteOption 4, Check4.Value
    
    '自动添加常数中的常数
    WriteOption 5, Check3.Value
    
    '自动整理声明
    WriteOption 6, Check5.Value
    
    '自动感知类型/常数
    WriteOption 7, Check9.Value
    
    'C#/VB.net结构体添加为类
    WriteOption 8, Check6.Value
    
    '自动添加Imports/using
    WriteOption 9, Check24.Value
    
    '自动添加注释
    WriteOption 10, Check11.Value
    
    'VB6注释样式
    WriteOption 11, Combo8.ListIndex
    
    'C#注释样式
    WriteOption 12, Combo9.ListIndex
    
    '花括号样式
    WriteOption 13, IIf(otnCodeFormat(0).Value, 0, IIf(otnCodeFormat(1).Value, 1, 2))
    
    '函数中有Any类型
    WriteOption 14, IIf(otnVB6AnyType(0).Value, 0, IIf(otnVB6AnyType(1).Value, 1, IIf(otnVB6AnyType(2).Value, 2, 3)))
    WriteOption 51, IIf(otnVB7_8AnyType(0).Value, 0, IIf(otnVB7_8AnyType(1).Value, 1, IIf(otnVB7_8AnyType(2).Value, 2, 3)))
    WriteOption 52, IIf(otnCS7_8AnyType(0).Value, 0, IIf(otnCS7_8AnyType(1).Value, 1, IIf(otnCS7_8AnyType(2).Value, 2, 3)))
    WriteOption 53, IIf(otnEAnyType(0).Value, 0, IIf(otnEAnyType(1).Value, 1, IIf(otnEAnyType(2).Value, 2, 3)))
    
    'DllImport设置----------------------------
    WriteOption 15, Check14.Value
    WriteOption 16, Check15.Value
    WriteOption 17, Check16.Value
    WriteOption 18, Check17.Value
    
    WriteOption 19, Combo1.ListIndex
    WriteOption 20, Combo2.ListIndex
    WriteOption 21, Combo3.ListIndex
    WriteOption 22, Combo4.ListIndex

    WriteOption 23, Check18.Value
    WriteOption 24, Check19.Value
    WriteOption 25, Check20.Value
    WriteOption 26, Check21.Value

    'StructLayout设置-------------------------

    WriteOption 27, Check25.Value
    WriteOption 28, Check23.Value
    WriteOption 29, Check27.Value
    WriteOption 30, Check28.Value

    WriteOption 31, Combo6.ListIndex
    WriteOption 32, Combo5.ListIndex
    WriteOption 33, Combo7.ListIndex

    WriteOption 34, Check22.Value
    WriteOption 35, Check26.Value
    WriteOption 36, Check29.Value
    
    '保持函数与函数之间的独立性
    WriteOption 37, Check13.Value
    
    '把函数类型常量封装为类
    WriteOption 38, Check12.Value
    
    '记忆窗口位置
    WriteOption 39, Check7.Value
    
    '记忆窗口大小
    WriteOption 40, Check8.Value
       
    '自动添加Option Explicit
    WriteOption 46, Check30.Value

    '显示声明VB常量
    WriteOption 47, Check31.Value

    '显示声明VB.NET常量
    WriteOption 48, Check32.Value
    
    '添加为易语言声明时汉化部分参数
    WriteOption 49, Check33.Value
    
    'VB声明去除别名
    WriteOption 50, Check34.Value
    
    Unload Me
    
End Sub

