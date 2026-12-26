VERSION 5.00
Begin VB.Form frmInput 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5775
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4575
   Icon            =   "frmInput.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5775
   ScaleWidth      =   4575
   StartUpPosition =   2  '屏幕中心
   Begin VB.Frame faeRename 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   2070
      Left            =   90
      TabIndex        =   11
      Top             =   2370
      Visible         =   0   'False
      Width           =   4005
      Begin VB.TextBox txtReName 
         Height          =   315
         Left            =   765
         TabIndex        =   2
         Top             =   480
         Width           =   2370
      End
      Begin API_Bible.MyButton mbnReNameCancel 
         Cancel          =   -1  'True
         Height          =   390
         Left            =   2115
         TabIndex        =   13
         Top             =   1035
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   688
         Icon            =   "frmInput.frx":038A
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
      Begin API_Bible.MyButton mbnReNameOK 
         Default         =   -1  'True
         Height          =   390
         Left            =   645
         TabIndex        =   14
         Top             =   1035
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   688
         Icon            =   "frmInput.frx":03A6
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
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "请输入新名字:"
         Height          =   180
         Left            =   495
         TabIndex        =   12
         Top             =   210
         Width           =   1170
      End
   End
   Begin VB.Frame faeInputClassName 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   2175
      Left            =   75
      TabIndex        =   3
      Top             =   90
      Visible         =   0   'False
      Width           =   4005
      Begin VB.TextBox txtInputClassName 
         Height          =   300
         Left            =   795
         TabIndex        =   0
         Top             =   525
         Width           =   2415
      End
      Begin API_Bible.MyButton mbnCs 
         Height          =   375
         Left            =   1560
         TabIndex        =   4
         Top             =   1095
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   661
         Icon            =   "frmInput.frx":03C2
         Style           =   8
         Caption         =   "&C#类"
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
      Begin API_Bible.MyButton mbnInputClassNameCancel 
         Height          =   375
         Left            =   2595
         TabIndex        =   5
         Top             =   1095
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   661
         Icon            =   "frmInput.frx":03DE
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
      Begin API_Bible.MyButton mbnVbnet 
         Height          =   375
         Left            =   525
         TabIndex        =   6
         Top             =   1095
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   661
         Icon            =   "frmInput.frx":03FA
         Style           =   8
         Caption         =   "&VB.net类"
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "请输入类名:"
         Height          =   180
         Left            =   690
         TabIndex        =   7
         Top             =   210
         Width           =   990
      End
   End
   Begin API_Bible.MyListBox mlbFavorite 
      Height          =   4650
      Left            =   165
      TabIndex        =   1
      Top             =   435
      Width           =   4260
      _ExtentX        =   7514
      _ExtentY        =   8202
      Picture         =   "frmInput.frx":0416
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      IconFocus       =   0   'False
      RowHeight       =   18
      ShowIcon        =   -1  'True
      AutoHideScrollBars=   -1  'True
   End
   Begin API_Bible.MyButton mbnAddFavoriteCancel 
      Height          =   390
      Left            =   2490
      TabIndex        =   8
      Top             =   5220
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   688
      Icon            =   "frmInput.frx":0432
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
   Begin API_Bible.MyButton mbnAddFavoriteOK 
      Height          =   390
      Left            =   870
      TabIndex        =   9
      Top             =   5235
      Width           =   1125
      _ExtentX        =   1984
      _ExtentY        =   688
      Icon            =   "frmInput.frx":044E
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
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "添加到:"
      Height          =   180
      Left            =   165
      TabIndex        =   10
      Top             =   135
      Width           =   630
   End
End
Attribute VB_Name = "frmInput"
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
'收藏夹确定
Private Sub mbnAddFavoriteOK_Click()
    bcInputButton = ClickOK
    intMyListBoxListIndex = mlbFavorite.ListIndex
    Unload Me
End Sub
'收藏夹取消
Private Sub mbnAddFavoriteCancel_Click()
    mbnInputClassNameCancel_Click
End Sub
'取消输入类名
Private Sub mbnInputClassNameCancel_Click()
    bcInputButton = ClickCancel
    Unload Me
End Sub
'C#
Private Sub mbnCs_Click()
    bcInputButton = ClickCSharp
    strClassName = txtInputClassName
    Unload Me
End Sub
'取消重命名
Private Sub mbnReNameCancel_Click()
    mbnInputClassNameCancel_Click
End Sub
'确认重命名
Private Sub mbnReNameOK_Click()
    bcInputButton = ClickOK
    strReNameSaveNewName = txtReName.Text
    Unload Me
End Sub

'vb.net
Private Sub mbnVbnet_Click()
    bcInputButton = ClickVbNet
    strClassName = txtInputClassName
    Unload Me
End Sub
