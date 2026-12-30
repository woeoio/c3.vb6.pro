VERSION 5.00
Begin VB.Form frmAbout 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3645
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   Icon            =   "frmAbout.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3645
   ScaleWidth      =   4680
   StartUpPosition =   2  '屏幕中心
   Begin API_Bible.MyButton mbnOK 
      Height          =   390
      Left            =   2460
      TabIndex        =   2
      Top             =   3000
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   688
      Icon            =   "frmAbout.frx":000C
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
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "web:http://www.cnosblog.com"
      Height          =   180
      Left            =   1755
      TabIndex        =   9
      Top             =   2040
      Width           =   2430
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "msn:hu_li_hu_tu@hotmail.com"
      Height          =   180
      Left            =   1755
      TabIndex        =   8
      Top             =   1560
      Width           =   2430
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "QQ:10265431"
      Height          =   180
      Left            =   1755
      TabIndex        =   7
      Top             =   1800
      Width           =   990
   End
   Begin VB.Label Label2 
      Caption         =   "本软件部分示例来自于互联网版权归原作者所有"
      Height          =   375
      Left            =   1740
      TabIndex        =   6
      Top             =   2490
      Width           =   2370
   End
   Begin VB.Label lblAppTitle2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2385
      TabIndex        =   5
      Top             =   255
      Width           =   930
   End
   Begin VB.Label lblAppTitle3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      Height          =   180
      Left            =   360
      TabIndex        =   4
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "版权所有 (C) 2001-2006 狐狸糊涂"
      Height          =   180
      Left            =   1755
      TabIndex        =   3
      Top             =   1230
      Width           =   2790
   End
   Begin VB.Image Image1 
      Height          =   720
      Left            =   405
      Picture         =   "frmAbout.frx":0028
      Top             =   390
      Width           =   720
   End
   Begin VB.Label lblAppTitle1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   360
      Left            =   2415
      TabIndex        =   1
      Top             =   270
      Width           =   930
   End
   Begin VB.Label lblVersion 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      Height          =   180
      Left            =   2655
      TabIndex        =   0
      Top             =   825
      Width           =   540
   End
End
Attribute VB_Name = "frmAbout"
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

Private Sub Form_Load()
    
    Me.Caption = "关于 " & App.Title
    lblVersion.Caption = "版本 " & App.Major & "." & App.Minor & "." & App.Revision
    lblAppTitle1.Caption = App.Title
    lblAppTitle2.Caption = App.Title
    lblAppTitle3.Caption = App.Title

End Sub

Private Sub mbnOK_Click()
    Unload Me
End Sub
