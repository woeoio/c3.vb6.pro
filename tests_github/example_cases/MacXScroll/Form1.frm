VERSION 5.00
Begin VB.Form Form1 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "仿 MAC 风格滚动条   枕善居收藏汉化整理  http://www.mndsoft.com"
   ClientHeight    =   6495
   ClientLeft      =   990
   ClientTop       =   555
   ClientWidth     =   9540
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   9540
   Begin VB.PictureBox TB 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6495
      Index           =   1
      Left            =   0
      ScaleHeight     =   6495
      ScaleWidth      =   9600
      TabIndex        =   0
      Top             =   0
      Width           =   9600
      Begin Project1.iScroll iScroll 
         Height          =   5055
         Index           =   1
         Left            =   9000
         TabIndex        =   30
         Top             =   720
         Width           =   255
         _extentx        =   450
         _extenty        =   8916
         picindex        =   "3"
         scroll          =   "2"
         type            =   "1"
      End
      Begin Project1.iScroll iScroll 
         Height          =   5055
         Index           =   0
         Left            =   2840
         TabIndex        =   29
         Top             =   700
         Width           =   240
         _extentx        =   423
         _extenty        =   8916
         picindex        =   "2"
         scroll          =   "2"
         type            =   "1"
      End
      Begin VB.PictureBox Scroll_main 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Left            =   450
         ScaleHeight     =   5025
         ScaleWidth      =   2370
         TabIndex        =   17
         Top             =   700
         Width           =   2400
         Begin VB.PictureBox Scroll 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   12000
            Index           =   2
            Left            =   0
            ScaleHeight     =   12000
            ScaleWidth      =   2415
            TabIndex        =   18
            Top             =   120
            Width           =   2415
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "DNS 服务"
               Height          =   195
               Left            =   720
               TabIndex        =   23
               Top             =   9360
               Width           =   930
            End
            Begin VB.Image LMenu 
               Height          =   1920
               Index           =   3
               Left            =   240
               Picture         =   "Form1.frx":058A
               Top             =   7320
               Width           =   1920
            End
            Begin VB.Label Label25 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "POP3/SMTP 服务"
               Height          =   195
               Left            =   480
               TabIndex        =   22
               Top             =   6960
               Width           =   1455
            End
            Begin VB.Image LMenu 
               Height          =   1920
               Index           =   2
               Left            =   240
               Picture         =   "Form1.frx":2A45
               Top             =   4800
               Width           =   1920
            End
            Begin VB.Label Label26 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "FTP 服务器"
               Height          =   180
               Left            =   720
               TabIndex        =   21
               Top             =   4560
               Width           =   900
            End
            Begin VB.Image LMenu 
               Height          =   1920
               Index           =   1
               Left            =   240
               Picture         =   "Form1.frx":5236
               Top             =   2520
               Width           =   1920
            End
            Begin VB.Label Label27 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "防火墙"
               Height          =   195
               Left            =   960
               TabIndex        =   20
               Top             =   11760
               Width           =   525
            End
            Begin VB.Image LMenu 
               Height          =   1920
               Index           =   4
               Left            =   240
               Picture         =   "Form1.frx":789B
               Top             =   9720
               Width           =   1920
            End
            Begin VB.Label Label28 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "HTTP 服务器"
               Height          =   180
               Left            =   720
               TabIndex        =   19
               Top             =   2160
               Width           =   990
            End
            Begin VB.Image LMenu 
               Height          =   1920
               Index           =   0
               Left            =   240
               Picture         =   "Form1.frx":93C7
               Top             =   120
               Width           =   1920
            End
         End
      End
      Begin VB.PictureBox RMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Index           =   0
         Left            =   3480
         ScaleHeight     =   5025
         ScaleWidth      =   5385
         TabIndex        =   1
         Top             =   720
         Width           =   5415
         Begin VB.PictureBox Scroll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   4935
            Index           =   3
            Left            =   0
            ScaleHeight     =   4935
            ScaleWidth      =   5415
            TabIndex        =   2
            Top             =   0
            Width           =   5415
            Begin VB.Label Label38 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "安全"
               Height          =   180
               Left            =   3600
               TabIndex        =   4
               Top             =   2220
               Width           =   360
            End
            Begin VB.Image Image19 
               Height          =   1920
               Left            =   2520
               Picture         =   "Form1.frx":B9D3
               Top             =   240
               Width           =   1920
            End
            Begin VB.Label Label41 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "选项"
               Height          =   180
               Left            =   1020
               TabIndex        =   3
               Top             =   2220
               Width           =   360
            End
            Begin VB.Image Image22 
               Height          =   1875
               Left            =   240
               Picture         =   "Form1.frx":D002
               Top             =   120
               Width           =   1860
            End
         End
      End
      Begin VB.PictureBox RMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Index           =   1
         Left            =   3480
         ScaleHeight     =   5025
         ScaleWidth      =   5385
         TabIndex        =   13
         Top             =   720
         Width           =   5415
         Begin VB.PictureBox Scroll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   4935
            Index           =   4
            Left            =   0
            ScaleHeight     =   4935
            ScaleWidth      =   5415
            TabIndex        =   14
            Top             =   0
            Width           =   5415
            Begin VB.Label Label29 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "用户登录"
               Height          =   195
               Left            =   3240
               TabIndex        =   16
               Top             =   2160
               Width           =   1050
            End
            Begin VB.Image Image12 
               Height          =   1830
               Left            =   2640
               Picture         =   "Form1.frx":12694
               Top             =   240
               Width           =   1950
            End
            Begin VB.Label Label30 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "FTP 主参数"
               Height          =   195
               Left            =   600
               TabIndex        =   15
               Top             =   2160
               Width           =   1185
            End
            Begin VB.Image Image001 
               Height          =   1920
               Left            =   360
               Picture         =   "Form1.frx":167E0
               Top             =   240
               Width           =   1920
            End
         End
      End
      Begin VB.PictureBox RMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Index           =   2
         Left            =   3480
         ScaleHeight     =   5025
         ScaleWidth      =   5385
         TabIndex        =   9
         Top             =   720
         Width           =   5415
         Begin VB.PictureBox Scroll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   5055
            Index           =   5
            Left            =   0
            ScaleHeight     =   5055
            ScaleWidth      =   5415
            TabIndex        =   10
            Top             =   0
            Width           =   5415
            Begin VB.Label Label34 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "用户账户"
               Height          =   195
               Left            =   3240
               TabIndex        =   12
               Top             =   2160
               Width           =   1050
            End
            Begin VB.Image Image15 
               Height          =   1920
               Left            =   2760
               Picture         =   "Form1.frx":1826F
               Top             =   240
               Width           =   1920
            End
            Begin VB.Image Image16 
               Height          =   1920
               Left            =   240
               Picture         =   "Form1.frx":19844
               Top             =   120
               Width           =   1920
            End
            Begin VB.Label Label35 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "E-Mail 设置"
               Height          =   195
               Left            =   480
               TabIndex        =   11
               Top             =   2160
               Width           =   1320
            End
         End
      End
      Begin VB.PictureBox RMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Index           =   3
         Left            =   3480
         ScaleHeight     =   5025
         ScaleWidth      =   5385
         TabIndex        =   7
         Top             =   720
         Width           =   5415
         Begin VB.PictureBox Scroll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   2655
            Index           =   6
            Left            =   0
            ScaleHeight     =   2655
            ScaleWidth      =   5415
            TabIndex        =   8
            Top             =   0
            Width           =   5415
            Begin VB.Image Image17 
               Height          =   1920
               Left            =   240
               Picture         =   "Form1.frx":1AF61
               Top             =   120
               Width           =   1920
            End
         End
      End
      Begin VB.PictureBox RMenu 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   5055
         Index           =   4
         Left            =   3480
         ScaleHeight     =   5025
         ScaleWidth      =   5385
         TabIndex        =   5
         Top             =   720
         Width           =   5415
         Begin VB.PictureBox Scroll 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   4335
            Index           =   7
            Left            =   0
            ScaleHeight     =   4335
            ScaleWidth      =   5415
            TabIndex        =   6
            Top             =   0
            Width           =   5415
         End
      End
      Begin VB.Image Image1 
         Height          =   525
         Left            =   7680
         Picture         =   "Form1.frx":1CFDC
         Top             =   5880
         Width           =   1500
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "程序: Dmytro D."
         Height          =   180
         Left            =   480
         TabIndex        =   32
         Top             =   360
         Width           =   1350
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "欢迎光临枕善居    http://www.mndsoft.com"
         ForeColor       =   &H8000000D&
         Height          =   255
         Left            =   540
         TabIndex        =   31
         Top             =   6000
         Width           =   4335
      End
      Begin VB.Label CP 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "HTTP 服务器控制面板"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9.75
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   0
         Left            =   6240
         TabIndex        =   28
         Top             =   180
         Width           =   2070
      End
      Begin VB.Label CP 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "DNS 控制面板"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9.75
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   3
         Left            =   6480
         TabIndex        =   27
         Top             =   120
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Label CP 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "防火墙控制面板"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9.75
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   4
         Left            =   6120
         TabIndex        =   26
         Top             =   120
         Visible         =   0   'False
         Width           =   1470
      End
      Begin VB.Label CP 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "E-Mail 服务器控制面板"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9.75
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   2
         Left            =   6000
         TabIndex        =   25
         Top             =   120
         Visible         =   0   'False
         Width           =   2310
      End
      Begin VB.Label CP 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "HTTP 服务器控制面板"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9.75
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Index           =   1
         Left            =   6120
         TabIndex        =   24
         Top             =   120
         Visible         =   0   'False
         Width           =   2070
      End
   End
   Begin VB.Timer Timersub 
      Enabled         =   0   'False
      Interval        =   250
      Left            =   0
      Top             =   360
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：05/04/22
'描  述：仿 Mac X风格滚动条
'网  站：http://www.mndsoft.com/blog/
'e-mail：mnd@mndsoft.com
'OICQ  : 88382850
'****************************************************************************

Private Sub LMenu_Click(Index As Integer)
    On Error Resume Next
    Dim a As Integer
    
    For a = 0 To 16
        RMenu(a).Visible = False
        CP(a).Visible = False
    Next
    
    RMenu(Index).Visible = True
    CP(Index).Visible = True
    
    'If Index >= 14 Then
    iScroll(1).PicIndex = Index + 3
    'ElseIf Index >= 8 Then
    'iScroll(5).PicIndex = Index + 5
    'ElseIf Index >= 5 Then
    'iScroll(3).PicIndex = Index + 4
    'ElseIf Index >= 0 Then
    'iScroll(1).PicIndex = Index + 3
    'End If
End Sub

