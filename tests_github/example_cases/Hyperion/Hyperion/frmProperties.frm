VERSION 5.00
Begin VB.Form frmProperties 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "文件属性"
   ClientHeight    =   2895
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5445
   Icon            =   "frmProperties.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   5445
   StartUpPosition =   1  '所有者中心
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   2895
      Left            =   0
      ScaleHeight     =   2865
      ScaleWidth      =   5415
      TabIndex        =   0
      Top             =   0
      Width           =   5445
      Begin VB.PictureBox Pic32 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   480
         Left            =   4740
         ScaleHeight     =   480
         ScaleWidth      =   480
         TabIndex        =   6
         Top             =   210
         Width           =   480
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "关闭"
         BeginProperty Font 
            Name            =   "宋体"
            Size            =   9
            Charset         =   134
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   4020
         TabIndex        =   2
         Top             =   2280
         Width           =   1185
      End
      Begin VB.Label lblProperties 
         AutoSize        =   -1  'True
         Caption         =   "详细:"
         Height          =   180
         Index           =   5
         Left            =   120
         TabIndex        =   8
         Top             =   2010
         Width           =   450
      End
      Begin VB.Label lblProperties 
         AutoSize        =   -1  'True
         Caption         =   "版本:"
         Height          =   180
         Index           =   4
         Left            =   120
         TabIndex        =   7
         Top             =   1710
         Width           =   450
      End
      Begin VB.Label lblProperties 
         AutoSize        =   -1  'True
         Caption         =   "描述:"
         Height          =   180
         Index           =   3
         Left            =   120
         TabIndex        =   5
         Top             =   1410
         Width           =   450
      End
      Begin VB.Label lblProperties 
         AutoSize        =   -1  'True
         Caption         =   "大小:"
         Height          =   180
         Index           =   2
         Left            =   120
         TabIndex        =   4
         Top             =   1140
         Width           =   450
      End
      Begin VB.Label lblProperties 
         Caption         =   "路径:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   5010
      End
      Begin VB.Label lblProperties 
         AutoSize        =   -1  'True
         Caption         =   "名称:"
         Height          =   180
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   570
         Width           =   450
      End
   End
End
Attribute VB_Name = "frmProperties"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:38:26
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：frmProperties
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:38:26
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

'/* icon constants
Private Const MAX_PATH                As Integer = 260
Private Const ILD_TRANSPARENT               As Long = &H1
Private Const SHGFI_DISPLAYNAME             As Long = &H200
Private Const SHGFI_EXETYPE                 As Long = &H2000
Private Const SHGFI_SYSICONINDEX            As Long = &H4000
Private Const SHGFI_LARGEICON               As Long = &H0
Private Const SHGFI_SHELLICONSIZE           As Long = &H4
Private Const SHGFI_TYPENAME                As Long = &H400
Private Const BASIC_SHGFI_FLAGS             As Double = SHGFI_TYPENAME Or _
SHGFI_SHELLICONSIZE Or SHGFI_SYSICONINDEX Or SHGFI_DISPLAYNAME Or SHGFI_EXETYPE

Private Type SHFILEINFO
    hIcon                                As Long
    iIcon                                As Long
    dwAttributes                         As Long
    szDisplayName                        As String * MAX_PATH
    szTypeName                           As String * 80
End Type

Private ShInfo                                  As SHFILEINFO

Private Declare Function SHGetFileInfo Lib "shell32.dll" Alias "SHGetFileInfoA" (ByVal pszPath As String, _
                                                                                 ByVal dwFileAttributes As Long, _
                                                                                 psfi As SHFILEINFO, _
                                                                                 ByVal cbSizeFileInfo As Long, _
                                                                                 ByVal uFlags As Long) As Long

Private Declare Function ImageList_Draw Lib "comctl32.dll" (ByVal himl As Long, _
                                                            ByVal i As Long, _
                                                            ByVal hDCDest As Long, _
                                                            ByVal x As Long, _
                                                            ByVal y As Long, _
                                                            ByVal Flags As Long) As Long

Private Sub cmdExit_Click()
'/* exit

    Unload Me
    frmMain.SetFocus
    
End Sub

Public Sub File_Data(ByVal sPath As String, _
                     ByVal sSize As String)
'/* fetch file data

Dim lIcon   As Long

    '/* initiate class and interrogate file
    With New clsProperties
        .FileName = sPath
        lblProperties(0).Caption = "文件名: " & Mid$(sPath, InStrRev(sPath, Chr$(92)) + 1)
        lblProperties(1).Caption = "路径: " & sPath
        lblProperties(2).Caption = "大小: " & sSize
        If Len(.Comments) = 0 Then
            lblProperties(3).Caption = "描述: 不详"
        Else
            lblProperties(3).Caption = "描述: " & .Comments
        End If
        
        If Len(.ProductVersion) = 0 Then
            lblProperties(4).Caption = "版本: 不详"
        Else
            lblProperties(4).Caption = "版本: " & .ProductVersion
        End If
        
        If Len(.ProductName) = 0 Then
            lblProperties(5).Caption = "详情: 不详"
        Else
            lblProperties(5).Caption = "详情: " & .ProductName
        End If
    End With
    
    '/* get the icon associated with the file
    lIcon = SHGetFileInfo(sPath, 0&, ShInfo, Len(ShInfo), BASIC_SHGFI_FLAGS Or SHGFI_LARGEICON)
    If lIcon = 0 Then Exit Sub
    With Pic32
        Set .Picture = LoadPicture("")
        .AutoRedraw = True
        ImageList_Draw lIcon, ShInfo.iIcon, .hdc, 0, 0, ILD_TRANSPARENT
        .Refresh
    End With
    
End Sub

