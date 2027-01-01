VERSION 5.00
Begin VB.Form frmMessage 
   Caption         =   "警告"
   ClientHeight    =   2265
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4755
   Icon            =   "frmMessage.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2265
   ScaleWidth      =   4755
   StartUpPosition =   1  '所有者中心
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      ForeColor       =   &H80000008&
      Height          =   2265
      Left            =   0
      ScaleHeight     =   2235
      ScaleWidth      =   4725
      TabIndex        =   0
      Top             =   0
      Width           =   4755
      Begin VB.CommandButton cmdChoice 
         Caption         =   "取消"
         Height          =   405
         Index           =   2
         Left            =   3180
         TabIndex        =   5
         Top             =   1530
         Width           =   1185
      End
      Begin VB.CommandButton cmdChoice 
         Caption         =   "否"
         Height          =   405
         Index           =   1
         Left            =   1740
         TabIndex        =   4
         Top             =   1515
         Width           =   1185
      End
      Begin VB.CommandButton cmdChoice 
         Caption         =   "是"
         Height          =   405
         Index           =   0
         Left            =   330
         TabIndex        =   3
         Top             =   1530
         Width           =   1185
      End
      Begin VB.Label lblHeader 
         BackStyle       =   0  'Transparent
         Caption         =   "Warning!"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   420
         TabIndex        =   2
         Top             =   180
         Width           =   3735
      End
      Begin VB.Label lblBody 
         BackStyle       =   0  'Transparent
         Caption         =   "Warning! "
         Height          =   915
         Left            =   420
         TabIndex        =   1
         Top             =   450
         Width           =   3825
      End
   End
End
Attribute VB_Name = "frmMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:38:21
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：frmMessage
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:38:21
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Private Sub cmdChoice_Click(Index As Integer)

    Select Case Index
    Case 0
        m_iChoice = 1
    Case 1
        m_iChoice = 2
    Case 2
        m_iChoice = 3
    End Select
    Unload Me

End Sub

