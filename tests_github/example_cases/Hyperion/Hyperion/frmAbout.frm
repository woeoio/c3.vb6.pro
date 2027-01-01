VERSION 5.00
Begin VB.Form frmAbout 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "关于"
   ClientHeight    =   3270
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAbout.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3270
   ScaleWidth      =   4680
   StartUpPosition =   2  '屏幕中心
   Begin VB.TextBox txtAbout 
      Height          =   2415
      Left            =   150
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   150
      Width           =   4365
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "关闭"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   3330
      TabIndex        =   0
      Top             =   2700
      Width           =   1185
   End
   Begin VB.Label lblLink 
      AutoSize        =   -1  'True
      Caption         =   "访问 枕善居VB及.NET博客 获取更多信息.."
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   8.25
         Charset         =   134
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   165
      Left            =   150
      TabIndex        =   2
      Top             =   2880
      Width           =   3210
   End
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:36:58
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：frmAbout
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:36:58
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************

Option Explicit

'*~ the subliminal thought of the day is  ~*

Private Sub cmdExit_Click()
    Unload Me
End Sub

Private Sub Form_Load()


    txtAbout.Text = "一款开源的桌面搜索引擎源代码，技术特色包括快速搜索文件（作者称经常会少于1秒），支持音乐/文档/图片筛选过滤，" & _
    "文件类型筛选过滤，文件访问和文件大小筛选等。源代码包括了一个加速技术及有关函数，以及闪速注册表读取类。" & _
    "源代码中包含使用CopyMemory API函数构建的二进制文件转储功能，从内存获取对象集合，使用WMI脚本对象，" & _
    "多线程以及其他的技术，总之是一款不错的源代码，对希望编写桌面搜索引擎的网友可以提供借鉴。" & vbCrLf & "首先把 Engine目录下的prjEngine.vbp编译为HyperEngine.dll, " & _
    "然后再运行Hyperion目录下的Hyperion.vbp，在工程中引用刚才的dll即可?或者直接打开目录下的 Hyperion.vbg工程?"
End Sub

Private Sub lblLink_Click()

    ShellExecute Me.hwnd, "open", "http://www.mndsoft.com", "", "", 1
    
End Sub
