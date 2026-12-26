VERSION 5.00
Begin VB.Form windowFrameBuffer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "帧缓冲选项"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3495
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   433
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   233
   StartUpPosition =   1  '所有者中心
   Begin VB.CommandButton buttonCancel 
      Cancel          =   -1  'True
      Caption         =   "取消(&C)"
      Height          =   375
      Left            =   2280
      TabIndex        =   27
      Top             =   5880
      Width           =   975
   End
   Begin VB.CommandButton buttonOk 
      Caption         =   "确定(&O)"
      Default         =   -1  'True
      Height          =   375
      Left            =   1200
      TabIndex        =   26
      Top             =   5880
      Width           =   975
   End
   Begin VB.TextBox boxA 
      Height          =   285
      Left            =   2520
      MaxLength       =   8
      TabIndex        =   21
      ToolTipText     =   "Border Color (Alpha Component / Transparency)"
      Top             =   5280
      Width           =   735
   End
   Begin VB.TextBox boxB 
      Height          =   285
      Left            =   1320
      MaxLength       =   8
      TabIndex        =   20
      ToolTipText     =   "Border Color (Blue Component)"
      Top             =   5280
      Width           =   735
   End
   Begin VB.TextBox boxG 
      Height          =   285
      Left            =   2520
      MaxLength       =   8
      TabIndex        =   19
      ToolTipText     =   "Border Color (Green Component)"
      Top             =   4920
      Width           =   735
   End
   Begin VB.TextBox boxR 
      Height          =   285
      Left            =   1320
      MaxLength       =   8
      TabIndex        =   18
      ToolTipText     =   "Border Color (Red Component)"
      Top             =   4920
      Width           =   735
   End
   Begin VB.ComboBox listFilter 
      Height          =   300
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   15
      ToolTipText     =   "Pixel color interpolation mode"
      Top             =   3960
      Width           =   2175
   End
   Begin VB.ComboBox listV 
      Height          =   300
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   12
      ToolTipText     =   "Addressing mode along Y axis"
      Top             =   3000
      Width           =   1215
   End
   Begin VB.ComboBox listU 
      Height          =   300
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   10
      ToolTipText     =   "Addressing mode along X axis"
      Top             =   2520
      Width           =   1215
   End
   Begin VB.ComboBox listPixel 
      Height          =   300
      Left            =   1080
      Style           =   2  'Dropdown List
      TabIndex        =   7
      ToolTipText     =   "Pixel format"
      Top             =   1560
      Width           =   2175
   End
   Begin VB.TextBox boxHeight 
      Height          =   285
      Left            =   2640
      MaxLength       =   5
      TabIndex        =   4
      ToolTipText     =   "Image height"
      Top             =   600
      Width           =   615
   End
   Begin VB.TextBox boxWidth 
      Height          =   285
      Left            =   1080
      MaxLength       =   5
      TabIndex        =   2
      ToolTipText     =   "Image width"
      Top             =   600
      Width           =   615
   End
   Begin VB.Label infoA 
      AutoSize        =   -1  'True
      Caption         =   "A"
      Height          =   180
      Left            =   2280
      TabIndex        =   25
      Top             =   5280
      Width           =   90
   End
   Begin VB.Label infoB 
      AutoSize        =   -1  'True
      Caption         =   "B"
      Height          =   180
      Left            =   1080
      TabIndex        =   24
      Top             =   5280
      Width           =   90
   End
   Begin VB.Label infoG 
      AutoSize        =   -1  'True
      Caption         =   "G"
      Height          =   180
      Left            =   2280
      TabIndex        =   23
      Top             =   4920
      Width           =   90
   End
   Begin VB.Label infoR 
      AutoSize        =   -1  'True
      Caption         =   "R"
      Height          =   180
      Left            =   1080
      TabIndex        =   22
      Top             =   4920
      Width           =   90
   End
   Begin VB.Label infoBorder 
      AutoSize        =   -1  'True
      Caption         =   "边缘(&B):"
      Height          =   180
      Left            =   480
      TabIndex        =   17
      Top             =   4920
      Width           =   720
   End
   Begin VB.Label infoMisc 
      AutoSize        =   -1  'True
      Caption         =   "其他"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   240
      TabIndex        =   16
      Top             =   4560
      Width           =   390
   End
   Begin VB.Label infoFilter 
      AutoSize        =   -1  'True
      Caption         =   "滤镜(&F):"
      Height          =   180
      Left            =   480
      TabIndex        =   14
      Top             =   3960
      Width           =   720
   End
   Begin VB.Label infoFetching 
      AutoSize        =   -1  'True
      Caption         =   "采样"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   240
      TabIndex        =   13
      Top             =   3600
      Width           =   390
   End
   Begin VB.Label infoV 
      AutoSize        =   -1  'True
      Caption         =   "&V:"
      Height          =   180
      Left            =   480
      TabIndex        =   11
      Top             =   3000
      Width           =   180
   End
   Begin VB.Label infoU 
      AutoSize        =   -1  'True
      Caption         =   "&U:"
      Height          =   180
      Left            =   480
      TabIndex        =   9
      Top             =   2520
      Width           =   180
   End
   Begin VB.Label infoAddressing 
      AutoSize        =   -1  'True
      Caption         =   "寻址模式"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   240
      TabIndex        =   8
      Top             =   2160
      Width           =   780
   End
   Begin VB.Label infoPixel 
      AutoSize        =   -1  'True
      Caption         =   "像素(&P):"
      Height          =   180
      Left            =   480
      TabIndex        =   6
      Top             =   1560
      Width           =   720
   End
   Begin VB.Label infoData 
      AutoSize        =   -1  'True
      Caption         =   "存储数据"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   240
      TabIndex        =   5
      Top             =   1200
      Width           =   780
   End
   Begin VB.Label infoHeight 
      AutoSize        =   -1  'True
      Caption         =   "高(&H):"
      Height          =   180
      Left            =   2040
      TabIndex        =   3
      Top             =   600
      Width           =   540
   End
   Begin VB.Label infoWidth 
      AutoSize        =   -1  'True
      Caption         =   "宽(&W):"
      Height          =   180
      Left            =   480
      TabIndex        =   1
      Top             =   600
      Width           =   540
   End
   Begin VB.Label infoResolution 
      AutoSize        =   -1  'True
      Caption         =   "分辨率"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   585
   End
End
Attribute VB_Name = "windowFrameBuffer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-09-04 09:25:17
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：图形化关系图(节点关联处理)工具 Ver 0.6
'**模块描述：
'**模 块 名：windowNodeRemapChannels
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-09-04 09:25:17
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V0.1.70
'*************************************************************************
' require variable declaration
Option Explicit


' image dimensions
Public p_width As Long
Public p_height As Long

' pixel format
Public p_pixel As Long

' u, v addressing mode
Public p_u As Long
Public p_v As Long

' sampling filter
Public p_filter As Long

' border color
Public p_r As Single
Public p_g As Single
Public p_b As Single
Public p_a As Single


Public result As Long  ' accept or discard changes

Private freeze As Long ' freeze controls



'
' refresh all controls
'
Public Sub update()

  freeze = 1 ' lock them first

  ' image dimensions
  boxWidth.Text = p_width & vbNullString
  boxHeight.Text = p_height & vbNullString

  ' pixel format
  listPixel.ListIndex = clamp1i(p_pixel, 0, listPixel.ListCount - 1)

  ' u, v addressing mode
  listU.ListIndex = clamp1i(p_u, 0, listU.ListCount - 1)
  listV.ListIndex = clamp1i(p_v, 0, listV.ListCount - 1)

  ' sampling filter
  listFilter.ListIndex = clamp1i(p_filter, 0, listFilter.ListCount - 1)

  ' border color
  boxR.Text = format(p_r, "0.000") & vbNullString
  boxG.Text = format(p_g, "0.000") & vbNullString
  boxB.Text = format(p_b, "0.000") & vbNullString
  boxA.Text = format(p_a, "0.000") & vbNullString

  freeze = 0 ' unlock controls

End Sub



Private Sub boxA_Change()

  If (freeze <> 0) Then Exit Sub
  p_a = Val(boxA.Text)

End Sub



Private Sub boxB_Change()

  If (freeze <> 0) Then Exit Sub
  p_b = Val(boxB.Text)

End Sub



Private Sub boxG_Change()

  If (freeze <> 0) Then Exit Sub
  p_g = Val(boxG.Text)

End Sub



Private Sub boxHeight_Change()

  If (freeze <> 0) Then Exit Sub
  p_height = Val(boxHeight.Text)

End Sub



Private Sub boxR_Change()

  If (freeze <> 0) Then Exit Sub
  p_r = Val(boxR.Text)

End Sub



Private Sub boxWidth_Change()

  If (freeze <> 0) Then Exit Sub
  p_width = Val(boxWidth.Text)

End Sub



'
' discard changes
'
Private Sub buttonCancel_Click()

  result = 0
  Hide

End Sub



'
' accept changes
'
Private Sub buttonOk_Click()

  result = 1
  Hide

End Sub



'
' initialize controls
'
Private Sub Form_Load()

  freeze = 1 ' lock controls

  ' pixel format
  With listPixel
    .Clear
    .AddItem "RGBA: 32 Bit"
    .AddItem "RGBA: 128 Bit, FP"
  End With

  ' u addressing mode
  With listU
    .Clear
    .AddItem "Border"
    .AddItem "Clamp"
    .AddItem "Wrap"
    .AddItem "Mirror"
  End With

  ' v addressing mode
  With listV
    .Clear
    .AddItem "Border"
    .AddItem "Clamp"
    .AddItem "Wrap"
    .AddItem "Mirror"
  End With

  ' sampling filter
  With listFilter
    .Clear
    .AddItem "Nearest Neighbour"
    .AddItem "Bilinear"
  End With

  freeze = 0 ' unlock controls

End Sub



Private Sub listFilter_Click()

  If (freeze <> 0) Then Exit Sub
  p_filter = listFilter.ListIndex

End Sub



Private Sub listPixel_Click()

  If (freeze <> 0) Then Exit Sub
  p_pixel = listPixel.ListIndex

End Sub



Private Sub listU_Click()

  If (freeze <> 0) Then Exit Sub
  p_u = listU.ListIndex

End Sub



Private Sub listV_Click()

  If (freeze <> 0) Then Exit Sub
  p_v = listV.ListIndex

End Sub
