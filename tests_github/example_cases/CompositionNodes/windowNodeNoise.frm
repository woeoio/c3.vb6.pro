VERSION 5.00
Begin VB.Form windowNodeNoise 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " "
   ClientHeight    =   3255
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6135
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   217
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   409
   StartUpPosition =   1  '所有者中心
   Begin VB.TextBox boxSeed 
      Height          =   285
      Left            =   1560
      MaxLength       =   9
      TabIndex        =   24
      ToolTipText     =   "Random Seed"
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CheckBox checkUniform 
      Caption         =   "均匀分布(&U)"
      Height          =   255
      Left            =   1560
      TabIndex        =   22
      ToolTipText     =   "Greyscale Mode"
      Top             =   1560
      Width           =   1545
   End
   Begin VB.TextBox boxR2 
      Height          =   285
      Left            =   1560
      MaxLength       =   8
      TabIndex        =   16
      ToolTipText     =   "Red Component"
      Top             =   1080
      Width           =   735
   End
   Begin VB.TextBox boxG2 
      Height          =   285
      Left            =   2760
      MaxLength       =   8
      TabIndex        =   15
      ToolTipText     =   "Green Component"
      Top             =   1080
      Width           =   735
   End
   Begin VB.TextBox boxB2 
      Height          =   285
      Left            =   3960
      MaxLength       =   8
      TabIndex        =   14
      ToolTipText     =   "Blue Component"
      Top             =   1080
      Width           =   735
   End
   Begin VB.TextBox boxA2 
      Height          =   285
      Left            =   5160
      MaxLength       =   8
      TabIndex        =   13
      ToolTipText     =   "Alpha Component / Transparency"
      Top             =   1080
      Width           =   735
   End
   Begin VB.TextBox boxA1 
      Height          =   285
      Left            =   5160
      MaxLength       =   8
      TabIndex        =   12
      ToolTipText     =   "Alpha Component / Transparency"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxB1 
      Height          =   285
      Left            =   3960
      MaxLength       =   8
      TabIndex        =   10
      ToolTipText     =   "Blue Component"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxG1 
      Height          =   285
      Left            =   2760
      MaxLength       =   8
      TabIndex        =   8
      ToolTipText     =   "Green Component"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxR1 
      Height          =   285
      Left            =   1560
      MaxLength       =   8
      TabIndex        =   6
      ToolTipText     =   "Red Component"
      Top             =   600
      Width           =   735
   End
   Begin VB.CommandButton buttonCancel 
      Cancel          =   -1  'True
      Caption         =   "取消(&C)"
      Height          =   375
      Left            =   4920
      TabIndex        =   2
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton buttonOk 
      Caption         =   "确定(&O)"
      Default         =   -1  'True
      Height          =   375
      Left            =   3840
      TabIndex        =   1
      Top             =   2640
      Width           =   975
   End
   Begin VB.Label infoSeed 
      AutoSize        =   -1  'True
      Caption         =   "基数:"
      Height          =   180
      Left            =   480
      TabIndex        =   23
      Top             =   2040
      Width           =   450
   End
   Begin VB.Label infoMax 
      AutoSize        =   -1  'True
      Caption         =   "最大颜色:"
      Height          =   180
      Left            =   480
      TabIndex        =   21
      Top             =   1080
      Width           =   810
   End
   Begin VB.Label infoR2 
      AutoSize        =   -1  'True
      Caption         =   "R"
      Height          =   180
      Left            =   1320
      TabIndex        =   20
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoG2 
      AutoSize        =   -1  'True
      Caption         =   "G"
      Height          =   180
      Left            =   2520
      TabIndex        =   19
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoB2 
      AutoSize        =   -1  'True
      Caption         =   "B"
      Height          =   180
      Left            =   3720
      TabIndex        =   18
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoA2 
      AutoSize        =   -1  'True
      Caption         =   "A"
      Height          =   180
      Left            =   4920
      TabIndex        =   17
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoA1 
      AutoSize        =   -1  'True
      Caption         =   "A"
      Height          =   180
      Left            =   4920
      TabIndex        =   11
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoB1 
      AutoSize        =   -1  'True
      Caption         =   "B"
      Height          =   180
      Left            =   3720
      TabIndex        =   9
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoG1 
      AutoSize        =   -1  'True
      Caption         =   "G"
      Height          =   180
      Left            =   2520
      TabIndex        =   7
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoR1 
      AutoSize        =   -1  'True
      Caption         =   "R"
      Height          =   180
      Left            =   1320
      TabIndex        =   5
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoMin 
      AutoSize        =   -1  'True
      Caption         =   "最少颜色:"
      Height          =   180
      Left            =   480
      TabIndex        =   4
      Top             =   600
      Width           =   810
   End
   Begin VB.Label infoGeneral 
      AutoSize        =   -1  'True
      Caption         =   "常规"
      Height          =   180
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   360
   End
   Begin VB.Label infoFrameBufferOptions 
      AutoSize        =   -1  'True
      Caption         =   "帧缓冲选项"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   400
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   180
      Left            =   255
      TabIndex        =   0
      ToolTipText     =   "Click here for frame buffer configuration dialog"
      Top             =   2760
      Width           =   900
   End
End
Attribute VB_Name = "windowNodeNoise"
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


' color range
Public p_r1 As Single
Public p_g1 As Single
Public p_b1 As Single
Public p_a1 As Single
Public p_r2 As Single
Public p_g2 As Single
Public p_b2 As Single
Public p_a2 As Single

' color mode
Public p_uniform As Long

' base
Public p_seed As Long


Public result As Long  ' accept or discard changes

Private freeze As Long ' freeze controls



'
' refresh all controls
'
Public Sub update()

  freeze = 1 ' lock them first

  ' color range
  boxR1.Text = format(p_r1, "0.000") & vbNullString
  boxG1.Text = format(p_g1, "0.000") & vbNullString
  boxB1.Text = format(p_b1, "0.000") & vbNullString
  boxA1.Text = format(p_a1, "0.000") & vbNullString
  boxR2.Text = format(p_r2, "0.000") & vbNullString
  boxG2.Text = format(p_g2, "0.000") & vbNullString
  boxB2.Text = format(p_b2, "0.000") & vbNullString
  boxA2.Text = format(p_a2, "0.000") & vbNullString

  ' color mode
  checkUniform.Value = p_uniform

  ' base
  boxSeed.Text = p_seed & vbNullString

  freeze = 0 ' unlock controls

End Sub



Private Sub boxA1_Change()

  If (freeze <> 0) Then Exit Sub
  p_a1 = Val(boxA1.Text)

End Sub



Private Sub boxB1_Change()

  If (freeze <> 0) Then Exit Sub
  p_b1 = Val(boxB1.Text)

End Sub



Private Sub boxG1_Change()

  If (freeze <> 0) Then Exit Sub
  p_g1 = Val(boxG1.Text)

End Sub



Private Sub boxR1_Change()

  If (freeze <> 0) Then Exit Sub
  p_r1 = Val(boxR1.Text)

End Sub



Private Sub boxA2_Change()

  If (freeze <> 0) Then Exit Sub
  p_a2 = Val(boxA2.Text)

End Sub



Private Sub boxB2_Change()

  If (freeze <> 0) Then Exit Sub
  p_b2 = Val(boxB2.Text)

End Sub



Private Sub boxG2_Change()

  If (freeze <> 0) Then Exit Sub
  p_g2 = Val(boxG2.Text)

End Sub



Private Sub boxR2_Change()

  If (freeze <> 0) Then Exit Sub
  p_r2 = Val(boxR2.Text)

End Sub



Private Sub boxSeed_Change()

  If (freeze <> 0) Then Exit Sub
  p_seed = Val(boxSeed.Text)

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



Private Sub checkUniform_Click()

  If (freeze <> 0) Then Exit Sub
  p_uniform = checkUniform.Value

End Sub



'
' configure frame buffer
'
Private Sub infoFrameBufferOptions_Click()

  ' is assumed that 'selection' points to a vailid node element
  node(selection).kernel.buffer.show_options

End Sub
