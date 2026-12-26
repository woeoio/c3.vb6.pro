VERSION 5.00
Begin VB.Form windowNodeShiftHSL 
   BorderStyle     =   1  'Fixed Single
   Caption         =   " "
   ClientHeight    =   4215
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6135
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   281
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   409
   StartUpPosition =   1  '所有者中心
   Begin VB.CheckBox checkColorize 
      Caption         =   "彩色化"
      Height          =   255
      Left            =   960
      TabIndex        =   33
      ToolTipText     =   "Shift saturation, but do not scale it."
      Top             =   1080
      Width           =   975
   End
   Begin VB.ComboBox listSource3 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   29
      ToolTipText     =   "Source Channel"
      Top             =   3000
      Width           =   855
   End
   Begin VB.CheckBox checkCos3 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   28
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   3000
      Width           =   855
   End
   Begin VB.TextBox boxMin3 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   27
      ToolTipText     =   "Remap From"
      Top             =   3000
      Width           =   735
   End
   Begin VB.TextBox boxMax3 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   26
      ToolTipText     =   "Remap To"
      Top             =   3000
      Width           =   735
   End
   Begin VB.TextBox boxLightness 
      Height          =   285
      Left            =   5160
      MaxLength       =   8
      TabIndex        =   24
      ToolTipText     =   "Lightness shift"
      Top             =   600
      Width           =   735
   End
   Begin VB.ComboBox listSource1 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   19
      ToolTipText     =   "Source Channel"
      Top             =   2040
      Width           =   855
   End
   Begin VB.CheckBox checkCos1 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   18
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox boxMin1 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   17
      ToolTipText     =   "Remap From"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox boxMax1 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   16
      ToolTipText     =   "Remap To"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox boxHue 
      Height          =   285
      Left            =   960
      MaxLength       =   8
      TabIndex        =   15
      ToolTipText     =   "Hue shift"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxMax2 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   14
      ToolTipText     =   "Remap To"
      Top             =   2520
      Width           =   735
   End
   Begin VB.TextBox boxMin2 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   13
      ToolTipText     =   "Remap From"
      Top             =   2520
      Width           =   735
   End
   Begin VB.CheckBox checkCos2 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   11
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   2520
      Width           =   855
   End
   Begin VB.ComboBox listSource2 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   8
      ToolTipText     =   "Source Channel"
      Top             =   2520
      Width           =   855
   End
   Begin VB.TextBox boxSaturation 
      Height          =   285
      Left            =   3360
      MaxLength       =   8
      TabIndex        =   6
      ToolTipText     =   "Saturation shift / scale"
      Top             =   600
      Width           =   735
   End
   Begin VB.CommandButton buttonCancel 
      Cancel          =   -1  'True
      Caption         =   "取消(&C)"
      Height          =   375
      Left            =   4920
      TabIndex        =   2
      Top             =   3600
      Width           =   975
   End
   Begin VB.CommandButton buttonOk 
      Caption         =   "确定(&O)"
      Default         =   -1  'True
      Height          =   375
      Left            =   3840
      TabIndex        =   1
      Top             =   3600
      Width           =   975
   End
   Begin VB.Label infoSocket3 
      AutoSize        =   -1  'True
      Caption         =   "亮度:"
      Height          =   180
      Left            =   480
      TabIndex        =   32
      Top             =   3000
      Width           =   450
   End
   Begin VB.Label infoMin3 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   31
      Top             =   3000
      Width           =   270
   End
   Begin VB.Label infoMax3 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   30
      Top             =   3000
      Width           =   270
   End
   Begin VB.Label infoDeg 
      AutoSize        =   -1  'True
      Caption         =   "程度."
      Height          =   180
      Left            =   1800
      TabIndex        =   25
      Top             =   600
      Width           =   450
   End
   Begin VB.Label infoLightness 
      AutoSize        =   -1  'True
      Caption         =   "亮度:"
      Height          =   180
      Left            =   4320
      TabIndex        =   23
      Top             =   600
      Width           =   450
   End
   Begin VB.Label infoSocket1 
      AutoSize        =   -1  'True
      Caption         =   "色调:"
      Height          =   180
      Left            =   480
      TabIndex        =   22
      Top             =   2040
      Width           =   450
   End
   Begin VB.Label infoMin1 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   21
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoMax1 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   20
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoOptional 
      AutoSize        =   -1  'True
      Caption         =   "输入选项"
      Height          =   180
      Left            =   240
      TabIndex        =   12
      Top             =   1680
      Width           =   720
   End
   Begin VB.Label infoMax2 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   10
      Top             =   2520
      Width           =   270
   End
   Begin VB.Label infoMin2 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   9
      Top             =   2520
      Width           =   270
   End
   Begin VB.Label infoSocket2 
      AutoSize        =   -1  'True
      Caption         =   "饱和度:"
      Height          =   180
      Left            =   480
      TabIndex        =   7
      Top             =   2520
      Width           =   630
   End
   Begin VB.Label infoSaturation 
      AutoSize        =   -1  'True
      Caption         =   "饱和度:"
      Height          =   180
      Left            =   2400
      TabIndex        =   5
      Top             =   600
      Width           =   630
   End
   Begin VB.Label infoHue 
      AutoSize        =   -1  'True
      Caption         =   "色调:"
      Height          =   180
      Left            =   480
      TabIndex        =   4
      Top             =   600
      Width           =   450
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
      Left            =   240
      TabIndex        =   0
      ToolTipText     =   "Click here for frame buffer configuration dialog"
      Top             =   3720
      Width           =   900
   End
End
Attribute VB_Name = "windowNodeShiftHSL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-09-04 09:25:12
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：图形化关系图(节点关联处理)工具 Ver 0.6
'**模块描述：
'**模 块 名：windowNodeShiftHSL
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-09-04 09:25:12
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V0.1.70
'*************************************************************************

' require variable declaration
Option Explicit


' hsl
Public p_hue As Single
Public p_saturation As Single
Public p_lightness As Single

' colorize flag
Public p_colorize As Long

' optional socket 1
Public p_src1 As Long
Public p_min1 As Single
Public p_max1 As Single
Public p_cos1 As Long

' optional socket 2
Public p_src2 As Long
Public p_min2 As Single
Public p_max2 As Single
Public p_cos2 As Long

' optional socket 3
Public p_src3 As Long
Public p_min3 As Single
Public p_max3 As Single
Public p_cos3 As Long


Public result As Long  ' accept or discard changes

Private freeze As Long ' freeze controls



'
' refresh all controls
'
Public Sub update()

  freeze = 1 ' lock them first

  ' hsl
  boxHue.Text = format(p_hue, "0.000") & vbNullString
  boxSaturation.Text = format(p_saturation, "0.000") & vbNullString
  boxLightness.Text = format(p_lightness, "0.000") & vbNullString

  ' colorize flag
  checkColorize.Value = p_colorize
  
  ' optional socket 1
  listSource1.ListIndex = clamp1i(p_src1, 0, listSource1.ListCount - 1)
  boxMin1.Text = format(p_min1, "0.000") & vbNullString
  boxMax1.Text = format(p_max1, "0.000") & vbNullString
  checkCos1.Value = p_cos1

  ' optional socket 2
  listSource2.ListIndex = clamp1i(p_src2, 0, listSource2.ListCount - 1)
  boxMin2.Text = format(p_min2, "0.000") & vbNullString
  boxMax2.Text = format(p_max2, "0.000") & vbNullString
  checkCos2.Value = p_cos2

  ' optional socket 3
  listSource3.ListIndex = clamp1i(p_src3, 0, listSource3.ListCount - 1)
  boxMin3.Text = format(p_min3, "0.000") & vbNullString
  boxMax3.Text = format(p_max3, "0.000") & vbNullString
  checkCos3.Value = p_cos3

  freeze = 0 ' unlock controls

End Sub



Private Sub boxHue_Change()

  If (freeze <> 0) Then Exit Sub
  p_hue = Val(boxHue.Text)

End Sub



Private Sub boxLightness_Change()

  If (freeze <> 0) Then Exit Sub
  p_lightness = Val(boxLightness.Text)

End Sub



Private Sub boxMax1_Change()

  If (freeze <> 0) Then Exit Sub
  p_max1 = Val(boxMax1.Text)

End Sub



Private Sub boxMax2_Change()

  If (freeze <> 0) Then Exit Sub
  p_max2 = Val(boxMax2.Text)

End Sub



Private Sub boxMax3_Change()

  If (freeze <> 0) Then Exit Sub
  p_max3 = Val(boxMax3.Text)

End Sub



Private Sub boxMin1_Change()

  If (freeze <> 0) Then Exit Sub
  p_min1 = Val(boxMin1.Text)

End Sub



Private Sub boxMin2_Change()

  If (freeze <> 0) Then Exit Sub
  p_min2 = Val(boxMin2.Text)

End Sub



Private Sub boxMin3_Change()

  If (freeze <> 0) Then Exit Sub
  p_min3 = Val(boxMin3.Text)

End Sub



Private Sub boxSaturation_Change()

  If (freeze <> 0) Then Exit Sub
  p_saturation = Val(boxSaturation.Text)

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



Private Sub checkColorize_Click()

  If (freeze <> 0) Then Exit Sub
  p_colorize = checkColorize.Value

End Sub



Private Sub checkCos1_Click()

  If (freeze <> 0) Then Exit Sub
  p_cos1 = checkCos1.Value

End Sub



Private Sub checkCos2_Click()

  If (freeze <> 0) Then Exit Sub
  p_cos2 = checkCos2.Value

End Sub



Private Sub checkCos3_Click()

  If (freeze <> 0) Then Exit Sub
  p_cos3 = checkCos3.Value

End Sub


'
' initialize controls
'
Private Sub Form_Load()

  freeze = 1 ' lock controls

  ' source 1 selector
  With listSource1
    .Clear
    .AddItem "Lum"
    .AddItem "Avg"
    .AddItem "R"
    .AddItem "G"
    .AddItem "B"
    .AddItem "A"
    .AddItem "Max"
    .AddItem "Min"
  End With

  ' source 2 selector
  With listSource2
    .Clear
    .AddItem "Lum"
    .AddItem "Avg"
    .AddItem "R"
    .AddItem "G"
    .AddItem "B"
    .AddItem "A"
    .AddItem "Max"
    .AddItem "Min"
  End With

  ' source 3 selector
  With listSource3
    .Clear
    .AddItem "Lum"
    .AddItem "Avg"
    .AddItem "R"
    .AddItem "G"
    .AddItem "B"
    .AddItem "A"
    .AddItem "Max"
    .AddItem "Min"
  End With

  freeze = 0 ' unlock controls

End Sub



'
' configure frame buffer
'
Private Sub infoFrameBufferOptions_Click()

  ' is assumed that 'selection' points to a vailid node element
  node(selection).kernel.buffer.show_options

End Sub



Private Sub listSource1_Click()

  If (freeze <> 0) Then Exit Sub
  p_src1 = listSource1.ListIndex

End Sub



Private Sub listSource2_Click()

  If (freeze <> 0) Then Exit Sub
  p_src2 = listSource2.ListIndex

End Sub



Private Sub listSource3_Click()

  If (freeze <> 0) Then Exit Sub
  p_src3 = listSource3.ListIndex

End Sub

