VERSION 5.00
Begin VB.Form windowNodeImageTransform 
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
   Begin VB.TextBox boxPanX 
      Height          =   285
      Left            =   1320
      MaxLength       =   7
      TabIndex        =   10
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox boxPanY 
      Height          =   285
      Left            =   3000
      MaxLength       =   7
      TabIndex        =   9
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox boxScaleX 
      Height          =   285
      Left            =   1320
      MaxLength       =   7
      TabIndex        =   8
      Top             =   1080
      Width           =   855
   End
   Begin VB.TextBox boxScaleY 
      Height          =   285
      Left            =   3000
      MaxLength       =   7
      TabIndex        =   7
      Top             =   1080
      Width           =   855
   End
   Begin VB.TextBox boxRotate 
      Height          =   285
      Left            =   1320
      MaxLength       =   7
      TabIndex        =   6
      Top             =   1560
      Width           =   855
   End
   Begin VB.CheckBox checkH 
      Caption         =   "水平"
      Height          =   255
      Left            =   1320
      TabIndex        =   5
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CheckBox checkV 
      Caption         =   "垂直"
      Height          =   255
      Left            =   3000
      TabIndex        =   4
      Top             =   2040
      Width           =   855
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
   Begin VB.Label infoPan 
      AutoSize        =   -1  'True
      Caption         =   "Pan:"
      Height          =   180
      Left            =   480
      TabIndex        =   23
      Top             =   600
      Width           =   360
   End
   Begin VB.Label infoPanX 
      AutoSize        =   -1  'True
      Caption         =   "X:"
      Height          =   180
      Left            =   1080
      TabIndex        =   22
      Top             =   600
      Width           =   180
   End
   Begin VB.Label infoPanY 
      AutoSize        =   -1  'True
      Caption         =   "Y:"
      Height          =   180
      Left            =   2760
      TabIndex        =   21
      Top             =   600
      Width           =   180
   End
   Begin VB.Label infoPx2 
      AutoSize        =   -1  'True
      Caption         =   "px."
      Height          =   180
      Left            =   2280
      TabIndex        =   20
      Top             =   600
      Width           =   270
   End
   Begin VB.Label infoPx3 
      AutoSize        =   -1  'True
      Caption         =   "px."
      Height          =   180
      Left            =   3960
      TabIndex        =   19
      Top             =   600
      Width           =   270
   End
   Begin VB.Label infoScale 
      AutoSize        =   -1  'True
      Caption         =   "比例:"
      Height          =   180
      Left            =   480
      TabIndex        =   18
      Top             =   1080
      Width           =   450
   End
   Begin VB.Label infoScaleX 
      AutoSize        =   -1  'True
      Caption         =   "X:"
      Height          =   180
      Left            =   1080
      TabIndex        =   17
      Top             =   1080
      Width           =   180
   End
   Begin VB.Label infoScaleY 
      AutoSize        =   -1  'True
      Caption         =   "Y:"
      Height          =   180
      Left            =   2760
      TabIndex        =   16
      Top             =   1080
      Width           =   180
   End
   Begin VB.Label infoRotate 
      AutoSize        =   -1  'True
      Caption         =   "旋转:"
      Height          =   180
      Left            =   480
      TabIndex        =   15
      Top             =   1560
      Width           =   450
   End
   Begin VB.Label infoDeg 
      AutoSize        =   -1  'True
      Caption         =   "角度."
      Height          =   180
      Left            =   2280
      TabIndex        =   14
      Top             =   1560
      Width           =   450
   End
   Begin VB.Label infoP0 
      AutoSize        =   -1  'True
      Caption         =   "%"
      Height          =   180
      Left            =   2280
      TabIndex        =   13
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoP1 
      AutoSize        =   -1  'True
      Caption         =   "%"
      Height          =   180
      Left            =   3960
      TabIndex        =   12
      Top             =   1080
      Width           =   90
   End
   Begin VB.Label infoFlip 
      AutoSize        =   -1  'True
      Caption         =   "翻转:"
      Height          =   180
      Left            =   480
      TabIndex        =   11
      Top             =   2040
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
      ForeColor       =   &H00FF0000&
      Height          =   180
      Left            =   240
      TabIndex        =   0
      ToolTipText     =   "Click here for frame buffer configuration dialog"
      Top             =   2760
      Width           =   900
   End
End
Attribute VB_Name = "windowNodeImageTransform"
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


' rotation, pan, zoom and flip flags
Public p_rotate As Single
Public p_scale_x As Single
Public p_scale_y As Single
Public p_pan_x As Single
Public p_pan_y As Single
Public p_flip_h As Long
Public p_flip_v As Long


Public result As Long  ' accept or discard changes

Private freeze As Long ' freeze controls



'
' refresh all controls
'
Public Sub update()

  freeze = 1 ' lock them first

  ' rotation, pan, zoom and flip flags
  boxPanX.Text = p_pan_x & vbNullString
  boxPanY.Text = p_pan_y & vbNullString
  boxScaleX.Text = format(p_scale_x * 100, "0.00") & vbNullString
  boxScaleY.Text = format(p_scale_y * 100, "0.00") & vbNullString
  boxRotate.Text = format(p_rotate, "0.00") & vbNullString
  checkH.Value = p_flip_h
  checkV.Value = p_flip_v

  freeze = 0 ' unlock controls

End Sub



Private Sub boxPanX_Change()

  If freeze <> 0 Then Exit Sub
  p_pan_x = Val(boxPanX.Text)

End Sub



Private Sub boxPanY_Change()

  If freeze <> 0 Then Exit Sub
  p_pan_y = Val(boxPanY.Text)

End Sub



Private Sub boxRotate_Change()

  If freeze <> 0 Then Exit Sub
  p_rotate = Val(boxRotate.Text)

End Sub



Private Sub boxScaleX_Change()

  If freeze <> 0 Then Exit Sub
  p_scale_x = Val(boxScaleX.Text) / 100

End Sub



Private Sub boxScaleY_Change()

  If freeze <> 0 Then Exit Sub
  p_scale_y = Val(boxScaleY.Text) / 100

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



Private Sub checkH_Click()

  If freeze <> 0 Then Exit Sub
  p_flip_h = checkH.Value

End Sub



Private Sub checkV_Click()

  If freeze <> 0 Then Exit Sub
  p_flip_v = checkV.Value

End Sub



'
' configure frame buffer
'
Private Sub infoFrameBufferOptions_Click()

  ' is assumed that 'selection' points to a vailid node element
  node(selection).kernel.buffer.show_options

End Sub
