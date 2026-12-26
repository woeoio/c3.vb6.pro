VERSION 5.00
Begin VB.Form windowNodeMixLayers 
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
   Begin VB.TextBox boxMax2 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   15
      ToolTipText     =   "Remap To"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox boxMin2 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   14
      ToolTipText     =   "Remap From"
      Top             =   2040
      Width           =   735
   End
   Begin VB.CheckBox checkCos2 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   12
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   2040
      Width           =   855
   End
   Begin VB.ComboBox listSource2 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   9
      ToolTipText     =   "Source Channel"
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox boxOpacity 
      Height          =   285
      Left            =   1440
      MaxLength       =   8
      TabIndex        =   7
      ToolTipText     =   "Source[1] Multiplier"
      Top             =   1080
      Width           =   735
   End
   Begin VB.ComboBox listBlendMode 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   5
      ToolTipText     =   "Blending Formula"
      Top             =   600
      Width           =   4455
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
   Begin VB.Label infoOptional 
      AutoSize        =   -1  'True
      Caption         =   "可选项"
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
      Top             =   1680
      Width           =   585
   End
   Begin VB.Label infoMax2 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   11
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoMin2 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   10
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoSocket2 
      AutoSize        =   -1  'True
      Caption         =   "不透明度:"
      Height          =   180
      Left            =   480
      TabIndex        =   8
      Top             =   2040
      Width           =   810
   End
   Begin VB.Label infoOpacity 
      AutoSize        =   -1  'True
      Caption         =   "不透明度:"
      Height          =   180
      Left            =   480
      TabIndex        =   6
      Top             =   1080
      Width           =   810
   End
   Begin VB.Label infoBlendMode 
      AutoSize        =   -1  'True
      Caption         =   "混合模式:"
      Height          =   180
      Left            =   480
      TabIndex        =   4
      Top             =   600
      Width           =   810
   End
   Begin VB.Label infoGeneral 
      AutoSize        =   -1  'True
      Caption         =   "常规"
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
      TabIndex        =   3
      Top             =   240
      Width           =   390
   End
   Begin VB.Label infoFrameBufferOptions 
      AutoSize        =   -1  'True
      Caption         =   "帧缓冲选项"
      BeginProperty Font 
         Name            =   "宋体"
         Size            =   9
         Charset         =   134
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   180
      Left            =   240
      TabIndex        =   0
      ToolTipText     =   "Click here for frame buffer configuration dialog"
      Top             =   2760
      Width           =   975
   End
End
Attribute VB_Name = "windowNodeMixLayers"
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


' formula
Public p_mode As Long

' opacity
Public p_opacity As Single

' optional socket 2
Public p_src2 As Long
Public p_min2 As Single
Public p_max2 As Single
Public p_cos2 As Long


Public result As Long  ' accept or discard changes

Private freeze As Long ' freeze controls



'
' refresh all controls
'
Public Sub update()

  freeze = 1 ' lock them first

  ' formula
  listBlendMode.ListIndex = clamp1i(p_mode, 0, listBlendMode.ListCount - 1)
  
  ' opacity
  boxOpacity.Text = format(p_opacity, "0.000") & vbNullString
  
  ' optional socket 2
  listSource2.ListIndex = clamp1i(p_src2, 0, listSource2.ListCount - 1)
  boxMin2.Text = format(p_min2, "0.000") & vbNullString
  boxMax2.Text = format(p_max2, "0.000") & vbNullString
  checkCos2.Value = p_cos2

  freeze = 0 ' unlock controls

End Sub



Private Sub boxMax2_Change()

  If (freeze <> 0) Then Exit Sub
  p_max2 = Val(boxMax2.Text)

End Sub



Private Sub boxMin2_Change()

  If (freeze <> 0) Then Exit Sub
  p_min2 = Val(boxMin2.Text)

End Sub



Private Sub boxOpacity_Change()

  If (freeze <> 0) Then Exit Sub
  p_opacity = Val(boxOpacity.Text)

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



Private Sub checkCos2_Click()

  If (freeze <> 0) Then Exit Sub
  p_cos2 = checkCos2.Value

End Sub



'
' initialize controls
'
Private Sub Form_Load()

  freeze = 1 ' lock controls

  ' blending mode
  With listBlendMode
    .Clear
    .AddItem "Normal:   Lerp(A, B, Op)"
    .AddItem "Alpha:    Lerp(A, B, B[a] * Op)"
    .AddItem "Add:      A + (B * Op)"
    .AddItem "Subtract: A - (B * Op)"
    .AddItem "Multiply: A * (B * Op)"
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

  freeze = 0 ' unlock controls

End Sub



'
' configure frame buffer
'
Private Sub infoFrameBufferOptions_Click()

  ' is assumed that 'selection' points to a vailid node element
  node(selection).kernel.buffer.show_options

End Sub



Private Sub listBlendMode_click()

  If (freeze <> 0) Then Exit Sub
  p_mode = listBlendMode.ListIndex

End Sub



Private Sub listSource2_Click()

  If (freeze <> 0) Then Exit Sub
  p_src2 = listSource2.ListIndex

End Sub
