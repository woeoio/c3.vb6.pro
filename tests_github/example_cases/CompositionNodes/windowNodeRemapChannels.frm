VERSION 5.00
Begin VB.Form windowNodeRemapChannels 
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
   Begin VB.TextBox boxMax0 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   38
      ToolTipText     =   "Remap To"
      Top             =   1560
      Width           =   735
   End
   Begin VB.TextBox boxMin0 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   37
      ToolTipText     =   "Remap From"
      Top             =   1560
      Width           =   735
   End
   Begin VB.CheckBox checkCos0 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   36
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   1560
      Width           =   855
   End
   Begin VB.ComboBox listSource0 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   35
      ToolTipText     =   "Source Channel"
      Top             =   1560
      Width           =   855
   End
   Begin VB.TextBox boxR 
      Height          =   285
      Left            =   1560
      MaxLength       =   8
      TabIndex        =   29
      ToolTipText     =   "Fill Color (Red Component)"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxG 
      Height          =   285
      Left            =   2760
      MaxLength       =   8
      TabIndex        =   28
      ToolTipText     =   "Fill Color (Green Component)"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxB 
      Height          =   285
      Left            =   3960
      MaxLength       =   8
      TabIndex        =   27
      ToolTipText     =   "Fill Color (Blue Component)"
      Top             =   600
      Width           =   735
   End
   Begin VB.TextBox boxA 
      Height          =   285
      Left            =   5160
      MaxLength       =   8
      TabIndex        =   26
      ToolTipText     =   "Fill Color (Alpha Component / Transparency)"
      Top             =   600
      Width           =   735
   End
   Begin VB.ComboBox listSource3 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   22
      ToolTipText     =   "Source Channel"
      Top             =   3000
      Width           =   855
   End
   Begin VB.CheckBox checkCos3 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   21
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   3000
      Width           =   855
   End
   Begin VB.TextBox boxMin3 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   20
      ToolTipText     =   "Remap From"
      Top             =   3000
      Width           =   735
   End
   Begin VB.TextBox boxMax3 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   19
      ToolTipText     =   "Remap To"
      Top             =   3000
      Width           =   735
   End
   Begin VB.ComboBox listSource1 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   15
      ToolTipText     =   "Source Channel"
      Top             =   2040
      Width           =   855
   End
   Begin VB.CheckBox checkCos1 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   14
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox boxMin1 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   13
      ToolTipText     =   "Remap From"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox boxMax1 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   12
      ToolTipText     =   "Remap To"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox boxMax2 
      Height          =   285
      Left            =   4200
      MaxLength       =   8
      TabIndex        =   11
      ToolTipText     =   "Remap To"
      Top             =   2520
      Width           =   735
   End
   Begin VB.TextBox boxMin2 
      Height          =   285
      Left            =   2880
      MaxLength       =   8
      TabIndex        =   10
      ToolTipText     =   "Remap From"
      Top             =   2520
      Width           =   735
   End
   Begin VB.CheckBox checkCos2 
      Caption         =   "平滑"
      Height          =   255
      Left            =   5160
      TabIndex        =   8
      ToolTipText     =   "Smooth Cosine Interpolation"
      Top             =   2520
      Width           =   855
   End
   Begin VB.ComboBox listSource2 
      Height          =   300
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   5
      ToolTipText     =   "Source Channel"
      Top             =   2520
      Width           =   855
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
   Begin VB.Label infoMax0 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   41
      Top             =   1560
      Width           =   270
   End
   Begin VB.Label infoMin0 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   40
      Top             =   1560
      Width           =   270
   End
   Begin VB.Label infoSocket0 
      AutoSize        =   -1  'True
      Caption         =   "红:"
      Height          =   180
      Left            =   480
      TabIndex        =   39
      Top             =   1560
      Width           =   270
   End
   Begin VB.Label infoDefault 
      AutoSize        =   -1  'True
      Caption         =   "缺省:"
      Height          =   180
      Left            =   480
      TabIndex        =   34
      Top             =   600
      Width           =   450
   End
   Begin VB.Label infoR 
      AutoSize        =   -1  'True
      Caption         =   "R"
      Height          =   180
      Left            =   1320
      TabIndex        =   33
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoG 
      AutoSize        =   -1  'True
      Caption         =   "G"
      Height          =   180
      Left            =   2520
      TabIndex        =   32
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoB 
      AutoSize        =   -1  'True
      Caption         =   "B"
      Height          =   180
      Left            =   3720
      TabIndex        =   31
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoA 
      AutoSize        =   -1  'True
      Caption         =   "A"
      Height          =   180
      Left            =   4920
      TabIndex        =   30
      Top             =   600
      Width           =   90
   End
   Begin VB.Label infoSocket3 
      AutoSize        =   -1  'True
      Caption         =   "透明度:"
      Height          =   180
      Left            =   480
      TabIndex        =   25
      Top             =   3000
      Width           =   630
   End
   Begin VB.Label infoMin3 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   24
      Top             =   3000
      Width           =   270
   End
   Begin VB.Label infoMax3 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   23
      Top             =   3000
      Width           =   270
   End
   Begin VB.Label infoSocket1 
      AutoSize        =   -1  'True
      Caption         =   "绿:"
      Height          =   180
      Left            =   480
      TabIndex        =   18
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoMin1 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   17
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoMax1 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   16
      Top             =   2040
      Width           =   270
   End
   Begin VB.Label infoOptional 
      AutoSize        =   -1  'True
      Caption         =   "输入选项"
      Height          =   180
      Left            =   240
      TabIndex        =   9
      Top             =   1200
      Width           =   720
   End
   Begin VB.Label infoMax2 
      AutoSize        =   -1  'True
      Caption         =   "大:"
      Height          =   180
      Left            =   3720
      TabIndex        =   7
      Top             =   2520
      Width           =   270
   End
   Begin VB.Label infoMin2 
      AutoSize        =   -1  'True
      Caption         =   "小:"
      Height          =   180
      Left            =   2520
      TabIndex        =   6
      Top             =   2520
      Width           =   270
   End
   Begin VB.Label infoSocket2 
      AutoSize        =   -1  'True
      Caption         =   "蓝:"
      Height          =   180
      Left            =   480
      TabIndex        =   4
      Top             =   2520
      Width           =   270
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
Attribute VB_Name = "windowNodeRemapChannels"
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


' default color
Public p_r As Single
Public p_g As Single
Public p_b As Single
Public p_a As Single

' optional socket 0
Public p_src0 As Long
Public p_min0 As Single
Public p_max0 As Single
Public p_cos0 As Long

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


  ' default color
  boxR.Text = format(p_r, "0.000") & vbNullString
  boxG.Text = format(p_g, "0.000") & vbNullString
  boxB.Text = format(p_b, "0.000") & vbNullString
  boxA.Text = format(p_a, "0.000") & vbNullString
  
  ' optional socket 0
  listSource0.ListIndex = clamp1i(p_src0, 0, listSource1.ListCount - 1)
  boxMin0.Text = format(p_min0, "0.000") & vbNullString
  boxMax0.Text = format(p_max0, "0.000") & vbNullString
  checkCos0.Value = p_cos0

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



Private Sub boxR_Change()

  If (freeze <> 0) Then Exit Sub
  p_r = Val(boxR.Text)

End Sub



Private Sub boxMax0_Change()

  If (freeze <> 0) Then Exit Sub
  p_max0 = Val(boxMax0.Text)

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



Private Sub boxMin0_Change()

  If (freeze <> 0) Then Exit Sub
  p_min0 = Val(boxMin0.Text)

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



Private Sub checkCos0_Click()

  If (freeze <> 0) Then Exit Sub
  p_cos0 = checkCos0.Value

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

  ' source 0 selector
  With listSource0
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



Private Sub listSource0_Click()

  If (freeze <> 0) Then Exit Sub
  p_src0 = listSource0.ListIndex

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

