VERSION 5.00
Begin VB.Form windowRender 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "渲染"
   ClientHeight    =   1695
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5565
   ControlBox      =   0   'False
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   113
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   371
   StartUpPosition =   1  '所有者中心
   Begin VB.Timer tickRefresh 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   840
      Top             =   1080
   End
   Begin VB.Timer tickLauncher 
      Interval        =   100
      Left            =   240
      Top             =   1080
   End
   Begin VB.CommandButton buttonStop 
      Cancel          =   -1  'True
      Caption         =   "停止(&S)"
      Height          =   375
      Left            =   4080
      TabIndex        =   0
      Top             =   1080
      Width           =   1215
   End
   Begin VB.Label infoPercent 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0%"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000018&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   5055
   End
   Begin VB.Shape shapeForeground 
      BorderColor     =   &H80000015&
      FillColor       =   &H8000000D&
      FillStyle       =   0  'Solid
      Height          =   255
      Left            =   240
      Top             =   600
      Width           =   2415
   End
   Begin VB.Shape shapeBackground 
      BorderColor     =   &H80000015&
      FillColor       =   &H80000010&
      FillStyle       =   0  'Solid
      Height          =   255
      Left            =   240
      Top             =   600
      Width           =   5055
   End
   Begin VB.Label infoRendering 
      Caption         =   "正在渲染中..."
      Height          =   255
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   5055
   End
End
Attribute VB_Name = "windowRender"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-09-04 08:42:18
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：图形化关系图(节点关联处理)工具 Ver 0.6
'**模块描述：
'**模 块 名：windowRender
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-09-04 08:42:18
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V0.1.70
'*************************************************************************

Option Explicit
Option Base 0


' 任务信息

Public number As Long     ' 渲染选定节点 (0...+) 或指定 (-1)?

Public cancel As Long     ' 中止渲染处理(0 - 否, 1 - 是)?
Public progress As Single ' 当前节点进度(从 0 到 1 = 100%)

Private this As Long      ' 当前节点号
Private total As Long     ' 渲染的节点总数



'
' 中止渲染
'
Private Sub buttonStop_Click()

  buttonStop.Enabled = False
  cancel = 1

End Sub



'
' 开始
'
Private Sub Form_Load()

  ' 初始化变量
  cancel = 0
  progress = 0

  number = -1 '按照缺省处理所有节点
  total = nodes
  this = 1

  ' 进度条宽
  shapeForeground.width = 0

End Sub



'
' 运行渲染过程
'
Private Sub tickLauncher_Timer()

  ' 定时器
  tickLauncher.Enabled = False
  tickRefresh.Enabled = True

  ' 引用的节点
  Dim refs() As classFrameBuffer

  If number <> -1 Then

    total = 1 ' 仅处理单个节点
    With node(number)

      ' 显示信息
      infoRendering.Caption = "正在处理节点 #" & number & " [" & .kernel.get_title & "]..."
      DoEvents

      ' 建立依赖关系列表(无论是否有效)。
      build_dependencies number, refs(), 0

      ' 调用节点渲染器
      If .kernel.render(refs()) = 0 Then
        MsgBox "未能提供所有连接节点,并设置。", vbExclamation, "提醒"
      Else
        .thumb_valid = 0 ' 缩略图都不再有效
      End If

    End With

  Else ' 组成图的过程(默认)
    If total <> 0 Then

      ' 无效所有节点
      Dim i As Long: i = 0
      Do While (i < nodes)
        node(i).valid = 0
        i = i + 1
      Loop

      ' 循环渲染
      Do While (cancel = 0)

        Dim n As Long: n = 0 ' 在最后的节点迭代
        i = 0
        Do While (i < nodes)

          '
          If (cancel <> 0) Then Exit Do

          With node(i)
            If (.valid = 0) Then '根据需求退出循环

              If (build_dependencies(i, refs(), 1) <> 0) Then ' 需要可用的依赖关系列表

                ' 显示信息
                infoRendering.Caption = "正在处理节点 #" & i & " [" & .kernel.get_title & "]..."
                DoEvents

                ' 尝试处理节点
                If .kernel.render(refs()) <> 0 Then
                  .thumb_valid = 0 ' 缩略图都不再有效
                  .valid = 1       ' 处理和使能
                  n = n + 1        ' 一个或更多的节点关联
                  this = this + 1  ' 计数
                  progress = 0     '
                End If
              
              End If

            End If
          End With

          DoEvents

          i = i + 1
        Loop
        
        DoEvents
        If n = 0 Then Exit Do

      Loop

    End If
  End If

  number = -2  ' 渲染完成
  Erase refs() ' 清空

  ' 更新界面
  progress = 1
  this = total
  shapeForeground.width = shapeBackground.width
  infoPercent.Caption = "100%"
  infoRendering.Caption = "完毕."
  buttonStop.Enabled = False

End Sub



'
'  更新进度条
'
Private Sub tickRefresh_Timer()

  If total <> 0 Then

    ' 计算进度条的长度
    Dim f As Single
    f = (shapeBackground.width) / total
    f = f * (this - 1) + f * progress

    ' 更新进度条
    shapeForeground.width = Int(f)
    infoPercent = Int(100 / shapeBackground.width * shapeForeground.width) & "%"

  End If

  layout_draw windowWorkspace.imageDisplay ' 刷新图像

  ' 关闭窗口
  If (number = -2) Then Unload Me

End Sub



'
' 建立关系列表
'
Private Function build_dependencies(ByVal index As Long, ByRef list() As classFrameBuffer, ByVal valid As Long) As Long

  build_dependencies = 1 ' 默认成功
  With node(index)

    ' 构建关联
    Dim n As Long: n = .kernel.get_inputs
    If (n <> 0) Then

      ' 分配数组
      Erase list(): ReDim list(0 To n - 1) As classFrameBuffer

      ' bind processors
      Dim i As Long: i = 0
      Do While (i < n)

        Dim src As Long: src = .socket(i)

        If (src <> -1) Then ' input connected?

          ' validate socket
          If (valid <> 0) Then

            If (node(src).valid <> 0) Then ' source node has vaild output?
              Set list(i) = node(src).kernel.buffer ' yep, bind validated reference
            Else
              Set list(i) = Nothing        ' no, unusable reference
              build_dependencies = 0       ' failure, a connected socket did not receive vailid data
            End If

          Else
            Set list(i) = node(src).kernel.buffer   ' bind reference (no validation required)
          End If

        Else
          Set list(i) = Nothing            ' unconnected socket (still can succeed if it is an optional input)
        End If

        i = i + 1 ' next input socket
      Loop

    Else ' no dependencies

      Erase list(): ReDim list(0 To 0) As classFrameBuffer
      Set list(0) = Nothing

    End If

  End With

End Function
