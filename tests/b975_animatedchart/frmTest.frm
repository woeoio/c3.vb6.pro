VERSION 5.00
Object = "*\AAnimatedChart.vbp"
Begin VB.Form frmTest 
   Caption         =   "动画特效图表示例源代码"
   ClientHeight    =   9315
   ClientLeft      =   60
   ClientTop       =   465
   ClientWidth     =   10575
   Icon            =   "frmTest.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9315
   ScaleWidth      =   10575
   StartUpPosition =   3  '窗口缺省
   Begin HamedAnimatedChart.AnimatedChart ActiveChart1 
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8115
      _ExtentX        =   14314
      _ExtentY        =   11774
      uTopMargin      =   750
      uBottomMargin   =   1125
      uLeftMargin     =   825
      uRightMargin    =   825
      uContentBorder  =   -1  'True
      uSelectable     =   -1  'True
      uHotTracking    =   -1  'True
      uSelectedColumn =   -1
      uChartTitle     =   "动画特效图表示例"
      uChartSubTitle  =   "http://mndsoft.com"
      uDisplayXAxis   =   -1  'True
      uDisplayYAxis   =   -1  'True
      uColorBars      =   -1  'True
      uIntersectMajor =   10
      uIntersectMinor =   2
      uMaxYValue      =   100
      uDisplayDescript=   -1  'True
      uXAxisLabel     =   "测试 X 轴标签"
      uYAxislabel     =   "测试 Y 轴标签"
      BackColor       =   -2147483643
      ForeColor       =   16777215
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：2008/07/16
'描    述：动画特效图表示例源代码
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
'

Private Sub Form_Load()
    Dim X As Integer, oChartItem As ChartItem
   
    Randomize
    
    ActiveChart1.IntersectMajor = 1000
    
    For X = 1 To 10
        oChartItem.ItemID = X
        oChartItem.SelectedDescription = "Bar " & X
        oChartItem.Value = CLng(Rnd * 2000)
        oChartItem.XAxisDescription = "Bar " & X
        ActiveChart1.AddItem oChartItem
            

    Next X


End Sub

Private Sub Form_Resize()
    
   ActiveChart1.Width = Me.ScaleWidth
   ActiveChart1.Height = Me.ScaleHeight
    
End Sub

Private Sub grd_Click()
    DoEvents
    ActiveChart1.SelectedColumn = grd.Row - 1
End Sub

