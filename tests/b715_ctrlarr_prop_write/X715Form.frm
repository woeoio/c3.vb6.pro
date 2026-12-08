VERSION 5.00
Begin VB.Form X715Form
   Caption         =   "X715Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B715.B715NumUc ud
      Height          =   300
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   2400
   End
   Begin B715.B715NumUc solo
      Height          =   300
      Left            =   120
      Top             =   1500
      Width           =   2400
   End
   Begin VB.Label lbl
      Caption         =   "L"
      Height          =   255
      Index           =   0
      Left            =   120
      Top             =   600
      Width           =   1200
   End
End
Attribute VB_Name = "X715Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b715: 控件数组元素的**属性写入** ctrlArr(i).Prop = v。
' PhotoDemon 现场 (toolpanel_Eraser/Paintbrush/Pencil/Selections 共 13 处):
'   cmdFlyoutLock(0).Visible = False / cntrPopOut(0).Visible = True
' 其中 cntrPopOut 是 pdContainer **UC 控件数组**。旧发码落到普通赋值,
' 把读侧 getter 当左值:
'   vb6_GetControlVisible(vb6_CtrlArr_GetAt(&vb6_arr_cntrPopOut, 0)) = (-1);
' => cl C2106 '=': left operand must be l-value。
Public Sub RunTest()
    ud(0).SetVal 2.5
    Debug.Print "B715-A=" & ud(0).Describe()
    ' Me / 默认实例名 / 裸名三种限定的属性写入必须同一出口
    Me.lbl(0).Caption = "Q"
    Debug.Print "B715-B=" & Me.lbl(0).Caption
    X715Form.lbl(0).Caption = "R"
    Debug.Print "B715-C=" & X715Form.lbl(0).Caption
    lbl(0).Caption = "S"
    Debug.Print "B715-D=" & lbl(0).Caption
    ' UC 控件数组元素的 Visible 写 (PhotoDemon cntrPopOut / cmdFlyoutLock 形态)。
    ' 注: 窗体只 Load 未 Show, GetControlVisible 答的是真实窗口可见性, 恒 0,
    ' 故这里不断言 Visible 读值, 只钉"写入不再发成 getter 当左值"这一编译形态。
    Me.ud(0).Visible = False
    X715Form.ud(0).Visible = True
    ud(0).Visible = False
    Debug.Print "B715-E=" & ud(0).Describe()
End Sub