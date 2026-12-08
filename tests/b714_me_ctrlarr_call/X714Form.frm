VERSION 5.00
Begin VB.Form X714Form
   Caption         =   "X714Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B714.B714DropUc dd
      Height          =   300
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   2400
   End
   Begin B714.B714OtherUc other
      Height          =   300
      Left            =   120
      Top             =   900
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
Attribute VB_Name = "X714Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b714: Me / 默认实例名限定的控件数组元素**方法调用**必须用所属类的形参表。
'   b705 只打通了读侧发码出口; inferCallReceiverClassForParams 仍只认裸名
'   控件数组 (callee 是 IdentifierExpr), `Me.dd(0).AddItem` 的 callee 是
'   MemberAccessExpr ⇒ 推断不出宿主类 ⇒ tryAdoptReceiverClassParams 失败
'   ⇒ 落 class-unaware lookupModule 兜底, 命中同名少参的 B714OtherUc.AddItem
'   ⇒ 实参被按错误形参表裁剪。
'   PhotoDemon 现场: toolpanel_Crop.c 的 Me.ddPreset(idxDropdown).AddItem
'   生成 11 实参 (应 9), _has_ 序列错位 ⇒ cl C2197 / C2198。
'   注: B714OtherUc 在 .vbp 中**排在前面**, 兜底才会错选它。
Public Sub RunTest()
    X714Form.dd(0).AddItem "y", 2, False, 99
    Debug.Print "B714-A=" & X714Form.dd(0).Describe()
    Debug.Print "B714-B=" & CStr(X714Form.dd(0).Val)
    Debug.Print "B714-C=" & X714Form.lbl(0).Caption
    ' Me 限定与默认实例名等价; 省略尾部 Optional 走 _has_ 补默认值
    Me.dd(0).AddItem "x", -1, True
    Debug.Print "B714-D=" & Me.dd(0).Describe()
    Debug.Print "B714-E=" & Me.lbl(0).Caption
    ' 裸名形态是对照组, 修复前后都正确
    dd(0).AddItem "z", 3
    Debug.Print "B714-F=" & dd(0).Describe()
End Sub