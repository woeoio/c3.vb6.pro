VERSION 5.00
Begin VB.Form X705Form
   Caption         =   "X705Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B705.B705NumUc ud
      Height          =   300
      Index           =   0
      Left            =   120
      Top             =   120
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
Attribute VB_Name = "X705Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RunTest()
    ' 默认实例名限定的控件数组元素 (PhotoDemon: FormMain.MainCanvas(0).SetPositionAndSize)
    ' cgen 以前只认裸名 `ud(0)`; 写成 `X705Form.ud(0)` 时整条落进 COM 兜底,
    ' 对窗体 GetProp 问 "ud" ⇒ 438 (冒烟 48004847056 的最后一格)。
    X705Form.ud(0).SetVal 2.5
    Debug.Print "B705-A=" & X705Form.ud(0).Describe()
    Debug.Print "B705-B=" & CStr(X705Form.ud(0).Val)
    Debug.Print "B705-C=" & X705Form.lbl(0).Caption
    ' Me 限定与默认实例名等价
    Me.ud(0).SetVal 3.5
    Debug.Print "B705-D=" & Me.ud(0).Describe()
    Debug.Print "B705-E=" & Me.lbl(0).Caption
End Sub
