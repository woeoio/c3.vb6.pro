VERSION 5.00
Begin VB.Form X716Form
   Caption         =   "X716Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.Label lbl
      Caption         =   "L"
      Height          =   255
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "X716Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' b716: 窗体自身的内建方法, 经默认实例名 / Me 限定 + 带实参的调用。
' PhotoDemon MainWindow.frm:2165 `FormMain.Show vbModeless` 旧发码把 Show
' 当属性读 => COM GetProp "Show" => 运行期 438
' ([C3_HOST_438] site=GetProp name="Show" cls=VB6_Form_FormMain)。
' 零参那一路 (Refresh) 一直是好的 —— 带实参才落进 com_bind 的
' "取属性 + 默认成员下标" 那一档。

Public Sub Note(ByVal s As String)
    lbl.Caption = s
End Sub

Public Sub RunTest()
    Debug.Print "B716-A=start"
    X716Form.Show vbModeless
    Debug.Print "B716-B=shown"
    X716Form.Refresh
    Debug.Print "B716-C=refreshed"
    Me.Show vbModeless
    Debug.Print "B716-D=meshown"
    ' 用户自定义的窗体过程, 同样带实参
    X716Form.Note "N1"
    Debug.Print "B716-E=" & lbl.Caption
    Me.Note "N2"
    Debug.Print "B716-F=" & lbl.Caption
    ' 语言级方法 (已有专档, 不许回退)
    X716Form.ZOrder 0
    Debug.Print "B716-G=zorder"
    X716Form.Move 120, 450
    Debug.Print "B716-H=moved"
    ' 集合下标: Controls 是**属性**, 必须仍走取控件那一档
    ' (按名取 = PhotoDemon VB_Hacks.bas:239 `Ctl.Parent.Controls(Ctl.Name)` 那一形)
    Debug.Print "B716-I=" & X716Form.Controls("lbl").Caption
    Debug.Print "B716-J=" & Me.Controls("lbl").Caption
    X716Form.Hide
    Debug.Print "B716-K=hidden"
End Sub