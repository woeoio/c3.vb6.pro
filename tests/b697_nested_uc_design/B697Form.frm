VERSION 5.00
Begin VB.Form B697Form 
   Caption         =   "B697Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B697.B697Outer outer 
      Height          =   1500
      Left            =   120
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "B697Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 从窗体内部调 UC 是**直接类型化**调用（PD 的 layerpanel_Navigator.UpdateAgainstCurrentTheme
' 就是这个形态）；跨模块 `Form.uc.PublicMethod` 目前会落到 host 迟绑定 (#438)，与本刀无关。
Public Sub PutLeafValue(ByVal newValue As Long)
    outer.PutLeaf newValue
End Sub

Public Function LeafValue() As Long
    LeafValue = outer.LeafVal()
End Function
