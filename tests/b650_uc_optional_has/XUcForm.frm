VERSION 5.00
Begin VB.Form XUcForm 
   Caption         =   "XUcForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B650.B650Uc ucOpt 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "XUcForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    ' 带实参但缺 `_has_ignoreTimer` 尾标记 ⇒ 定义侧 3 参 / 调用点 2 参 ⇒ C2198。
    Debug.Print "UC=" & ucOpt.CheckIt()
End Sub
