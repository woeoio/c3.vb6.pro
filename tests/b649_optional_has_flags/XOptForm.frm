VERSION 5.00
Begin VB.Form XOptForm 
   Caption         =   "XOptForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "XOptForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 同名、零参的本地过程 —— 与 PhotoDemon MainWindow.frm 的
' `Public Sub UpdateAgainstCurrentTheme()` 同形。它让 calleeParams 的
' 裸名查找先命中本模块那一枚，而发码名仍是带模块限定的 vb6_Menus_…
Public Sub OptCallee()
    Debug.Print "local"
End Sub

Private Sub Form_Load()
    B649Use.OptCallee
End Sub
