VERSION 5.00
Begin VB.Form XAbsForm 
   Caption         =   "XAbsForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B653.NumUc numA 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "XAbsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 账 §56.57（C2198 族 / 实为 C2440 级联）: 控件默认成员折成标量后再进 Abs。
' `Abs(numA)` 老发码把已折好的 vb6_ComGetDoubleProp(...) 再套 (void*) ⇒
' double→void* 的 C2440，外层报 C2198（PhotoDemon dialog_ExportJP2.c:730）。
Private Sub Form_Load()
    Debug.Print "B653-ABS=" & Abs(numA)
End Sub
