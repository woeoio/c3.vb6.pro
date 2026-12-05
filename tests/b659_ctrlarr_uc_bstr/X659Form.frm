VERSION 5.00
Begin VB.Form X659Form
   Caption         =   "X659Form"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B659.B659NumUc ud
      Height          =   300
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "X659Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Function TakeS(ByVal s As String) As String
    TakeS = s
End Function

Public Sub RunTest()
    ud(0) = 2.5
    Debug.Print "B659-S=" & TakeS(ud(0))
End Sub
