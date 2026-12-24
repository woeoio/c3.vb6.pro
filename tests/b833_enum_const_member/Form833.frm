VERSION 5.00
Begin VB.Form Form833 
   Caption         =   "B833"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   600
   ScaleWidth      =   900
   StartUpPosition    =   3
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   600
      Top             =   120
   End
End
Attribute VB_Name = "Form833"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Enum EStyle
    mOne = 1
    mTwo = 7
End Enum

Private Const cTwo = EStyle.mTwo

Private Sub Form_Load()
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim v As Long
    v = cTwo
    Debug.Print "B833-CONST=" & CStr(v)
    v = EStyle.mOne
    Debug.Print "B833-DIRECT=" & CStr(v)
    Unload Me
End Sub
