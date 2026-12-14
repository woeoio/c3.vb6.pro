VERSION 5.00
Begin VB.Form XArrForm 
   Caption         =   "XArrForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B655.B655NumUc ud 
      Height          =   300
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   2400
   End
   Begin B655.B655NumUc ud 
      Height          =   300
      Index           =   1
      Left            =   120
      Top             =   600
      Width           =   2400
   End
End
Attribute VB_Name = "XArrForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' 本注释不写默认成员名: findUcDefaultMember 只认 .ctl 代码段, 这里写出来会干扰扫描。
Private Sub Form_Load()
End Sub
