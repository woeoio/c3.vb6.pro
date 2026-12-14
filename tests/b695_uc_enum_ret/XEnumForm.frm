VERSION 5.00
Begin VB.Form XEnumForm 
   Caption         =   "XEnumForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B695.B695Uc ucEnum 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "XEnumForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    ucEnum.Ping
End Sub
