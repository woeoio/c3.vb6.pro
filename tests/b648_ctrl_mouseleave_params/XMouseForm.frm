VERSION 5.00
Begin VB.Form XMouseForm 
   Caption         =   "XMouseForm"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picA 
      Height          =   1200
      Left            =   120
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "XMouseForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub picA_MouseEnter(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
    Debug.Print "enter"
End Sub

Private Sub picA_MouseLeave(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)
    Debug.Print "leave"
End Sub
