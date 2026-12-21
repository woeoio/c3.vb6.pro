VERSION 5.00
Begin VB.Form Form845 
   Caption         =   "B845"
   ClientHeight    =   900
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1800
   LinkTopic       =   "Form1"
   ScaleHeight     =   900
   ScaleWidth      =   1800
   StartUpPosition    =   3
   Begin B845.UcParent Uc1 
      Height          =   480
      Left            =   120
      Top             =   120
      Width           =   480
   End
End
Attribute VB_Name = "Form845"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Debug.Print "B845-LOAD=" & CStr(Uc1.LoadChildValue())
    Unload Me
End Sub
