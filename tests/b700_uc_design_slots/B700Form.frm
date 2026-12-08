VERSION 5.00
Begin VB.Form B700Form 
   Caption         =   "B700Form"
   ClientHeight    =   4500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2640
   StartUpPosition =   3  'Windows Default
   Begin B700.B700Host host 
      Height          =   4200
      Left            =   120
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "B700Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RunAll()
    host.RunAll
End Sub
