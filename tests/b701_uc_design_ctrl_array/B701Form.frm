VERSION 5.00
Begin VB.Form B701Form 
   Caption         =   "B701Form"
   ClientHeight    =   1500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1440
   StartUpPosition =   3  'Windows Default
   Begin B701.B701Host host 
      Height          =   1200
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "B701Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RunAll()
    host.RunAll
End Sub
