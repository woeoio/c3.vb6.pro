VERSION 5.00
Begin VB.Form frmAmbient 
   Caption         =   "UC Ambient Default"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   StartUpPosition =   3  'Windows Default
   Begin uc_ambient_default.UcBackdrop backdrop1 
      Height          =   2880
      Left            =   120
      Top             =   120
      Width           =   4320
   End
End
Attribute VB_Name = "frmAmbient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Regression fixture: no BackColor declaration. Its UserControl calls
' With UserControl / .BackColor = Ambient.BackColor / .Cls, so the uncovered
' area must be BTNFACE gray, not stale white left by frmWhite.