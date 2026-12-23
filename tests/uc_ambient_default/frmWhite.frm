VERSION 5.00
Begin VB.Form frmWhite 
   BackColor       =   &H00FFFFFF&
   Caption         =   "UC Ambient Pollute"
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   StartUpPosition =   3  'Windows Default
   Begin uc_ambient_default.UcProbe probe1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   600
   End
End
Attribute VB_Name = "frmWhite"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Regression fixture: create a UserControl under a white form first, so the
' runtime ambient BackColor global is left at white. The target form below
' declares no BackColor and must still default to system BTNFACE.
Private Sub Form_Load()
    frmAmbient.Show
    Unload Me
End Sub