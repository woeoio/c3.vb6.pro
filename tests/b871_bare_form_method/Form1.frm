VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B871"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Debug.Print "B871-PRE"
    Hide
    Refresh
    Debug.Print "B871-POST"
    Unload Me
End Sub