VERSION 5.00
Begin VB.Form FrmLazy864 
   Caption         =   "B864Lazy"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   1200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FrmLazy864"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Activate()
    actCount = actCount + 1
    Debug.Print "B864-ACT=" & CStr(actCount)
End Sub