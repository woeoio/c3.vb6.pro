VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B870"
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

Private Function IconIsEmpty() As Boolean
    IconIsEmpty = (Icon Is Nothing)
End Function

Private Sub Form_Load()
    Icon = Nothing
    MouseIcon = Nothing
    Debug.Print "B870-DONE"
    Unload Me
End Sub