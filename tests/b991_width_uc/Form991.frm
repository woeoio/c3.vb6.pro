VERSION 5.00
Begin VB.Form Form991
   Caption         =   "b991"
   ClientHeight    =   3000
   ClientWidth     =   4000
End
Attribute VB_Name = "Form991"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Width = 5000
    Call Width(1, 80)
    Debug.Print "B991-FL"
End Sub
