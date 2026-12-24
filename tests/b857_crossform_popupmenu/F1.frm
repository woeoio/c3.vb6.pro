VERSION 5.00
Begin VB.Form F1 
   Caption = "F1"
   ClientHeight    =   3000
   ClientWidth     =   4000
End
Attribute VB_Name = "F1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbRightButton Then
        PopupMenu F2.m1
    End If
End Sub