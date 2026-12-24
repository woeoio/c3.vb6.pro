VERSION 5.00
Begin VB.Form F 
   Caption = "F"
   ClientHeight    =   3000
   ClientWidth     =   4000
   Begin VB.Menu m1 
      Caption = "Top"
      Begin VB.Menu m2 
         Caption = "Item"
      End
      Begin VB.Menu mnuArr 
         Caption = "A0"
         Index           =   0
      End
      Begin VB.Menu mnuArr 
         Caption = "A1"
         Index           =   1
      End
   End
End
Attribute VB_Name = "F"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub m2_Click()
End Sub
Private Sub mnuArr_Click(Index As Integer)
End Sub
Private Sub Form_Load()
    ReleaseCapture
End Sub
