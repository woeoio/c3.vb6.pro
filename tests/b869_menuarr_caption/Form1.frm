VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B869"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu itemOpen 
         Caption         =   "Open"
         Index           =   0
      End
      Begin VB.Menu itemOpen 
         Caption         =   "Recent"
         Index           =   1
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim i As Integer
    i = 0
    Debug.Print "B869-C0=" & itemOpen(i).Caption
    i = 1
    Debug.Print "B869-C1=" & itemOpen(i).Caption
    itemOpen(i).Caption = "Renamed"
    Debug.Print "B869-C1B=" & itemOpen(i).Caption
    Debug.Print "B869-C0B=" & itemOpen(0).Caption
    Debug.Print "B869-DONE"
    Unload Me
End Sub