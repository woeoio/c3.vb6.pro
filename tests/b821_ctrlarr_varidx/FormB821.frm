VERSION 5.00
Begin VB.Form FormB821 
   Caption         =   "FormB821"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   Begin VB.CommandButton cmd 
      Caption         =   "c0"
      Height          =   495
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton cmd 
      Caption         =   "c1"
      Height          =   495
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
End
Attribute VB_Name = "FormB821"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim i
    For i = 0 To cmd.UBound
        cmd(i).Visible = True
        cmd(i).Caption = "n" & CStr(i)
        Debug.Print cmd(i).Left
    Next i
End Sub
