VERSION 5.00
Begin VB.Form Form406 
   Caption         =   "b406"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4000
   Begin VB.Frame Frame1 
      Caption         =   "host"
      Height          =   1200
      Left            =   240
      TabIndex        =   1
      Top             =   240
      Width           =   3000
      Begin b406.MyImageList MyImageList1 
         Height          =   300
         Left            =   240
         TabIndex        =   0
         Top             =   480
         Width           =   300
      End
   End
End
Attribute VB_Name = "Form406"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Debug.Print "B406-NAME=" & MyImageList1.Name
End Sub
