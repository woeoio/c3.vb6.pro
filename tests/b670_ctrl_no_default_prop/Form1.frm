VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B670"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4500
   Begin MSComctlLib.ListView ListView1 
      Height          =   2000
      Left            =   120
      Top             =   120
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   3528
      _Version        =   393217
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    TakeIt ListView1
End Sub

Private Sub TakeIt(ByVal o As Object)
    Debug.Print "B670-OK " & TypeName(o)
End Sub
