VERSION 5.00
Begin VB.Form Frm854 
   Caption         =   "B854"
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   300
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      ImageWidth      =   8
      ImageHeight     =   20
   End
End
Attribute VB_Name = "Frm854"
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim p As Object
    Set p = Frm854.ImageList1.ListImages("k").Picture
End Sub