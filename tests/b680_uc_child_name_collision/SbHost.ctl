VERSION 5.00
Begin VB.UserControl SbHost 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   Begin b680.SbStatusBar Bar1 
      Height          =   345
      Left            =   0
      Top             =   0
      Width           =   3000
   End
End
Attribute VB_Name = "SbHost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Function ChildMark()
    ChildMark = Bar1.Mark
End Function
