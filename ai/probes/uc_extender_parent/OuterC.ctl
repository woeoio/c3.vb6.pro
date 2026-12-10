VERSION 5.00
Begin VB.UserControl OuterC 
   ClientHeight    =   2000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3000
   Begin probe.InnerC Inner1 
      Height          =   1000
      Left            =   120
      Top             =   120
      Width           =   1500
   End
End
Attribute VB_Name = "OuterC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Function IsChildInControlArray(ByRef ctlChild As Object) As Boolean
  IsChildInControlArray = Not UserControl.Controls(ctlChild.Name) Is ctlChild
End Function