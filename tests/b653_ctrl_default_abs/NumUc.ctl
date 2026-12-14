VERSION 5.00
Begin VB.UserControl NumUc 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "NumUc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get Value() As Double
Attribute Value.VB_UserMemId = 0
    Value = 3.5
End Property
