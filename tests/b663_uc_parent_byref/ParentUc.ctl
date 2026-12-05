VERSION 5.00
Begin VB.UserControl ParentUc
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
End
Attribute VB_Name = "ParentUc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub PassParent()
    TakeParent UserControl.Parent
End Sub
