VERSION 5.00
Begin VB.UserControl Uc789Leaf 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   600
End
Attribute VB_Name = "Uc789Leaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Two instances of this leaf are the "contained controls" of Uc789Inner.
Public Function LeafTag() As Long
    LeafTag = 789
End Function
