VERSION 5.00
Begin VB.UserControl UcBackdrop 
   AutoRedraw      =   -1  'True
   ClientHeight    =   2880
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4320
   ScaleHeight     =   192
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   288
End
Attribute VB_Name = "UcBackdrop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Unresolved external COM object field (the shape that used to be cleared with
' vb6_VariantClear in <Class>_Destroy and crashed on shutdown).
Private mFont As Font

Private Sub UserControl_Initialize()
    Set mFont = UserControl.Font
    DrawBackdrop
End Sub

Private Sub UserControl_Resize()
    DrawBackdrop
End Sub

Private Sub DrawBackdrop()
    With UserControl
        .BackColor = UserControl.Ambient.BackColor
        .Cls
    End With
End Sub