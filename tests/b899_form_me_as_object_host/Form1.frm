VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "b899 form me as object"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   4800
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    TestHost Me
    Unload Me
End Sub