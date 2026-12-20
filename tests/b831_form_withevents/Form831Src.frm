VERSION 5.00
Begin VB.Form Form831Src 
   Caption         =   "Src"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   900
   LinkTopic       =   "Form1"
   ScaleHeight     =   600
   ScaleWidth      =   900
   StartUpPosition =   3
End
Attribute VB_Name = "Form831Src"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event Ping()

Public Sub Fire()
    RaiseEvent Ping
End Sub
