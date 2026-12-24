VERSION 5.00
Begin VB.UserControl Uc832 
   ClientHeight    =   420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
End
Attribute VB_Name = "Uc832"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Event Ping()

Public Sub RaisePing()
    RaiseEvent Ping
End Sub
