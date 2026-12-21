VERSION 5.00
Begin VB.UserControl Uc844 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   480
End
Attribute VB_Name = "Uc844"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub Ping(Optional ByVal announce As Boolean = True, Optional ByVal value As Long = 5)
    Debug.Print "B844-UC=" & CStr(announce) & ":" & CStr(value)
End Sub
