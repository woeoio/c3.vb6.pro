VERSION 5.00
Begin VB.UserControl UcParent 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   480
   Begin B845.UcChild Items 
      Height          =   240
      Index           =   0
      Left            =   120
      Top             =   120
      Width           =   240
   End
End
Attribute VB_Name = "UcParent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function LoadChildValue() As Long
    On Error GoTo EH
    Load Items(1)
    LoadChildValue = Items(1).GetValue()
    Exit Function
EH:
    LoadChildValue = -1
End Function
