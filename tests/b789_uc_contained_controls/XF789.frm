VERSION 5.00
Begin VB.Form XF789 
   Caption         =   "XF789"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B789.Uc789Outer Outer1 
      Height          =   1500
      Left            =   120
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "XF789"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Function Run789() As Long
    Run789 = Outer1.InnerCount()
End Function

Public Function RunOwn789() As Long
    RunOwn789 = Outer1.InnerOwnCount()
End Function
