VERSION 5.00
Begin VB.UserControl UcOuter 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   Begin B840.UcInner Inner1 
      Height          =   360
      Left            =   120
      Top             =   120
      Width           =   600
   End
End
Attribute VB_Name = "UcOuter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function InnerHwnd() As LongPtr
    InnerHwnd = Inner1.hWnd
End Function

Public Function InnerHits() As Long
    InnerHits = Inner1.Hits()
End Function
