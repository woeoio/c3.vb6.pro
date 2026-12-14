VERSION 5.00
Begin VB.UserControl HostC 
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   Begin b681.RetDd cmbZoom 
      Height          =   360
      Left            =   120
      Top             =   120
      Width           =   1200
   End
End
Attribute VB_Name = "HostC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Function GetRef() As RetDd
    Set GetRef = cmbZoom
End Function
