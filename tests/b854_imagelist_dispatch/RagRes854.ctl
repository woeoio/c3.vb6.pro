VERSION 5.00
Begin VB.UserControl RagRes854 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   300
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      ImageWidth      =   8
      ImageHeight     =   20
      MaskColor       =   12632256
   End
End
Attribute VB_Name = "RagRes854"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get ImageResource()
    Set ImageResource = ImageList1
End Property