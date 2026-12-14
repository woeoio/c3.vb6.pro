VERSION 5.00
Begin VB.Form XF790 
   Caption         =   "XF790"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   StartUpPosition =   3  'Windows Default
   Begin B790.Uc790 Uc1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
      PicBag          =   "XF790.frx":0000
   End
End
Attribute VB_Name = "XF790"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Function PicType() As Long
    PicType = Uc1.PicType()
End Function

Public Function PicHandleNonZero() As Long
    PicHandleNonZero = Uc1.PicHandleNonZero()
End Function

Public Function IconToImageList() As Long
    IconToImageList = Uc1.IconToImageList()
End Function

Public Function TransparentPixels() As Long
    TransparentPixels = Uc1.TransparentPixels()
End Function
