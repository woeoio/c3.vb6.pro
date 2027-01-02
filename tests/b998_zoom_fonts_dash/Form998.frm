VERSION 5.00
Begin VB.Form Form998 
   Caption         =   "B998"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4200
   StartUpPosition =   3  'Windows Default
   Begin VB.Image imgZoom 
      Height          =   960
      Left            =   120
      Top             =   120
      Width           =   960
   End
End
Attribute VB_Name = "Form998"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RepaintZoom()
    InvalidateRect imgZoom.hWnd, 0, 1
    UpdateWindow imgZoom.hWnd
End Sub

Public Sub RunZoom()
    Dim p As StdPicture
    Dim t0 As Double

    Set p = LoadPicture("red998.bmp")
    imgZoom.Picture = p
    imgZoom.Stretch = True
    RepaintZoom
    DoEvents

    ' Continuous zoom inside 150ms -> fast; pause >=150ms -> high quality refine.
    imgZoom.Width = 1500
    RepaintZoom
    imgZoom.Width = 1650
    RepaintZoom
    t0 = Timer
    Do While Timer - t0 < 0.25: Loop
    RepaintZoom
End Sub
