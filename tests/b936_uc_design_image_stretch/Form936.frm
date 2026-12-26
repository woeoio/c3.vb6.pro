VERSION 5.00
Begin VB.Form Form936 
   Caption         =   "B936"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4200
   StartUpPosition =   3  'Windows Default
   Begin B936.ScrollCtl936 ScrollCtl9361 
      Height          =   1800
      Left            =   240
      Top             =   240
      Width           =   1800
   End
End
Attribute VB_Name = "Form936"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RepaintKnob()
    InvalidateRect ScrollCtl9361.KnobHwnd(), 0, 1
    UpdateWindow ScrollCtl9361.KnobHwnd()
End Sub

Public Sub RepaintTrack()
    InvalidateRect ScrollCtl9361.TrackHwnd(), 0, 1
    UpdateWindow ScrollCtl9361.TrackHwnd()
End Sub

Public Function StretchOn() As Boolean
    StretchOn = ScrollCtl9361.StretchOn()
End Function

Public Function ClipPixel() As Long
    Dim dc As LongPtr
    Dim r As RECT936
    GetWindowRect ScrollCtl9361.KnobHwnd(), r
    dc = GetDC(0)
    ClipPixel = GetPixel(dc, r.Left + (r.Right - r.Left) \ 2, r.Top + (r.Bottom - r.Top) \ 2)
    ReleaseDC 0, dc
End Function