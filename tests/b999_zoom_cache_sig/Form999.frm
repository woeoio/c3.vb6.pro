VERSION 5.00
Begin VB.Form Form999 
   Caption         =   "B999"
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
Attribute VB_Name = "Form999"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RepaintZoom()
    InvalidateRect imgZoom.hWnd, 0, 1
    UpdateWindow imgZoom.hWnd
End Sub

Public Sub RunCacheAndSig()
    Dim p As StdPicture
    Dim t0 As Double
    Dim memDC As LongPtr, oldObj As LongPtr

    Set p = LoadPicture("red999.bmp")
    imgZoom.Picture = p
    imgZoom.Stretch = True

    ' A: first paint -> high quality tier (q=2; GDI+ or SSE2 bicubic).
    imgZoom.Width = 800
    imgZoom.Height = 800
    RepaintZoom

    ' Continuous zoom inside 150ms -> SSE2 bilinear fast tier (q=0, sse=2).
    ' Switching straight back to A must hit the cached q=0 slot (hit=1).
    imgZoom.Width = 1100
    imgZoom.Height = 1100
    RepaintZoom
    imgZoom.Width = 800
    imgZoom.Height = 800
    RepaintZoom

    ' Quiet period -> high-quality refine hits the cached A q=2 slot.
    t0 = Timer
    Do While Timer - t0 < 0.25: Loop
    RepaintZoom

    ' Modify one pixel of the same IPicture's underlying HBITMAP in place.
    ' The source fingerprint must detect it and re-decode the master (redec=2),
    ' clearing all stale LRU slots (lru=1/8).
    memDC = CreateCompatibleDC(0)
    oldObj = SelectObject(memDC, p.Handle)
    SetPixel memDC, 0, 0, &H00FF00&
    SelectObject memDC, oldObj
    DeleteDC memDC
    RepaintZoom
End Sub
