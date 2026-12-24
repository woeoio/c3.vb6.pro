VERSION 5.00
Begin VB.Form Fr889 
   Caption         =   "b889 draw/font hot path"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   4800
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   2000
      Left            =   120
      ScaleHeight     =   200
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "Fr889"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetPropW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpString As LongPtr) As LongPtr

Private Sub Form_Load()
    Dim i As Long

    ' --- b889: Line/Circle ????????? / ?? / 20 ????????---
    Picture1.Cls
    Picture1.DrawWidth = 1
    Picture1.Line (10, 10)-(10, 60), RGB(1, 2, 3)
    Picture1.Line (20, 10)-(20, 60), RGB(4, 5, 6)
    Picture1.Line (30, 10)-(30, 60), RGB(1, 2, 3)
    Debug.Print "B889-C1=" & (Picture1.Point(10, 30) = RGB(1, 2, 3))
    Debug.Print "B889-C2=" & (Picture1.Point(20, 30) = RGB(4, 5, 6))
    Debug.Print "B889-C3=" & (Picture1.Point(30, 30) = RGB(1, 2, 3))

    Dim cols(0 To 19) As Long
    For i = 0 To 19
        cols(i) = RGB(i * 10, 255 - i * 10, i + 1)
        Picture1.Line (40 + i * 2, 10)-(40 + i * 2, 60), cols(i)
    Next i
    Dim ok As Long
    ok = -1
    For i = 0 To 19
        If Picture1.Point(40 + i * 2, 30) <> cols(i) Then ok = 0
    Next i
    Debug.Print "B889-EVICT=" & (ok <> 0)

    ' --- b889: ????/circle ???????? ---
    Picture1.DrawWidth = 4
    Picture1.Line (100, 10)-(100, 60), RGB(10, 200, 30)
    Debug.Print "B889-W4=" & (Picture1.Point(100, 30) = RGB(10, 200, 30))
    Picture1.DrawWidth = 1
    Picture1.Line (105, 10)-(105, 60), RGB(10, 200, 30)
    Debug.Print "B889-W1=" & (Picture1.Point(105, 30) = RGB(10, 200, 30))

    Picture1.Circle (100, 50), 20, RGB(200, 100, 50)
    Dim hit As Long, cnt As Long, minx As Long, maxx As Long, miny As Long, maxy As Long
    Dim xx As Long, yy As Long
    minx = 999: maxx = -1: miny = 999: maxy = -1: cnt = 0
    For yy = 25 To 75
        For xx = 75 To 125
            If Picture1.Point(xx, yy) = RGB(200, 100, 50) Then
                cnt = cnt + 1
                If xx < minx Then minx = xx
                If xx > maxx Then maxx = xx
                If yy < miny Then miny = yy
                If yy > maxy Then maxy = yy
            End If
        Next xx
    Next yy
    hit = 0
    If cnt > 20 And minx <= 85 And maxx >= 115 And miny <= 35 And maxy >= 65 Then hit = -1
    Debug.Print "B889-CIRC=" & (hit <> 0)

    ' --- b889: ????/????/Step ? CurrentX/Y ???? ---
    Picture1.CurrentX = 5
    Picture1.CurrentY = 70
    Picture1.Line -(45, 70), RGB(70, 80, 90)
    Debug.Print "B889-REL=" & (Picture1.Point(25, 70) = RGB(70, 80, 90))
    Debug.Print "B889-RELXY=" & (CLng(Picture1.CurrentX) = 45 And CLng(Picture1.CurrentY) = 70)

    Picture1.CurrentX = 10
    Picture1.CurrentY = 80
    Picture1.Line (10, 80)-(30, 80), RGB(90, 80, 70)
    Debug.Print "B889-ABS=" & (Picture1.Point(20, 80) = RGB(90, 80, 70))
    Debug.Print "B889-ABSXY=" & (CLng(Picture1.CurrentX) = 30 And CLng(Picture1.CurrentY) = 80)

    ' --- b889: ????????? HFONT??????/????? ---
    Picture1.FontName = "Arial"
    Picture1.FontSize = 9
    Dim h1 As LongPtr, h2 As LongPtr, h3 As LongPtr, h4 As LongPtr, h5 As LongPtr
    h1 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Picture1.FontSize = 9
    h2 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B889-FSAME=" & (h1 <> 0 And h1 = h2)
    Picture1.FontSize = 14
    h3 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B889-FDIFF=" & (h3 <> 0 And h3 <> h1)
    Debug.Print "B889-FSIZE=" & (CLng(Picture1.FontSize) = 14)
    Picture1.FontName = "Arial"
    h4 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B889-FNAME=" & (h4 = h3)
    Picture1.FontBold = True
    h5 = GetPropW(Picture1.hwnd, StrPtr("VB6_CtrlFont"))
    Debug.Print "B889-FBOLD=" & (h5 <> 0 And h5 <> h4)
    Debug.Print "B889-DONE"

    Unload Me
End Sub

