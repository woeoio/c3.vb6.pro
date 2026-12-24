Attribute VB_Name = "mod905"
Option Explicit

Public Type CWPic
    Tex As Direct3DTexture9
    PICSize As D3DRECT
End Type

Public Sub Probe(ByRef Pic As CWPic)
    Dim lrc As D3DLOCKED_RECT
    Dim rc As D3DRECT
    rc.x1 = 0
    rc.y1 = 0
    rc.x2 = 0
    rc.y2 = 0
    Pic.Tex.LockRect 0, lrc, rc, 16
    Pic.Tex.UnlockRect 0
End Sub

Public Sub Main()
    Debug.Print "B905-DONE"
End Sub
