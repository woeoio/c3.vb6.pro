Attribute VB_Name = "mod898"
Option Explicit

Public Sub Main()
    Dim d3d As Direct3D9
    Dim dev As Direct3DDevice9
    Dim spr As D3DXSprite
    Dim ln As D3DXLine
    Dim fnt As D3DXFont
    Dim tex As Direct3DTexture9
    Dim surf As Direct3DSurface9
    Dim mat As D3DMATRIX
    Dim v1 As D3DXVECTOR2
    Dim ang As Single
    Dim info As D3DXIMAGE_INFO
    If False Then
        Set d3d = Direct3DCreate9(32)
        D3DXCreateSprite dev, spr
        D3DXCreateLine dev, ln
        D3DXSaveSurfaceToFileW "x.bmp", 21, surf, ByVal 0&, ByVal 0&
        D3DXCreateTextureFromFileExW dev, "x.png", -2, -2, 1, 0, 21, 1, -1, -1, 0, info, ByVal 0&, tex
        D3DXCreateTexture dev, 1, 1, 1, 0, 21, 1, tex
        D3DXMatrixTransformation2D mat, v1, ang, v1, v1, ang, v1
        D3DXCreateFontW dev, 12, 0, 0, 0, 0, 1, 0, 4, 0, "Arial", fnt
    End If
    Debug.Print "B898-DONE"
End Sub