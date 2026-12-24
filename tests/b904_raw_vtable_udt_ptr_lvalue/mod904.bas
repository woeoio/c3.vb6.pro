Attribute VB_Name = "mod904"
Option Explicit

Public Sub Main()
    Dim d3d As Direct3D9
    Dim caps As D3DCAPS9
    Set d3d = Direct3DCreate9(32)
    If d3d Is Nothing Then
        Debug.Print "B904-NOD3D"
        Exit Sub
    End If
    d3d.GetDeviceCaps 0, 1, caps
    Debug.Print "B904-MAXTEX=" & (caps.MaxTextureWidth >= 256)
    Debug.Print "B904-DEVCAPS=" & (caps.DevCaps <> 0)
    Debug.Print "B904-DONE"
End Sub