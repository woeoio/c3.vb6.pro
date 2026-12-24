Attribute VB_Name = "modUse"
Option Explicit

Public Sub Main()
    If Not gThing Is Nothing Then
        gThing.Enabled = 1
        Dim n As Long
        Dim r As PairXY
        gThing.Fill r, 4, n
    End If
    Debug.Print "B902-DONE"
End Sub