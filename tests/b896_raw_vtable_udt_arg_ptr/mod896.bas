Attribute VB_Name = "mod896"
Option Explicit

Public Type PairXY
    x As Long
    y As Long
End Type

Private m_thing As IFakeThing

Public Sub Main()
    Dim n As Long
    Dim r As PairXY
    Dim ra(0 To 1) As PairXY
    If Not m_thing Is Nothing Then
        m_thing.Enabled = 1
        m_thing.Fill r, 4, n
        m_thing.Fill ra(0), 4, n
    End If
    Debug.Print "B896-DONE"
End Sub