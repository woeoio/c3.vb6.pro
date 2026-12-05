Attribute VB_Name = "UseObj"
Option Explicit

Private m_Items() As FixedRec

Public Sub LoadAll(ByRef src() As FixedRec, ByVal n As Long)
    Dim i As Long
    ReDim m_Items(0 To n)
    For i = 0 To n
        m_Items(i) = src(i)
    Next i
End Sub
