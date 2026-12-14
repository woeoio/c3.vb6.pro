Attribute VB_Name = "B623Box"
Option Explicit

Private m_Keys As New Collection

Public Sub Init()
    m_Keys.Add "alpha", "k1"
    m_Keys.Add "beta", "k2"
End Sub

Public Function Joined() As String
    Dim i As Long
    Dim KeyArray() As String

    ReDim KeyArray(0 To m_Keys.Count - 1)
    For i = 1 To m_Keys.Count
        KeyArray(i - 1) = m_Keys.Item(i)
    Next i

    Dim acc As String
    Dim k As Long
    For k = 0 To UBound(KeyArray)
        If k > 0 Then acc = acc & "|"
        acc = acc & KeyArray(k)
    Next k
    Joined = acc
End Function