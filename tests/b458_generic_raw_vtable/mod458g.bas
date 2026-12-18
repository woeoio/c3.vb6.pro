Attribute VB_Name = "mod458g"
Option Explicit

Private m_thing As IFakeThing

Public Sub Main()
    Dim n As Long
    Dim addr As Long
    Dim cy As Currency
    If Not m_thing Is Nothing Then
        n = m_thing.Title
        n = m_thing.Count
        m_thing.Enabled = 1
        m_thing.SetRect 10, 20, 30, 40
        m_thing.Navigate "https://example.invalid/"
        addr = VarPtr(n)
        m_thing.Fill addr, 4, n
        m_thing.Seek 0@, 2, cy
    End If
End Sub
