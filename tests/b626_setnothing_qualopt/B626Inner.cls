VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B626Inner"
Option Explicit

' K383 (3): class field `As New` - the module init function has no `me`,
' so the auto-instantiate line must not be emitted there.
Private m_Col As New Collection

Public Name As String

Public Sub Add(ByVal v As Variant)
    m_Col.Add v
End Sub

Public Property Get Count() As Long
    Count = m_Col.Count
End Property

' K383 (4): same name as the std-module proc; the qualified call must still
' pick up B626Common.Version's parameter table.
Public Function Version(Optional HostApp As Object) As String
    Version = B626Common.Version(HostApp)
End Function