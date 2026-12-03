Attribute VB_Name = "B626Common"
Option Explicit

' K383 (4): std-module proc with an Optional parameter; a class module that
' has a same-named member must still forward `_has_HostApp` for
' `Common.Version(HostApp)`.
Public Function Version(Optional HostApp As Object) As String
    If HostApp Is Nothing Then
        Version = "common-missing"
    Else
        Version = "common-given"
    End If
End Function