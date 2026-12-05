Attribute VB_Name = "ModMain"
Option Explicit

Public Sub Main()
    Dim src(0 To 1) As FixedRec
    src(0).Key = "abcd"
    src(1).Key = "efgh"
    src(0).Notes = "first"
    Dim u As UseObj
    Set u = New UseObj
    u.LoadAll src, 1
End Sub
