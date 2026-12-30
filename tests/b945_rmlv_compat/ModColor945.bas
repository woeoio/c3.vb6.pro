Attribute VB_Name = "ModColor945"
Option Explicit

Public Function MakePen945(ByVal CreatePen As Boolean) As Long
    Dim h As Long
    If CreatePen Then
        h = ModAPI945.CreatePen(0, 1, &HFF)
    End If
    If h <> 0 Then ModAPI945.DeleteObject h
    MakePen945 = h
End Function