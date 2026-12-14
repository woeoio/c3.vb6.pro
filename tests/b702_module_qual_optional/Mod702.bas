Attribute VB_Name = "Mod702"
Option Explicit

Public Sub Main()
    Dim c As New C702
    c.RunAll
    ' 模块侧调用点 (非类方法) 同判据
    Debug.Print "B702-M0=" & M702.ThemePath
    Debug.Print "B702-S0=" & M702.SelfQualified
    Debug.Print "B702-DONE"
End Sub
