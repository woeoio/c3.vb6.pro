VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "C702"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub RunAll()
    Dim p As String
    ' 主判据: 模块限定 + 无括号 + 带 Optional (PhotoDemon 主题路径同形)
    p = M702.ThemePath & "Default_Dark.xml"
    Debug.Print "B702-Q0=" & p
    Debug.Print "B702-Q1=" & M702.ThemePath(True)
    Debug.Print "B702-Q2=" & M702.ThemePath
    Debug.Print "B702-Q3=" & M702.Join2("a")
End Sub
