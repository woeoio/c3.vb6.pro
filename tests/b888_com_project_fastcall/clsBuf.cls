VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBuf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub render_thumbnail(ByRef arr() As Long, ByRef w As Long, ByRef h As Long)
    Erase arr()
    ReDim arr(0 To 1, 0 To 2) As Long
    arr(0, 0) = 7
    arr(1, 2) = 42
    w = 11
    h = 22
End Sub
