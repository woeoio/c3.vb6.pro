VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsWorker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Sub Fill(ByRef p() As Long, ByVal w As Long, ByVal h As Long)
    Erase p()
    ReDim p(0 To w - 1, 0 To h - 1) As Long
    Dim x As Long
    Dim y As Long
    For y = 0 To h - 1
        For x = 0 To w - 1
            p(x, y) = x * 10 + y
        Next x
    Next y
End Sub