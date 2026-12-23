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

Public buffer As clsBuffer

Private Sub Class_Initialize()
    Set buffer = New clsBuffer
End Sub

Public Function Render(ByRef sockets() As clsBuffer) As Long
    Debug.Print "B881-UB=" & CStr(UBound(sockets))
    If sockets(0) Is Nothing Then
        Render = 0
    Else
        Render = sockets(0).get_token()
    End If
End Function

Public Function Grow(ByRef sockets() As clsBuffer) As Long
    Erase sockets()
    ReDim sockets(0 To 1) As clsBuffer
    Set sockets(1) = New clsBuffer
    sockets(1).token = 55
    Grow = UBound(sockets)
End Function