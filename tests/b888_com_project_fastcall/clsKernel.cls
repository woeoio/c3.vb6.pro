VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsKernel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public buffer As clsBuf

Private Sub Class_Initialize()
    Set buffer = New clsBuf
End Sub

Public Function get_inputs() As Long
    get_inputs = 3
End Function

Public Function get_output() As Double
    get_output = 2.5
End Function

Public Function get_title() As String
    get_title = "TITLE-OK"
End Function

Public Function get_type(ByVal idx As Long) As Long
    get_type = idx * 10 + 1
End Function

Public Function get_name(ByVal idx As Long) As String
    get_name = "pin" & CStr(idx)
End Function

Public Sub boom()
    Err.Raise 42, "clsKernel", "B888-BOOM"
End Sub

Public Sub bump(ByRef x As Long)
    x = x + 7
End Sub

Public Function sum3(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long
    sum3 = a + b + c
End Function

Public Function join2(ByVal a As String, ByVal b As String) As String
    join2 = a & b
End Function
