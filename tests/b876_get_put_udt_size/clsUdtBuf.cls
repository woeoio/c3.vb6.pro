VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsUdtBuf"
Option Explicit

Public border As float4
Public color1 As float4

Public Sub Setup()
    border.x = 1.5
    border.y = 2.5
    border.z = 3.5
    border.w = 4.5
    color1.x = 5.5
    color1.w = 8.5
End Sub

Public Function FieldsOk() As Boolean
    FieldsOk = (border.x = 1.5 And border.y = 2.5 And border.z = 3.5 _
        And border.w = 4.5 And color1.x = 5.5 And color1.w = 8.5)
End Function

Public Sub WriteTo(ByVal f As Long)
    Put #f, , border
    Put #f, , color1
End Sub

Public Sub ReadFrom(ByVal f As Long)
    Get #f, , border
    Get #f, , color1
End Sub