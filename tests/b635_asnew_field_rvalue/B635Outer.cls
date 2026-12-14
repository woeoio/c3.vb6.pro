VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "B635Outer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Inner As New B635Inner
Public Count As Long

Public Function InnerFieldEcho(s As String) As String
    InnerFieldEcho = Inner.Echo(s)
End Function