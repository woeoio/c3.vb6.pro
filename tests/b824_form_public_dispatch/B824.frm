VERSION 5.00
Begin VB.Form B824Form 
   Caption         =   "B824"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   6000
   StartUpPosition =   3
End
Attribute VB_Name = "B824Form"
Option Explicit

Public PropVal As Long
Public Flag As Boolean

Public Property Let Style(ByVal v As Long)
    PropVal = v
End Property

Public Property Get Style() As Long
    Style = PropVal
End Property

Public Sub AddVal(ByVal n As Long)
    PropVal = PropVal + n
End Sub

Public Function Twice(ByVal n As Long) As Long
    Twice = n * 2
End Function

Function PlainFn(ByVal b As Boolean) As Long
    If b Then PlainFn = 1 Else PlainFn = 0
End Function

Private Sub Form_Load()
    Dim o As Object
    Set o = Me
    o.Style = 7
    o.AddVal 5
    o.Flag = True
    Dim t As Long
    t = o.Twice(4)
    Debug.Print "B824 Style=" & CStr(o.Style) & " Twice=" & CStr(t) & " Flag=" & CStr(o.Flag) & " Plain=" & CStr(PlainFn(True))
    Unload Me
End Sub

