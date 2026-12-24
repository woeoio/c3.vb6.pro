Attribute VB_Name = "modUse"
Option Explicit

Public objArr() As IFakeThing
Public gW As WrapRect

Public Sub Main()
    gW.R.left = 11
    gW.R.top = 22
    Debug.Print "B895-RECT=" & gW.R.left & "," & gW.R.top
    If False Then
        Dim t As Long
        t = objArr(0).Title
        objArr(0).Enabled = 1
    End If
    Debug.Print "B895-DONE"
End Sub