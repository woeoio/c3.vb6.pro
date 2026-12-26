Attribute VB_Name = "Mod943"
Option Explicit

Public Sub Main()
    Dim c As Cls943
    Dim arr() As String
    Dim ok As Boolean

    Set c = New Cls943
    ok = c.FillArray(arr)
    Debug.Print "B943-OK=" & CStr(ok)
    Debug.Print "B943-VAL=" & arr(0) & "," & arr(1) & "|" & CStr(UBound(arr))
    Debug.Print "B943-DONE"
End Sub
