Attribute VB_Name = "modMain"
Option Explicit

Sub Main()
    Dim c As Class1
    Set c = New Class1
    c.Class = "SCROLLBAR"
    Debug.Print "C46=" & c.Class
    Debug.Print "PICK=" & c.Pick()
    Debug.Print "PICK2=" & c.Pick("E")
End Sub
