Attribute VB_Name = "modArrow"

Public Sub Main()
    Dim h As New Helper
    h.DefaultFolder = "{00000000-0000-0000-0000-000000000000}"
    Debug.Print "ARROW-BRACE="; h.IsBraceGuid
    h.DefaultFolder = "C:\temp"
    Debug.Print "ARROW-NOBRACE="; h.IsBraceGuid
    Debug.Print "ARROW-DONE"
End Sub
