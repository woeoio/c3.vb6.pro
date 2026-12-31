Attribute VB_Name = "ForNumMain"
Option Explicit
Sub Main()
    Dim i As Long
    Dim v As Variant
    Dim s As String
    Dim cnt As Long

    s = ""
    For i = "1" To "4"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L1=" & s

    s = ""
    For i = 1 To "3.7"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L2=" & s

    s = ""
    For i = "1.6" To "4.4"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L3=" & s

    s = ""
    For i = 1 To 5 Step "1.5"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L4=" & s

    s = ""
    For i = 5 To 1 Step "-1.5"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L5=" & s

    s = ""
    For i = 1 To 5 Step "2.7"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L6=" & s

    s = ""
    For i = "1" To "5" Step "2"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L7=" & s

    s = ""
    For i = " 2 " To " 4 "
        s = s & CStr(i) & ","
    Next
    Debug.Print "L8=" & s

    s = ""
    For v = "1" To "3"
        s = s & CStr(v) & ","
    Next
    Debug.Print "V1=" & s

    s = ""
    For v = 1 To 3 Step 0.5
        s = s & CStr(v) & ","
    Next
    Debug.Print "V2=" & s

    s = ""
    For v = "1.5" To "4.5"
        s = s & CStr(v) & ","
    Next
    Debug.Print "V3=" & s

    s = ""
    For v = 5 To 1 Step -1.5
        s = s & CStr(v) & ","
    Next
    Debug.Print "V4=" & s

    s = "": cnt = 0
    For i = 1 To 3 Step 0.4
        s = s & CStr(i) & ","
        cnt = cnt + 1
        If cnt > 5 Then Exit For
    Next
    Debug.Print "L11=" & s

    s = "": cnt = 0
    For i = 1 To 3 Step 0.5
        s = s & CStr(i) & ","
        cnt = cnt + 1
        If cnt > 5 Then Exit For
    Next
    Debug.Print "L12=" & s

    s = ""
    For i = "4" To "1" Step "-1"
        s = s & CStr(i) & ","
    Next
    Debug.Print "L13=" & s
End Sub
