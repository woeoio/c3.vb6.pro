Attribute VB_Name = "Mod944"
Option Explicit

Public Sub Main()
    Dim rs As ADODB.Recordset
    Dim i As Long
    Dim s As String
    Dim n As Long
    Dim col As Collection
    Dim c2 As Collection

    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "Name", 202, 64
    rs.Open
    For i = 1 To 200
        rs.AddNew
        rs.Fields(0).Value = "R" & Format$(i, "000")
        rs.Update
    Next i
    rs.MoveFirst

    n = 0
    Do While Not rs.EOF
        s = Trim$(rs.Fields(0))
        n = n + 1
        If n = 1 Then
            Debug.Print "B944-FIRST=" & s
        ElseIf n = 200 Then
            Debug.Print "B944-LAST=" & s
        End If
        rs.MoveNext
    Loop
    Debug.Print "B944-ROWS=" & CStr(n)

    Set col = New Collection
    For i = 1 To 200
        col.Add "V" & CStr(i)
    Next i
    Debug.Print "B944-COL=" & CStr(col.Count) & ":" & CStr(col(1)) & ":" & CStr(col(200))
    For i = 1 To 200
        col.Remove 1
    Next i
    Debug.Print "B944-COL-EMPTY=" & CStr(col.Count)
    Set col = Nothing

    Set c2 = New Collection
    c2.Add "AGAIN"
    Debug.Print "B944-REUSE=" & CStr(c2(1))
    Set c2 = Nothing

    rs.Close
    Set rs = Nothing
    Debug.Print "B944-DONE"
End Sub