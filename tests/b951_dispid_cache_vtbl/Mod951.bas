Attribute VB_Name = "Mod951"
Option Explicit

' b951: ??????? COM ???????? DISPID ????????? DISPID?
' ????/?? ADODB.Connection ? ADODB.Recordset????????????? obj ??
' ????Connection.State ??? Recordset.State ? DISPID?3704 / 438??
Public Sub Main()
    Dim c As Object
    Dim rs As Object
    Dim i As Long
    Dim bad As Long
    Dim v As Long

    For i = 1 To 6
        On Error Resume Next
        Set c = CreateObject("ADODB.Connection")
        Err.Clear
        v = c.State
        If Err.Number <> 0 Then
            bad = bad + 1
            Debug.Print "B951-CSTATE-ERR=" & CStr(i) & ":" & CStr(Err.Number)
        End If
        Set c = Nothing

        Set rs = CreateObject("ADODB.Recordset")
        Err.Clear
        v = rs.State
        If Err.Number <> 0 Then
            bad = bad + 1
            Debug.Print "B951-RSTATE-ERR=" & CStr(i) & ":" & CStr(Err.Number)
        End If
        Set rs = Nothing
        On Error GoTo 0
    Next i

    Debug.Print "B951-BAD=" & CStr(bad)
    Debug.Print "B951-DONE"
End Sub
