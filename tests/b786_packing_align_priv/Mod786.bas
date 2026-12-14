Option Explicit
#If Win64 Then
[PackingAlignment(4)]
#End If
Private Type EDITSTREAM_LIKE
    dwCookie As LongPtr
    dwError As Long
    lpfnCallback As LongPtr
End Type

Public Sub Main()
    Dim es As EDITSTREAM_LIKE
    es.dwError = 42
    Debug.Print "B786-OK", es.dwError
End Sub
