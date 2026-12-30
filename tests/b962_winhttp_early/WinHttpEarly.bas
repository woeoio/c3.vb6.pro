Option Explicit

' b962: ? winhttpcom typelib ????????????????????????????:
'   Dim a As New WinHttp.WinHttpRequest
'   Dim b As New WinHttpRequest
'   Dim c As WinHttp.WinHttpRequest : Set c = New WinHttp.WinHttpRequest
' ??? tests/run_tests.ps1 (Test-Vbp b962_winhttp_early_*)?
Sub Main()
    Dim a As New WinHttp.WinHttpRequest
    Debug.Print "B962E-NEW-TYPE=" & TypeName(a)
    Debug.Print "B962E-OPT9-DEFAULT=" & CStr(CLng(a.Option(9)))
    a.Option(9) = 2048
    Debug.Print "B962E-OPT9-SET=" & CStr(CLng(a.Option(9)))

    Dim b As New WinHttpRequest
    Debug.Print "B962E-NEW2-TYPE=" & TypeName(b)

    Dim c As WinHttp.WinHttpRequest
    Set c = New WinHttp.WinHttpRequest
    Debug.Print "B962E-SET-TYPE=" & TypeName(c)

    Debug.Print "B962E-DONE"
End Sub
