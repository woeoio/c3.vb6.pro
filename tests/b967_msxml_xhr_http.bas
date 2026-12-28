Option Explicit

' b967: XMLHTTP gzip auto-decompress + process-wide cookie jar
Sub Main()
    Dim url As String
    url = Command$
    Dim x As Object
    Set x = CreateObject("Msxml2.XMLHTTP")
    x.Open "GET", url & "/gzip", False
    x.Send
    Debug.Print "B967-GZIP-STATUS=" & CStr(x.Status)
    Debug.Print "B967-GZIP-TEXT=" & x.ResponseText

    Dim a As Object
    Set a = CreateObject("Msxml2.XMLHTTP")
    a.Open "GET", url & "/setcookie", False
    a.Send
    Debug.Print "B967-COOKIE-SET=" & CStr(a.Status)

    Dim b As Object
    Set b = CreateObject("Msxml2.XMLHTTP")
    b.Open "GET", url & "/getcookie", False
    b.Send
    Debug.Print "B967-COOKIE-GET=" & b.ResponseText

    Dim c As Object
    Set c = CreateObject("Msxml2.XMLHTTP")
    c.Open "GET", url & "/getcookie", False
    c.Send
    Debug.Print "B967-COOKIE-GET2=" & c.ResponseText

    Debug.Print "B967-DONE"
End Sub