Option Explicit

' b965: XMLHTTP responseStream (IStream) + async readyState stages + onreadystatechange object callback
Sub Main()
    Dim url As String
    url = Command$
    Dim x As Object
    Set x = CreateObject("Msxml2.XMLHTTP")
    x.Open "GET", url & "/text", False
    Debug.Print "B965-SYNC-RS-AFTER-OPEN=" & CStr(x.readyState)
    x.Send
    Debug.Print "B965-SYNC-STATUS=" & CStr(x.Status)
    Debug.Print "B965-SYNC-RS=" & CStr(x.readyState)

    Dim st As Object
    Set st = x.responseStream
    Debug.Print "B965-STREAM-NOTHING=" & CStr(st Is Nothing)
    Debug.Print "B965-STREAM-TYPE=" & TypeName(st)

    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set x.onreadystatechange = d
    Debug.Print "B965-CB-SET=" & CStr(Not (x.onreadystatechange Is Nothing))

    ' onreadystatechange set before Open: transitions 1->2->3->4 invoke the callback object
    Dim x2 As Object
    Set x2 = CreateObject("Msxml2.XMLHTTP")
    Set x2.onreadystatechange = d
    x2.Open "GET", url & "/text", False
    x2.Send
    Debug.Print "B965-CB-SYNC-STATUS=" & CStr(x2.Status)
    Debug.Print "B965-CB-SYNC-RS=" & CStr(x2.readyState)
    Dim a As Object
    Set a = CreateObject("Msxml2.XMLHTTP")
    a.Open "GET", url & "/slow", True
    Debug.Print "B965-ASYNC-RS-OPEN=" & CStr(a.readyState)
    a.Send
    Debug.Print "B965-ASYNC-RS-SEND=" & CStr(a.readyState)
    Debug.Print "B965-ASYNC-WAIT=" & CStr(a.waitForResponse(5))
    Debug.Print "B965-ASYNC-RS-DONE=" & CStr(a.readyState)
    Debug.Print "B965-ASYNC-TEXT=" & a.responseText
    Debug.Print "B965-DONE"
End Sub