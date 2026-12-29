Attribute VB_Name = "modB970"
Option Explicit
Sub Main()
    Dim r As Object
    Set r = CreateObject("Msxml2.SAXXMLReader.6.0")
    Debug.Print "B970-TYPE=" & TypeName(r)
    Dim h As New cSax
    Set r.contentHandler = h
    r.parse "<r a='1' b='2'><b>hi</b><c>yo</c></r>"
    Debug.Print "B970-EV1=" & h.Events()
    Debug.Print "B970-HANDLER=" & CStr(Not (r.contentHandler Is Nothing))
    r.parse "<x/>"
    Debug.Print "B970-EV2=" & h.Events()
    Dim a As Object
    Set a = CreateObject("Msxml2.SAXAttributes.6.0")
    Debug.Print "B970-ATTR-TYPE=" & TypeName(a) & "|" & CStr(a.length)
    a.addAttribute "urn:u", "k", "p:k", "CDATA", "v1"
    a.addAttribute "", "q", "q", "CDATA", "v2"
    Debug.Print "B970-ATTR=" & CStr(a.length) & "|" & a.getValue(0) & "|" & a.getLocalName(1) & "|" & CStr(a.getIndexFromQName("p:k")) & "|" & a.getValueFromName("", "q")
    a.setValue 0, "v9"
    a.removeAttribute 1
    Debug.Print "B970-ATTR2=" & CStr(a.length) & "|" & a.getValue(0) & "|" & CStr(a.getIndexFromQName("q"))
    Dim eh As New cErr
    Set r.errorHandler = eh
    r.parse "<r><a></r>"
    Debug.Print "B970-ERR=" & CStr(eh.Fatals > 0) & "|" & CStr(Len(eh.Msg) > 0)
    Debug.Print "B970-DONE"
End Sub
