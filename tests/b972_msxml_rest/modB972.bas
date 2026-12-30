Attribute VB_Name = "modB972"
Option Explicit

Sub Main()
    ' ---- SAX callbacks: lexical / decl / dtd / entityResolver ----
    Dim r As Object
    Set r = CreateObject("Msxml2.SAXXMLReader.6.0")
    Dim h As New cSax2
    Set r.contentHandler = h
    Dim lx As New cLex
    r.putProperty "http://xml.org/sax/properties/lexical-handler", lx
    Dim dc As New cDeclH
    r.putProperty "http://xml.org/sax/properties/declaration-handler", dc
    Dim dt As New cDtd
    Set r.dtdHandler = dt
    Dim rs As New cRes
    Set r.entityResolver = rs
    Dim x As String
    x = "<!DOCTYPE root SYSTEM 'ext.dtd' ["
    x = x & "<!ELEMENT root (item)>"
    x = x & "<!ATTLIST root id CDATA #IMPLIED>"
    x = x & "<!ENTITY ent 'hello'>"
    x = x & "<!ENTITY ext SYSTEM 'x.bin' NDATA note>"
    x = x & "<!NOTATION note SYSTEM 'note.bin'>"
    x = x & "]><root id='1'><item>&ent;<!--c--><![CDATA[cd]]></item></root>"
    r.parse x
    Debug.Print "B972-SAX=" & h.Events()
    Debug.Print "B972-LEX=" & lx.Events()
    Debug.Print "B972-DECL=" & dc.Events()
    Debug.Print "B972-DTD=" & dt.Events()
    Debug.Print "B972-RES=" & rs.Events()

    Dim er As New cErr2
    Set r.errorHandler = er
    r.parse "<r><a></r>"
    Debug.Print "B972-ERR=" & er.Events()

    ' ---- reader vtable-style accessors via IDispatch ----
    Dim r2 As Object
    Set r2 = CreateObject("Msxml2.SAXXMLReader.6.0")
    r2.putBaseURL "http://base/"
    r2.putSecureBaseURL "https://sec/"
    Debug.Print "B972-RDR=" & r2.getBaseURL() & "|" & r2.getSecureBaseURL() & "|" & CStr(r2.getContentHandler() Is Nothing) & "|" & CStr(r2.getParent() Is Nothing)

    Dim a As Object
    Set a = CreateObject("Msxml2.SAXAttributes.6.0")
    a.addAttribute "urn:u", "k", "p:k", "CDATA", "v1"
    a.addAttribute "", "q", "q", "CDATA", "v2"
    Debug.Print "B972-ATTR=" & CStr(a.getLength()) & "|" & a.getName(0) & "|" & a.getName(1)

    ' ---- IXTLRuntime methods on DOM nodes ----
    Dim d As Object
    Set d = CreateObject("Msxml2.DOMDocument.6.0")
    d.loadXML "<root><a/><b><c/></b><a/></root>"
    Dim root As Object, a1 As Object, b As Object, c As Object, a2 As Object
    Set root = d.documentElement
    Set a1 = root.childNodes.item(0)
    Set b = root.childNodes.item(1)
    Set c = b.firstChild
    Set a2 = root.childNodes.item(2)
    Debug.Print "B972-RT-UID=" & root.uniqueID(c)
    Debug.Print "B972-RT-DEPTH=" & CStr(root.depth(root)) & "|" & CStr(root.depth(c))
    Debug.Print "B972-RT-CH=" & CStr(root.childNumber(a1)) & "|" & CStr(root.childNumber(b)) & "|" & CStr(root.childNumber(a2)) & "|" & CStr(root.childNumber(c))
    Debug.Print "B972-RT-ABS=" & CStr(root.absoluteChildNumber(b)) & "|" & CStr(root.absoluteChildNumber(a2))
    Debug.Print "B972-RT-ANC=" & CStr(c.ancestorChildNumber("root", c)) & "|" & CStr(c.ancestorChildNumber("b", c)) & "|" & CStr(c.ancestorChildNumber("zz", c))
    Debug.Print "B972-RT-FMT=" & root.formatIndex(3, "01") & "|" & root.formatIndex(12, "1") & "|" & root.formatNumber(1234.5, "#,##0.00") & "|" & root.formatNumber(0.25, "0%")
    Dim dv As Date, tv As Date
    dv = DateSerial(2026, 12, 29)
    tv = TimeSerial(13, 45, 30)
    Debug.Print "B972-RT-DT=" & root.formatDate(dv, "yyyy-MM-dd", Null) & "|" & root.formatTime(tv, "HH:mm:ss", Null)

    ' ---- IMXSchemaDeclHandler ----
    Dim sc As Object
    Set sc = CreateObject("Msxml2.XMLSchemaCache.6.0")
    sc.add "urn:t", "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema' targetNamespace='urn:t'><xs:element name='root' type='xs:string'/><xs:element name='other' type='xs:string'/></xs:schema>"
    Dim sh As New cSch
    Set sc.schemaDeclHandler = sh
    sc.validate
    Debug.Print "B972-SCH=" & sh.Events()

    ' ---- IXMLError.GetErrorInfo (legacy XMLDocument) ----
    Dim ld As Object
    Set ld = CreateObject("Msxml")
    ld.loadXML "<a><b></a>"
    Dim pe As Object
    Set pe = ld.GetErrorInfo()
    Debug.Print "B972-ERRINFO=" & CStr(pe.errorCode <> 0) & "|" & CStr(Len(pe.reason) > 0)

    Debug.Print "B972-DONE"
End Sub
