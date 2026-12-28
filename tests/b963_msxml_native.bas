Attribute VB_Name = "B963MsxmlNative"
' b963: native MSXML object model regression fixture (DOM / XPath / parseError /
' XSLT / XMLHTTP / ServerXMLHTTP / XMLSchemaCache / MXXMLWriter), version-agnostic.
Option Explicit

Sub Main()
    Dim d As Object, n As Object, nl As Object, el As Object, at As Object, t As Object
    Set d = CreateObject("Msxml2.DOMDocument.3.0")
    Debug.Print "B963-TYPE=" & TypeName(d)
    d.async = False
    d.validateOnParse = False
    Debug.Print "B963-LOAD=" & CStr(d.loadXML("<root><item id='1'>one</item><item id='2'>two<sub/></item></root>"))
    Debug.Print "B963-ROOT=" & d.documentElement.tagName & "|" & d.documentElement.nodeName & "|" & CStr(d.documentElement.nodeType)
    Set nl = d.selectNodes("//item")
    Debug.Print "B963-NL=" & CStr(nl.length) & "|" & nl.item(0).text & "|" & nl(1).text
    Set n = d.selectSingleNode("//item[@id='2']")
    Debug.Print "B963-XP=" & n.text & "|" & n.getAttribute("id") & "|" & CStr(IsNull(n.getAttribute("missing")))
    Set at = n.getAttributeNode("id")
    Debug.Print "B963-AT=" & at.nodeName & "|" & at.value & "|" & CStr(at.nodeType)
    Set nl = d.getElementsByTagName("item")
    Debug.Print "B963-GEBTN=" & CStr(nl.length)
    Dim cnt As Long, ch As Object
    cnt = 0
    For Each ch In d.documentElement.childNodes
        If ch.nodeType = 1 Then cnt = cnt + 1
    Next ch
    Debug.Print "B963-EACH=" & CStr(cnt)

    Set el = d.createElement("added")
    el.setAttribute "k", "v"
    Set t = d.createTextNode("hello & <world>")
    el.appendChild t
    d.documentElement.appendChild el
    Debug.Print "B963-ADD=" & el.xml & "|" & d.documentElement.lastChild.tagName & "|" & d.documentElement.lastChild.text
    Debug.Print "B963-TEXT-ESC=" & d.selectSingleNode("//added").text

    d.loadXML "<r xmlns:p='urn:my'><p:a>1</p:a><b>2</b></r>"
    d.setProperty "SelectionNamespaces", "xmlns:p='urn:my'"
    Set n = d.selectSingleNode("//p:a")
    Debug.Print "B963-NS=" & n.text & "|" & n.namespaceURI & "|" & n.baseName & "|" & n.prefix

    Dim bad As Object
    Set bad = CreateObject("Msxml2.DOMDocument.6.0")
    Debug.Print "B963-BAD-TYPE=" & TypeName(bad)
    Debug.Print "B963-BAD-LOAD=" & CStr(bad.loadXML("<a><b></a>"))
    Debug.Print "B963-BAD-ERR=" & CStr(bad.parseError.errorCode <> 0) & "|" & CStr(Len(bad.parseError.reason) > 0) & "|" & CStr(bad.parseError.line)

    Dim d2 As Object, d3 As Object, d4 As Object
    Set d2 = CreateObject("Msxml2.DOMDocument")
    Set d3 = CreateObject("Msxml2.DOMDocument.6.0")
    Set d4 = CreateObject("Microsoft.XMLDOM")
    Debug.Print "B963-VERS=" & TypeName(d2) & "|" & TypeName(d3) & "|" & TypeName(d4) & "|" & CStr(d4.loadXML("<x/>"))

    Dim xsl As Object, proc As Object, tpl As Object, xout As String
    Set xsl = CreateObject("Msxml2.DOMDocument.3.0")
    xsl.loadXML "<xsl:stylesheet version='1.0' xmlns:xsl='http://www.w3.org/1999/XSL/Transform'><xsl:output method='xml' omit-xml-declaration='yes'/><xsl:template match='/'><out><xsl:for-each select='//item'><v><xsl:value-of select='@id'/>:<xsl:value-of select='.'/></v></xsl:for-each></out></xsl:template></xsl:stylesheet>"
    d.loadXML "<root><item id='1'>one</item><item id='2'>two</item></root>"
    xout = d.transformNode(xsl)
    Debug.Print "B963-XSL-TN=" & xout
    Set tpl = CreateObject("Msxml2.XSLTemplate.3.0")
    Set tpl.stylesheet = xsl
    Set proc = tpl.createProcessor()
    proc.input = d
    Dim xr As Boolean
    xr = proc.transform()
    Debug.Print "B963-XSL-TR=" & CStr(xr) & "|" & proc.output

    Dim w As Object
    Set w = CreateObject("Msxml2.MXXMLWriter.3.0")
    w.omitXMLDeclaration = True
    w.startDocument
    w.startElement "", "w", "w", Nothing
    w.startElement "", "c", "c", Nothing
    w.characters "hi"
    w.endElement "", "c", "c"
    w.endElement "", "w", "w"
    Debug.Print "B963-WRITER=" & w.output

    Dim fpath As String
    fpath = Environ$("TEMP") & "\b963_msxml_tmp.xml"
    d.loadXML "<root><item id='7'>seven</item></root>"
    d.save fpath
    Dim dl As Object, ok1 As Long, ok2 As Long
    Set dl = CreateObject("Msxml2.DOMDocument.3.0")
    ok1 = dl.load(fpath)
    Debug.Print "B963-FILE=" & CStr(ok1) & "|" & dl.selectSingleNode("//item").text & "|" & dl.documentElement.tagName
    Dim dm As Object
    Set dm = CreateObject("Msxml2.DOMDocument.3.0")
    ok2 = dm.load("Z://no_such_b963.xml")
    Debug.Print "B963-MISSING=" & CStr(ok2) & "|" & CStr(dm.parseError.errorCode <> 0)

    Dim sc As Object
    Set sc = CreateObject("Msxml2.XMLSchemaCache.3.0")
    sc.add "urn:s", "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'/>"
    Debug.Print "B963-SCHEMA=" & CStr(sc.length) & "|" & sc.namespaceURI(0) & "|" & CStr(Not sc.get("urn:s") Is Nothing)

    Dim url As String
    url = Command$
    If Len(url) = 0 Then url = "http://127.0.0.1:8770"
    Dim x As Object
    Set x = CreateObject("Msxml2.XMLHTTP.3.0")
    x.Open "GET", url & "/text", False
    x.send
    Debug.Print "B963-XHR=" & CStr(x.status) & "|" & x.statusText & "|" & x.responseText & "|" & CStr(x.readyState) & "|" & x.getResponseHeader("X-B962-R")
    Dim b() As Byte
    b() = x.responseBody
    Debug.Print "B963-XHR-BODY=" & CStr(UBound(b) - LBound(b) + 1) & "|" & CStr(b(0)) & "|" & CStr(b(1))
    Dim xa As Object
    Set xa = CreateObject("Msxml2.XMLHTTP")
    xa.Open "GET", url & "/text", True
    xa.send
    Do While xa.readyState <> 4
        DoEvents
    Loop
    Debug.Print "B963-XHR-ASYNC=" & CStr(xa.status) & "|" & xa.responseText
    Dim sx As Object
    Set sx = CreateObject("Msxml2.ServerXMLHTTP.3.0")
    sx.Open "POST", url & "/echo", False
    sx.setRequestHeader "X-B962", "msxml"
    sx.send "ping"
    Debug.Print "B963-SXHR=" & CStr(sx.status) & "|" & sx.responseText
    Dim xm As Object
    Set xm = CreateObject("Microsoft.XMLHTTP")
    xm.Open "GET", url & "/xml", False
    xm.send
    Debug.Print "B963-XHR-XML=" & CStr(xm.status) & "|" & xm.responseXML.documentElement.tagName & "|" & xm.responseXML.selectSingleNode("//v").text
    Debug.Print "B963-DONE"
End Sub
