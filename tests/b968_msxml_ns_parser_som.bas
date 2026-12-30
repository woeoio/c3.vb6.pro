Attribute VB_Name = "ModB968"
' b968 fixture: MXNamespaceManager + XMLParser + legacy MSXML 1.0 SOM (Msxml)
' Pure local / deterministic (no network, no external runtime).
Option Explicit

Sub Main()
    ' ---- MXNamespaceManager (Msxml2.MXNamespaceManager.6.0) ----
    Dim ns As Object, pf As Object, pfx As Variant
    Set ns = CreateObject("Msxml2.MXNamespaceManager.6.0")
    Debug.Print "B968-NS-TYPE=" & TypeName(ns)
    Debug.Print "B968-NS-OVR=" & CStr(ns.allowOverride)
    Debug.Print "B968-NS-XML=" & ns.getURI("xml")
    Debug.Print "B968-NS-NONE-VT=" & CStr(VarType(ns.getURI("zz")))
    ns.pushContext
    ns.declarePrefix "p", "urn:one"
    ns.declarePrefix "q", "urn:two"
    Debug.Print "B968-NS-URI=" & ns.getURI("p") & "|" & ns.getURI("q")
    Set pf = ns.getDeclaredPrefixes
    Debug.Print "B968-NS-DECL=" & CStr(pf.length) & "|" & pf.item(0) & "|" & pf.item(1) & "|" & pf.item(2)
    Set pf = ns.getPrefixes("urn:one")
    Debug.Print "B968-NS-PREF=" & CStr(pf.length) & "|" & pf.item(0)
    Dim cnt As Long, s As String
    cnt = 0
    s = ""
    For Each pfx In pf
        cnt = cnt + 1
        s = s & CStr(pfx)
    Next pfx
    Debug.Print "B968-NS-EACH=" & CStr(cnt) & "|" & s
    ns.popContext
    Debug.Print "B968-NS-POP-VT=" & CStr(VarType(ns.getURI("p")))

    Dim doc As Object, el As Object, ch As Object
    Set doc = CreateObject("Msxml2.DOMDocument.6.0")
    doc.loadXML "<r xmlns:p='urn:one'><c xmlns:q='urn:two' p:a='1'/></r>"
    Set el = doc.documentElement
    ns.pushNodeContext el, True
    Debug.Print "B968-NS-NODE=" & ns.getURI("p") & "|" & CStr(VarType(ns.getURI("q")))
    Set ch = el.firstChild
    Debug.Print "B968-NS-FROM=" & ns.getURIFromNode("p", el) & "|" & CStr(VarType(ns.getURIFromNode("q", el))) & "|" & ns.getURIFromNode("q", ch)
    ns.popContext
    ns.allowOverride = False
    ns.pushContext
    ns.declarePrefix "p", "urn:one"
    On Error Resume Next
    Err.Clear
    ns.declarePrefix "p", "urn:two"
    Dim e1 As Long
    e1 = Err.Number
    On Error GoTo 0
    Debug.Print "B968-NS-OVR2=" & CStr(e1 <> 0) & "|" & ns.getURI("p")
    ns.popContext

    ' ---- legacy MSXML 1.0 SOM (Msxml / XMLDocumentClass) ----
    Dim ld As Object, le As Object, le2 As Object, la As Object, at As Object, tn As Object
    Set ld = CreateObject("Msxml")
    Debug.Print "B968-SOM-TYPE=" & TypeName(ld)
    Debug.Print "B968-SOM-VER=" & ld.version & "|" & ld.charset & "|" & CStr(ld.readyState)
    Set le = ld.createElement(0, "root")
    Debug.Print "B968-SOM-TAG=" & le.tagName & "|" & CStr(le.type) & "|" & CStr(le.parent Is Nothing)
    Debug.Print "B968-SOM-ROOT=" & ld.root.tagName
    le.setAttribute "id", "7"
    Debug.Print "B968-SOM-ATTR=" & le.getAttribute("id") & "|" & CStr(VarType(le.getAttribute("zz")))
    Set la = le.attributes
    Debug.Print "B968-SOM-ALEN=" & CStr(la.length) & "|" & la.item(0).name & "|" & la.item(0).value & "|" & la.item("id").value
    Dim cc As Long
    cc = 0
    For Each at In la
        cc = cc + 1
    Next at
    Debug.Print "B968-SOM-EACH=" & CStr(cc)
    Set le2 = ld.createElement(0, "item")
    le2.text = "hello"
    le.addChild le2
    Debug.Print "B968-SOM-KIDS=" & CStr(le.children.length) & "|" & le.children.item(0).tagName & "|" & le.children.item(0).text & "|" & le.text
    Debug.Print "B968-SOM-KID2=" & le.children.item("item").text
    Set tn = ld.createElement(1, "zz")
    Debug.Print "B968-SOM-TXT=" & CStr(tn.type) & "|" & tn.text
    le.removeChild le2
    Debug.Print "B968-SOM-RM=" & CStr(le.children Is Nothing) & "|" & CStr(le.text = "")
    le.removeAttribute "id"
    Debug.Print "B968-SOM-RMA=" & CStr(VarType(le.getAttribute("id")))

    Dim ld2 As Object, okx As Boolean
    Set ld2 = CreateObject("Msxml")
    okx = ld2.loadXML("<a b='2'><c>t</c></a>")
    Debug.Print "B968-SOM-LX=" & CStr(okx) & "|" & ld2.root.tagName & "|" & ld2.root.getAttribute("b") & "|" & ld2.root.children.item(0).text

    ' ---- XMLParser (C3 IDispatch surface) ----
    Dim xp As Object, okp As Boolean
    Set xp = CreateObject("Msxml2.XMLParser.3.0")
    Debug.Print "B968-XP-TYPE=" & TypeName(xp) & "|" & xp.version
    okp = xp.parse("<r><a>1</a></r>")
    Debug.Print "B968-XP-PARSE=" & CStr(okp) & "|" & xp.documentElement.tagName & "|" & xp.documentElement.selectSingleNode("//a").text
    okp = xp.parse("<r><a></r>")
    Debug.Print "B968-XP-ERR=" & CStr(okp) & "|" & CStr(xp.errorCode <> 0) & "|" & xp.readyState & "|" & CStr(xp.line > 0)
    Debug.Print "B968-DONE"
End Sub
