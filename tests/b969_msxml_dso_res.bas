Attribute VB_Name = "ModB969"
' b969 fixture: DSOControl (IDSOControl) + res:// URLs (XMLHTTP / ServerXMLHTTP / DOMDocument.load)
' Pure local / deterministic (no network, no external runtime).
Option Explicit

Sub Main()
    Dim fpath As String
    fpath = Environ$("TEMP") & "\b969_res_probe.xml"
    Dim d As Object
    Set d = CreateObject("Msxml2.DOMDocument.6.0")
    d.loadXML "<root><item id='1'>one</item><item id='2'>two</item></root>"
    d.save fpath
    Dim dchk As Object, okc As Boolean
    Set dchk = CreateObject("Msxml2.DOMDocument.6.0")
    okc = dchk.load(fpath)
    Debug.Print "B969-SAVE=" & CStr(okc) & "|" & dchk.documentElement.tagName

    ' res:// via XMLHTTP (sync)
    Dim x As Object
    Set x = CreateObject("Msxml2.XMLHTTP.6.0")
    x.open "GET", "res://" & fpath, False
    x.send
    Debug.Print "B969-RES-STATUS=" & CStr(x.status) & "|" & x.statusText
    Debug.Print "B969-RES-TEXT=" & CStr(InStr(1, x.responseText, "<root>") > 0)
    Dim b() As Byte
    b() = x.responseBody
    Debug.Print "B969-RES-BODY=" & CStr(UBound(b) - LBound(b) + 1 > 0) & "|" & CStr(b(0) = 60)

    ' res:/// form + ServerXMLHTTP
    Dim sx As Object
    Set sx = CreateObject("Msxml2.ServerXMLHTTP.6.0")
    sx.open "GET", "res:///" & fpath, False
    sx.send
    Debug.Print "B969-RES3=" & CStr(sx.status) & "|" & CStr(InStr(1, sx.responseText, "<root>") > 0)

    ' DOMDocument.load res://
    Dim d2 As Object, okd As Boolean
    Set d2 = CreateObject("Msxml2.DOMDocument.6.0")
    okd = d2.load("res://" & fpath)
    Debug.Print "B969-DOM-LOAD=" & CStr(okd) & "|" & d2.documentElement.tagName & "|" & d2.selectSingleNode("//item[@id='2']").text

    ' DSOControl (IDSOControl)
    Dim dso As Object
    Set dso = CreateObject("Msxml2.DSOControl.3.0")
    Debug.Print "B969-DSO-TYPE=" & TypeName(dso)
    Debug.Print "B969-DSO-INIT=" & CStr(dso.readyState) & "|" & CStr(dso.JavaDSOCompatible)
    Set dso.XMLDocument = d
    Debug.Print "B969-DSO-DOC=" & CStr(Not (dso.XMLDocument Is Nothing)) & "|" & dso.XMLDocument.documentElement.tagName & "|" & CStr(dso.readyState)
    dso.JavaDSOCompatible = True
    Debug.Print "B969-DSO-JAVA=" & CStr(dso.JavaDSOCompatible)
    Set dso.XMLDocument = Nothing
    Debug.Print "B969-DSO-CLEAR=" & CStr(dso.XMLDocument Is Nothing) & "|" & CStr(dso.readyState)
    Debug.Print "B969-DONE"
End Sub
