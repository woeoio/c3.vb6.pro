Option Explicit

' b966: XPath/XSLT 扩展 (函数/轴/长度判据修正 + xsl:sort/key/include/import)
Sub Main()
    Dim xd As Object
    Set xd = CreateObject("Msxml2.DOMDocument")
    xd.async = False
    xd.loadXML "<root><item id='1' v='10'/><item id='2' v='5'/><item id='3' v='20'/></root>"
    Debug.Print "B966-SLEN=" & CStr(xd.selectNodes("//item[string-length(@id)=1]").length)
    Debug.Print "B966-NORM=" & CStr(xd.selectNodes("//item[normalize-space(@v)='5']").length)
    Debug.Print "B966-FOLLOW-SIB=" & CStr(xd.selectNodes("//item[@id='1']/following-sibling::item").length)
    Debug.Print "B966-PREC-SIB=" & CStr(xd.selectNodes("//item[@id='3']/preceding-sibling::item").length)
    Debug.Print "B966-ANC-OR-SELF=" & CStr(xd.selectNodes("//item[@id='2']/ancestor-or-self::*").length)
    Debug.Print "B966-FOLLOWING=" & CStr(xd.selectNodes("//item[@id='1']/following::item").length)
    Debug.Print "B966-PRECEDING=" & CStr(xd.selectNodes("//item[@id='3']/preceding::item").length)

    Dim xs As Object
    Set xs = CreateObject("Msxml2.DOMDocument")
    xs.async = False
    xs.loadXML "<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform' version='1.0'>" & _
        "<xsl:key name='byid' match='item' use='@id'/>" & _
        "<xsl:output method='text'/>" & _
        "<xsl:template match='/'>" & _
        "SUM=<xsl:value-of select='sum(//item/@v)'/>|" & _
        "FL=<xsl:value-of select='floor(3.7)'/>,<xsl:value-of select='ceiling(3.2)'/>,<xsl:value-of select='round(2.5)'/>|" & _
        "TR=<xsl:value-of select=""translate('abc','abc','xyz')""/>|" & _
        "SB=<xsl:value-of select=""substring-before('a-b','-')""/>,<xsl:value-of select=""substring-after('a-b','-')""/>|" & _
        "LEN=<xsl:value-of select=""string-length('hello')""/>|" & _
        "NRM=<xsl:value-of select=""normalize-space('  a   b  ')""/>|" & _
        "SORT=<xsl:for-each select='//item'><xsl:sort select='@v' data-type='number'/><xsl:value-of select='@id'/>,</xsl:for-each>|" & _
        "SORTD=<xsl:for-each select='//item'><xsl:sort select='@v' data-type='number' order='descending'/><xsl:value-of select='@id'/>,</xsl:for-each>|" & _
        "KEY=<xsl:for-each select=""key('byid','2')""><xsl:value-of select='@v'/></xsl:for-each>" & _
        "</xsl:template></xsl:stylesheet>"
    Debug.Print "B966-XSL=" & xd.transformNode(xs)

    Dim base As String
    base = App.Path
    Dim incDoc As Object
    Set incDoc = CreateObject("Msxml2.DOMDocument")
    incDoc.async = False
    incDoc.loadXML "<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform' version='1.0'>" & _
        "<xsl:template match='item'><xsl:value-of select='@id'/></xsl:template></xsl:stylesheet>"
    incDoc.save base & "\b966_inc.xsl"
    Dim impDoc As Object
    Set impDoc = CreateObject("Msxml2.DOMDocument")
    impDoc.async = False
    impDoc.loadXML "<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform' version='1.0'>" & _
        "<xsl:template match='item'>I<xsl:value-of select='@id'/></xsl:template></xsl:stylesheet>"
    impDoc.save base & "\b966_imp.xsl"

    Dim mainDoc As Object
    Set mainDoc = CreateObject("Msxml2.DOMDocument")
    mainDoc.async = False
    mainDoc.loadXML "<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform' version='1.0'>" & _
        "<xsl:include href='b966_inc.xsl'/>" & _
        "<xsl:output method='text'/>" & _
        "<xsl:template match='/'><xsl:for-each select='//item'><xsl:apply-templates select='.'/></xsl:for-each></xsl:template></xsl:stylesheet>"
    mainDoc.save base & "\b966_main.xsl"
    Dim xslFile As Object
    Set xslFile = CreateObject("Msxml2.DOMDocument")
    xslFile.async = False
    xslFile.load base & "\b966_main.xsl"
    Debug.Print "B966-INCLUDE=" & xd.transformNode(xslFile)

    Dim main2 As Object
    Set main2 = CreateObject("Msxml2.DOMDocument")
    main2.async = False
    main2.loadXML "<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform' version='1.0'>" & _
        "<xsl:import href='b966_imp.xsl'/>" & _
        "<xsl:output method='text'/>" & _
        "<xsl:template match='item'>M<xsl:value-of select='@id'/></xsl:template>" & _
        "<xsl:template match='/'><xsl:for-each select='//item'><xsl:apply-templates select='.'/></xsl:for-each></xsl:template></xsl:stylesheet>"
    main2.save base & "\b966_main2.xsl"
    Dim xslFile2 As Object
    Set xslFile2 = CreateObject("Msxml2.DOMDocument")
    xslFile2.async = False
    xslFile2.load base & "\b966_main2.xsl"
    Debug.Print "B966-IMPORT=" & xd.transformNode(xslFile2)

    Debug.Print "B966-DONE"
End Sub