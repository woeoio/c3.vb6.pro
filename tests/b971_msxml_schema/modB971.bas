Attribute VB_Name = "modB971"
Option Explicit

Sub Main()
    Dim xsd As String
    xsd = "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema' xmlns:t='urn:t' targetNamespace='urn:t' version='1.0'>"
    xsd = xsd & "<xs:simpleType name='Kind'><xs:restriction base='xs:string'><xs:enumeration value='a'/><xs:enumeration value='b'/></xs:restriction></xs:simpleType>"
    xsd = xsd & "<xs:simpleType name='Code'><xs:restriction base='xs:string'><xs:minLength value='2'/><xs:maxLength value='4'/><xs:pattern value='[A-Z]+'/></xs:restriction></xs:simpleType>"
    xsd = xsd & "<xs:simpleType name='Kind2'><xs:restriction base='t:Kind'><xs:maxLength value='1'/></xs:restriction></xs:simpleType>"
    xsd = xsd & "<xs:element name='root'><xs:complexType><xs:sequence>"
    xsd = xsd & "<xs:element name='item' type='xs:integer' minOccurs='1' maxOccurs='unbounded'/>"
    xsd = xsd & "<xs:element name='kind' type='t:Kind' minOccurs='0'/>"
    xsd = xsd & "</xs:sequence><xs:attribute name='id' type='xs:integer' use='required'/></xs:complexType></xs:element>"
    xsd = xsd & "<xs:attribute name='aid' type='xs:string'/>"
    xsd = xsd & "</xs:schema>"

    Dim sc As Object
    Set sc = CreateObject("Msxml2.XMLSchemaCache.6.0")
    Debug.Print "B971-CACHE-TYPE=" & TypeName(sc)
    sc.add "urn:t", xsd
    Debug.Print "B971-CACHE=" & CStr(sc.length) & "|" & sc.namespaceURI(0) & "|" & sc.get("urn:t").tagName
    sc.validate
    Debug.Print "B971-VALIDATE-OK=True"

    Dim d As Object
    Set d = CreateObject("Msxml2.DOMDocument.6.0")
    Set d.schemas = sc
    Debug.Print "B971-HAS-SCHEMA=" & CStr(Not d.schemas Is Nothing) & "|" & CStr(d.schemas.length)

    Dim s As Object
    Set s = sc.getSchema("urn:t")
    Debug.Print "B971-GETS=" & CStr(Not s Is Nothing) & "|" & CStr(s.itemType) & "|" & s.namespaceURI & "|" & s.targetNamespace & "|" & s.version & "|" & CStr(Len(s.name))
    Debug.Print "B971-GETS-NONE=" & CStr(sc.getSchema("urn:nope") Is Nothing)
    Debug.Print "B971-EL=" & CStr(s.elements.length) & "|" & s.elements.item(0).name & "|" & CStr(s.elements.itemByName("root").itemType) & "|" & s.elements.itemByQName("root", "urn:t").name & "|" & CStr(s.elements.itemByName("zz") Is Nothing) & "|" & CStr(s.elements.item(9) Is Nothing)
    Debug.Print "B971-TYPES=" & CStr(s.types.length) & "|" & s.types.itemByName("Kind").name & "|" & CStr(s.types.itemByName("Kind").itemType) & "|" & s.types.itemByName("Code").name & "|" & CStr(s.types.itemByName("Kind2").itemType)
    Debug.Print "B971-ATTRS=" & CStr(s.attributes.length) & "|" & s.attributes.item(0).name & "|" & CStr(s.attributes.itemByName("aid").itemType)
    Debug.Print "B971-MISC=" & CStr(s.notations.length) & "|" & CStr(s.schemaLocations.length) & "|" & CStr(s.attributeGroups.length) & "|" & CStr(s.modelGroups.length)

    Dim sd As Object
    Set sd = CreateObject("Msxml2.DOMDocument.6.0")
    sd.loadXML xsd
    Dim decl As Object
    Set decl = sc.getDeclaration(sd.getElementsByTagName("xs:element").item(0))
    Debug.Print "B971-DECL=" & CStr(Not decl Is Nothing) & "|" & CStr(decl.itemType) & "|" & decl.name & "|" & CStr(decl.minOccurs) & "|" & CStr(decl.maxOccurs) & "|" & CStr(decl.isReference) & "|" & CStr(decl.isNillable) & "|" & decl.defaultValue
    Debug.Print "B971-DECL-SCHEMA=" & CStr(decl.schema.itemType) & "|" & decl.schema.targetNamespace & "|" & CStr(decl.schema.version)
    Dim ct As Object
    Set ct = decl.type
    Debug.Print "B971-CT=" & CStr(ct.itemType) & "|" & CStr(Len(ct.name)) & "|" & CStr(ct.contentType) & "|" & CStr(ct.isAbstract)
    Dim cm As Object
    Set cm = ct.contentModel
    Debug.Print "B971-CM=" & CStr(cm.itemType) & "|" & CStr(cm.particles.length) & "|" & cm.particles.item(0).name & "|" & cm.particles.item(1).name
    Dim p0 As Object, p1 As Object, ti0 As Object, ti1 As Object, a0 As Object, a0t As Object
    Set p0 = cm.particles.item(0)
    Set p1 = cm.particles.item(1)
    Set ti0 = p0.type
    Set ti1 = p1.type
    Debug.Print "B971-P0=" & p0.name & "|" & CStr(p0.minOccurs) & "|" & CStr(p0.maxOccurs) & "|" & CStr(ti0.itemType) & "|" & ti0.name & "|" & CStr(ti0.isValid("5")) & "|" & CStr(ti0.isValid("x"))
    Debug.Print "B971-P1=" & p1.name & "|" & CStr(p1.minOccurs) & "|" & CStr(p1.maxOccurs) & "|" & CStr(ti1.itemType) & "|" & ti1.name
    Set a0 = ct.attributes.item(0)
    Set a0t = a0.type
    Debug.Print "B971-CTATTR=" & CStr(ct.attributes.length) & "|" & a0.name & "|" & CStr(a0.use) & "|" & a0t.name

    Dim k As Object, c As Object, k2 As Object
    Set k = s.types.itemByName("Kind")
    Debug.Print "B971-ST-KIND=" & CStr(k.variety) & "|" & CStr(k.baseTypes.length) & "|" & CStr(k.enumeration.length) & "|" & k.enumeration.item(0) & "|" & k.enumeration.item(1) & "|" & CStr(k.isValid("a")) & "|" & CStr(k.isValid("z"))
    Debug.Print "B971-ST-SCHEMA=" & CStr(k.schema.itemType) & "|" & k.schema.namespaceURI
    Set c = s.types.itemByName("Code")
    Debug.Print "B971-ST-CODE=" & CStr(c.minLength) & "|" & CStr(c.maxLength) & "|" & CStr(c.patterns.length) & "|" & c.patterns.item(0) & "|" & CStr(c.isValid("AB")) & "|" & CStr(c.isValid("A")) & "|" & CStr(c.isValid("ABCDE"))
    Set k2 = s.types.itemByName("Kind2")
    Debug.Print "B971-ST-KIND2=" & CStr(k2.baseTypes.length) & "|" & k2.baseTypes.item(0).name & "|" & CStr(k2.baseTypes.item(0).itemType) & "|" & CStr(k2.maxLength) & "|" & CStr(k2.isValid("a")) & "|" & CStr(k2.isValid("z"))

    Dim v As Object
    Set v = CreateObject("Msxml2.DOMDocument.6.0")
    v.validateOnParse = True
    Set v.schemas = sc
    Dim ok As Boolean
    ok = v.loadXML("<root id='5'><item>1</item><item>2</item><kind>a</kind></root>")
    Debug.Print "B971-VOP-OK=" & CStr(ok) & "|" & CStr(v.parseError.errorCode)
    ok = v.loadXML("<root><item>1</item></root>")
    Debug.Print "B971-VOP-ATTR=" & CStr(ok) & "|" & CStr(v.parseError.errorCode <> 0) & "|" & v.parseError.reason
    ok = v.loadXML("<root id='5'><item>x</item></root>")
    Debug.Print "B971-VOP-INT=" & CStr(ok) & "|" & v.parseError.reason
    ok = v.loadXML("<root id='abc'><item>1</item></root>")
    Debug.Print "B971-VOP-AINT=" & CStr(ok) & "|" & v.parseError.reason
    ok = v.loadXML("<root id='5'><item>1</item><kind>z</kind></root>")
    Debug.Print "B971-VOP-ENUM=" & CStr(ok) & "|" & v.parseError.reason
    ok = v.loadXML("<root id='5'><item>1</item><bogus/></root>")
    Debug.Print "B971-VOP-EXTRA=" & CStr(ok) & "|" & v.parseError.reason
    ok = v.loadXML("<root id='5'></root>")
    Debug.Print "B971-VOP-MISS=" & CStr(ok) & "|" & v.parseError.reason

    Dim dv As Object, pe As Object
    Set dv = CreateObject("Msxml2.DOMDocument.6.0")
    Set dv.schemas = sc
    dv.loadXML "<root id='5'><item>1</item></root>"
    Set pe = dv.validate()
    Debug.Print "B971-VALID=" & CStr(pe.errorCode) & "|" & CStr(Len(pe.reason))
    dv.loadXML "<root id='5'><item>1</item><bogus/></root>"
    Set pe = dv.validate()
    Debug.Print "B971-VALID-BAD=" & CStr(pe.errorCode <> 0) & "|" & pe.reason
    dv.loadXML "<root id='5'><item>1</item><bogus/></root>"
    Set pe = dv.validateNode(dv.documentElement)
    Debug.Print "B971-VNODE-BAD=" & CStr(pe.errorCode <> 0) & "|" & pe.reason
    dv.loadXML "<root id='5'><item>1</item></root>"
    Set pe = dv.validateNode(dv.documentElement)
    Debug.Print "B971-VNODE-OK=" & CStr(pe.errorCode) & "|" & CStr(Len(pe.reason))

    Dim sc2 As Object
    Set sc2 = CreateObject("Msxml2.XMLSchemaCache.6.0")
    sc2.add "urn:bad", "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'><xs:element/></xs:schema>"
    On Error Resume Next
    Err.Clear
    sc2.validate
    Dim e1 As Long
    e1 = Err.Number
    On Error GoTo 0
    Debug.Print "B971-SCV-BAD=" & CStr(e1 <> 0)

    Dim sc3 As Object
    Set sc3 = CreateObject("Msxml2.XMLSchemaCache.6.0")
    sc3.add "urn:bad2", "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'><xs:element name='e' type='xs:Nope'/></xs:schema>"
    On Error Resume Next
    Err.Clear
    sc3.validate
    Dim e2 As Long
    e2 = Err.Number
    On Error GoTo 0
    Debug.Print "B971-SCV-TYPE=" & CStr(e2 <> 0)

    Debug.Print "B971-DONE"
End Sub
