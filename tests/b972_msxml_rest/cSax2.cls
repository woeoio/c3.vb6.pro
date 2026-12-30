VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cSax2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXContentHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IVBSAXContentHandler_startDocument()
    m_ev = m_ev & "S"
End Sub
Private Sub IVBSAXContentHandler_endDocument()
    m_ev = m_ev & "E"
End Sub
Private Sub IVBSAXContentHandler_startElement(strNamespaceURI As String, strLocalName As String, strQName As String, oAttributes As MSXML2.IVBSAXAttributes)
    m_ev = m_ev & "[" & strQName
    Dim i As Long
    For i = 0 To oAttributes.length - 1
        m_ev = m_ev & " " & oAttributes.getQName(i) & "=" & oAttributes.getValue(i)
    Next i
    m_ev = m_ev & "]"
End Sub
Private Sub IVBSAXContentHandler_endElement(strNamespaceURI As String, strLocalName As String, strQName As String)
    m_ev = m_ev & "[/" & strQName & "]"
End Sub
Private Sub IVBSAXContentHandler_characters(strChars As String)
    m_ev = m_ev & "{" & strChars & "}"
End Sub
Private Sub IVBSAXContentHandler_processingInstruction(strTarget As String, strData As String)
    m_ev = m_ev & "<?" & strTarget & ":" & strData & "?>"
End Sub
