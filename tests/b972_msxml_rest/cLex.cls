VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cLex"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXLexicalHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IVBSAXLexicalHandler_startDTD(strName As String, strPublicId As String, strSystemId As String)
    m_ev = m_ev & "DTD(" & strName & "|" & strPublicId & "|" & strSystemId & ");"
End Sub
Private Sub IVBSAXLexicalHandler_endDTD()
    m_ev = m_ev & "ENDDTD;"
End Sub
Private Sub IVBSAXLexicalHandler_startEntity(strName As String)
    m_ev = m_ev & "ENT(" & strName & ");"
End Sub
Private Sub IVBSAXLexicalHandler_endEntity(strName As String)
    m_ev = m_ev & "ENDENT(" & strName & ");"
End Sub
Private Sub IVBSAXLexicalHandler_startCDATA()
    m_ev = m_ev & "CDS;"
End Sub
Private Sub IVBSAXLexicalHandler_endCDATA()
    m_ev = m_ev & "CDE;"
End Sub
Private Sub IVBSAXLexicalHandler_comment(strChars As String)
    m_ev = m_ev & "CMT(" & strChars & ");"
End Sub
