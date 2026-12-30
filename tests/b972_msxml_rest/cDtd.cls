VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDtd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXDTDHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IVBSAXDTDHandler_notationDecl(strName As String, strPublicId As String, strSystemId As String)
    m_ev = m_ev & "NOT(" & strName & "|" & strPublicId & "|" & strSystemId & ");"
End Sub
Private Sub IVBSAXDTDHandler_unparsedEntityDecl(strName As String, strPublicId As String, strSystemId As String, strNotationName As String)
    m_ev = m_ev & "UNP(" & strName & "|" & strPublicId & "|" & strSystemId & "|" & strNotationName & ");"
End Sub
