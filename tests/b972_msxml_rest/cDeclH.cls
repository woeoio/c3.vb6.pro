VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cDeclH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXDeclHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IVBSAXDeclHandler_elementDecl(strName As String, strModel As String)
    m_ev = m_ev & "EL(" & strName & "|" & strModel & ");"
End Sub
Private Sub IVBSAXDeclHandler_attributeDecl(strElementName As String, strAttributeName As String, strType As String, strValueDefault As String, strValue As String)
    m_ev = m_ev & "AT(" & strElementName & "|" & strAttributeName & "|" & strType & "|" & strValueDefault & "|" & strValue & ");"
End Sub
Private Sub IVBSAXDeclHandler_internalEntityDecl(strName As String, strValue As String)
    m_ev = m_ev & "IE(" & strName & "|" & strValue & ");"
End Sub
Private Sub IVBSAXDeclHandler_externalEntityDecl(strName As String, strPublicId As String, strSystemId As String)
    m_ev = m_ev & "EE(" & strName & "|" & strPublicId & "|" & strSystemId & ");"
End Sub
