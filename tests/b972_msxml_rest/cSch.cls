VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cSch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IMXSchemaDeclHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IMXSchemaDeclHandler_schemaElementDecl(oSchemaElement As MSXML2.ISchemaElement)
    m_ev = m_ev & oSchemaElement.name & ":" & CStr(oSchemaElement.itemType) & ";"
End Sub
