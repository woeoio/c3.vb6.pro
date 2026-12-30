VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXEntityResolver
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Function IVBSAXEntityResolver_resolveEntity(strPublicId As String, strSystemId As String) As Object
    m_ev = m_ev & "RES(" & strPublicId & "|" & strSystemId & ");"
    Set IVBSAXEntityResolver_resolveEntity = Nothing
End Function
