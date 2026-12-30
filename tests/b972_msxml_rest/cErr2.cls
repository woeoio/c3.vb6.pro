VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cErr2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXErrorHandler
Private m_ev As String
Public Function Events() As String
    Events = m_ev
End Function
Private Sub IVBSAXErrorHandler_error(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
    m_ev = m_ev & "ERR(" & strErrorMessage & ");"
End Sub
Private Sub IVBSAXErrorHandler_fatalError(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
    m_ev = m_ev & "FATAL(" & CStr(oLocator.lineNumber) & "|" & CStr(nErrorCode <> 0) & ");"
End Sub
Private Sub IVBSAXErrorHandler_ignorableWarning(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
    m_ev = m_ev & "WARN(" & strErrorMessage & ");"
End Sub
