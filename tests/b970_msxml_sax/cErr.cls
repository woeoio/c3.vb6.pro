VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cErr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements MSXML2.IVBSAXErrorHandler
Private m_fatals As Long
Private m_msg As String
Public Property Get Fatals() As Long
    Fatals = m_fatals
End Property
Public Property Get Msg() As String
    Msg = m_msg
End Property
Private Sub IVBSAXErrorHandler_error(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
End Sub
Private Sub IVBSAXErrorHandler_fatalError(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
    m_fatals = m_fatals + 1
    m_msg = strErrorMessage
End Sub
Private Sub IVBSAXErrorHandler_ignorableWarning(oLocator As MSXML2.IVBSAXLocator, strErrorMessage As String, nErrorCode As Long)
End Sub
