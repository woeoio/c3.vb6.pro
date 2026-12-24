VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSink"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Implements IVBWebView2CreateEnvironmentCompletedHandler

' ---- blade-451 headless fake-server fixture ----
' cSink Implements one typelib pure-vtable sink interface
' (IVBWebView2CreateEnvironmentCompletedHandler, IID {4E8A3389-...}, dual=0
' dispatch=0, single method Invoke(errorCode, createdEnvironment) at vtable
' slot 3). A native server obtains cSink's canonical thin COM pointer through a
' module-level Declare whose parameter is typed as that sink interface -- the
' bridge routes the class-instance argument through vb6_tv_thin_cSink (exactly
' the pvCreateWebView2Environment -> CreateCoreWebView2EnvironmentWithOptions
' route) -- then QueryInterfaces the real IID and calls the Invoke slot. That
' raw vtable Invoke must trans-call back into the VB _Invoke implementation
' below, which increments m_nInvoke so the test can assert control truly
' entered VB (stronger than the [C3_INVOKE] stderr trace alone).
Private m_nInvoke As Long

Public Function InvokeCount() As Long
    InvokeCount = m_nInvoke
End Function

Private Sub IVBWebView2CreateEnvironmentCompletedHandler_Invoke(ByVal hResult As Long, ByVal createdEnvironment As IVBCoreWebView2Environment)
    m_nInvoke = m_nInvoke + 1
End Sub
