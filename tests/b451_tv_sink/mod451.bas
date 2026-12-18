Attribute VB_Name = "mod451"
Option Explicit

' The native fake COM server. Its parameter is typed as the typelib pure-vtable
' sink interface, so when we pass a cSink class instance the bridge hands it the
' canonical thin IUnknown pointer (vb6_tv_thin_cSink) -- precisely the pointer an
' external server such as WebView2Loader receives. The DLL then does the real
' COM work: QueryInterface({4E8A3389-...}) -> call the Invoke vtable slot ->
' refcount balance, all on the thin pointer.
Private Declare Sub FakeSrv Lib "b451host" (x As IVBWebView2CreateEnvironmentCompletedHandler)

Sub Main()
    Dim o As cSink
    Set o = New cSink
    FakeSrv o
    Debug.Print "INVOKED=" & o.InvokeCount()
    Set o = Nothing
End Sub
