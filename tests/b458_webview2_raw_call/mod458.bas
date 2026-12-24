Attribute VB_Name = "mod458"
Option Explicit

' blade-458 static fixture: compile-only with VBWebView2Impl.tlb.
' Exercises raw client vtable calls on IVBCoreWebView2* (non-dispatch),
' a raw interface-returning property (Settings), string pointers (DocumentTitle),
' and a Collection value flowing through a ParamArray into a Variant SAFEARRAY.
Private m_web As IVBCoreWebView2

Public Sub QueueEvent(ByVal s As String, ParamArray args() As Variant)
    Debug.Print s
End Sub

Private Sub TakePtr(ByVal p As Long)
End Sub

Private Function ProbeCollection(ByVal c As IVbCollection) As Boolean
    ProbeCollection = (c.Item("k") >= 0)
End Function

Public Sub Main()
    Dim col As Collection
    Dim st As IVBCoreWebView2Settings
    Dim s As String
    Dim v As Variant
    Dim b As Boolean
    Dim n As Long
    If Not m_web Is Nothing Then
        TakePtr m_web.DocumentTitle
        s = m_web.Source
        n = m_web.BrowserProcessId
        b = m_web.CanGoBack
        Set st = m_web.Settings
        st.IsScriptEnabled = True
        m_web.Navigate "about:blank"
        m_web.NavigateToString "<html></html>"
        Set col = New Collection
        col.Add "v", "k"
        QueueEvent "ev", col
        b = ProbeCollection(col)
        v = col.Item("k")
        s = CStr(v)
    End If
End Sub