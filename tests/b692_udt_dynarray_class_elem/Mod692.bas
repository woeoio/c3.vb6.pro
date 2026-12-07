Attribute VB_Name = "Mod692"
Option Explicit

' b692: UDT dynamic-array member whose element is a project class.
' The two shapes must both dispatch early-bound:
'   1) With m_Cache(0) ... .items(0).SetValue 41     (Friend -> late binding dies)
'   2) m_Cache(0).items(0).GetValue()                (non-With chain)
Sub Main()
    Dim h As Cls692Holder
    Set h = New Cls692Holder
    h.Init
    Debug.Print "B692-SET=" & CStr(h.ReadBack())
    Debug.Print "B692-DONE"
End Sub
