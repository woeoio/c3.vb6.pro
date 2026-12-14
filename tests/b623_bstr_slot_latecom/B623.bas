Attribute VB_Name = "B623"
Option Explicit

' Fix 380: a String array element assigned from a late-bound read
' (m_Keys.Item(i), a class field Collection) used to be emitted as
'   vb6_BSTR_AssignFromVariant(&VB6_SA_AT(BSTR, KeyArray, i), vb6_ComCallBSTR(...))
' where the store function wants a whole vb6_VARIANT -> C2440 (wchar_t* cannot
' convert). The read already hands back an owned BSTR, so the store is AssignMove.
' A1: keys joined from m_Keys.Item(i)        -> "alpha|beta"
Sub Main()
    Dim o As B623Box

    Set o = New B623Box
    o.Init
    Debug.Print "C3ProbeB623-A1=" & o.Joined
    Debug.Print "C3ProbeB623-DONE"
End Sub