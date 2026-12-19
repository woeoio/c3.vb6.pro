Attribute VB_Name = "mod461"
Option Explicit

' blade-461: external raw vtable caller -> v6t combinator table slot 7/8 with
' ByRef Currency (VB6 native ABI = pointer to 8-byte scaled int64, proven by
' ai/probes/currency_byref_abi on real VB6Mini). The trampoline must unscale
' into the VB body, and write the body's edit back as a scaled integer.

Private Declare Sub RawCur Lib "b461host" (ByVal pObj As Long)

Sub Main()
    Dim cc As CSink
    Set cc = New CSink
    Dim o As ICur
    Set o = cc

    ' 1) VB direct-call regression (normal COM path, must be untouched)
    Dim v As Currency
    v = 5@
    o.M3 1, v
    Debug.Print "VBV=" & v

    ' 2) raw external call through the combinator table
    Dim p As Long
    p = ObjPtr(o)
    If p <> 0 Then Debug.Print "PTR=OK" Else Debug.Print "PTR=NULL"
    RawCur p

    Debug.Print "N=" & cc.Count
End Sub
