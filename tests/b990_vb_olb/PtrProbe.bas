Option Explicit

' b990 codegen-shape probe: 64-bit handle/pointer width.
'   - LongPtr COM argument packs as VT_I8 (vb6_ComPackLongPtr), not int32 truncation.
'   - Variant vs LongPtr comparison uses the pointer-wide compare family.
'   - Screen.ActiveControl / Screen.ActiveForm keep intptr_t width.
Sub Main()
    Dim o As Object
    Dim p As LongPtr
    Dim v As Variant
    p = App.hInstance
    o.Foo p
    If v = p Then Debug.Print "eq"
    Debug.Print "h=" & Screen.ActiveForm & "|" & Screen.ActiveControl
End Sub
