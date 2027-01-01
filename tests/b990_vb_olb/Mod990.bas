Attribute VB_Name = "ModB990"
Option Explicit

' b990: VB6 runtime type library "VB" (vb6.olb, "Visual Basic objects and
' procedures") — VBGlobal / Global / Licenses / VBControlExtender / Control.
'   - `VB.<member>` is the same library member as the bare global (App / Screen /
'     Clipboard / Printer / Forms / Printers / Load* / SavePicture / Licenses),
'     and `VB.Global` is the runtime Global coclass singleton.
'   - `Licenses` is the VBGlobal 1-based collection (Add / Count / Item / Remove /
'     Clear; LicenseInfo.ProgId / .LicenseKey).
'   - Pointer width: App.hInstance is LongPtr (static + late bound); Screen's
'     ActiveControl/ActiveForm and Printer.hDC are handles (not 32-bit Long);
'     `VB.VBControlExtender` / `VB.Control` / `VB.Licenses` resolve to Object.

Public Sub Main()
    Dim g As VB.Global
    Dim o As Object
    Dim v As Variant
    Dim p As LongPtr
    Dim lic As VB.Licenses
    Dim c As VB.VBControlExtender
    Dim ctl As VB.Control

    ' 1) VB.<member> aliases the bare globals.
    Debug.Print "B990-ALIAS=" & CStr(VB.App.Path = App.Path) & "|" _
        & CStr(VB.Forms.Count = Forms.Count) & "|" _
        & CStr(VB.Printers.Count = Printers.Count) & "|" _
        & CStr(VB.Screen.TwipsPerPixelX = Screen.TwipsPerPixelX)

    ' 2) VB.Global coclass singleton: App / Clipboard / Licenses dispatch.
    Set g = VB.Global
    Debug.Print "B990-GAPP=" & CStr(g.App.Path = App.Path)
    g.Clipboard.Clear
    g.Clipboard.SetText "B990CLIP"
    Debug.Print "B990-GCLIP=" & g.Clipboard.GetText()
    g.Clipboard.Clear
    VB.Global.Clipboard.Clear
    VB.Global.Clipboard.SetText "B990GC"
    Debug.Print "B990-GCHAIN=" & VB.Global.Clipboard.GetText() & "|" & CStr(VB.Global.App.Path = App.Path)
    VB.Global.Clipboard.Clear

    ' 3) Licenses collection (g.Licenses / VB.Licenses / bare Licenses).
    g.Licenses.Clear
    g.Licenses.Add "Alpha.Lib", "K1"
    g.Licenses.Add "Beta.Lib"
    Debug.Print "B990-LIC1=" & CStr(g.Licenses.Count) & "|" & g.Licenses.Item(1).ProgId & "," & g.Licenses.Item(1).LicenseKey
    Debug.Print "B990-LIC2=" & g.Licenses.Item(2).ProgId & "|"
    VB.Licenses.Remove 1
    Debug.Print "B990-LIC3=" & CStr(VB.Licenses.Count) & "|" & VB.Licenses(1).ProgId
    Licenses.Clear
    Licenses.Add "Gamma.Lib", "K3"
    Debug.Print "B990-LIC4=" & CStr(Licenses.Count) & "|" & Licenses(1).ProgId & "," & Licenses(1).LicenseKey
    Set lic = VB.Licenses
    Debug.Print "B990-LIC5=" & CStr(lic.Count)
    Licenses.Clear

    ' 4) Load / Unload through VBGlobal (compile-time fold and late bound).
    Debug.Print "B990-F0=" & CStr(Forms.Count)
    VB.Load Form990
    Debug.Print "B990-F1=" & CStr(Forms.Count)
    VB.Unload Form990
    Debug.Print "B990-F2=" & CStr(Forms.Count)
    g.Load Form990
    Debug.Print "B990-F3=" & CStr(Forms.Count)
    g.Unload Form990
    Debug.Print "B990-F4=" & CStr(Forms.Count)
    VB.Global.Load Form990
    Debug.Print "B990-GLOAD=" & CStr(Forms.Count)
    VB.Global.Unload Form990
    Debug.Print "B990-GLOAD2=" & CStr(Forms.Count)

    ' 5) Handle width: App.hInstance is pointer-wide both statically and late bound.
    p = App.hInstance
    Set o = App
    v = o.hInstance
    Debug.Print "B990-HINST=" & CStr(p <> 0) & "|" & CStr(v = p) & "|" & CStr(CLngPtr(v) = p) & "|" & TypeName(v)

    ' 6) vb6.olb object type names are Object, not Long.
    Debug.Print "B990-TYPES=" & TypeName(c) & "|" & TypeName(ctl) & "|" & TypeName(lic)

    ' 7) Screen.ActiveControl / .ActiveForm are pointer-wide handles (compile + run).
    Dim h As LongPtr
    h = Screen.ActiveForm
    Debug.Print "B990-SCR=" & CStr(h = CLngPtr(Screen.ActiveForm)) & "|" & CStr(Screen.ActiveControl = CLngPtr(Screen.ActiveControl))
    Debug.Print "B990-DONE"
End Sub
