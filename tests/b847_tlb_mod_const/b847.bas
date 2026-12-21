Attribute VB_Name = "b847"
Option Explicit

Sub Main()
    Dim v As Long
    ' b847: bare WinSubHook.tlb module constant COL_SYS_MASK must resolve + fold.
    '   (COL_SYS_MASK is NOT project-defined; it comes from the imported type library's
    '    TKIND_MODULE constants — blade b847 registers them bare.)
    v = COL_SYS_MASK
    Debug.Print "B847=" & v
End Sub
