VERSION 5.00
Begin VB.UserControl Uc380 
   ClientHeight    =   800
   ClientWidth     =   1200
   ScaleHeight     =   800
   ScaleWidth      =   1200
End
Attribute VB_Name = "Uc380"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 380 (b796): a UserControl reads its own host ambient `UserControl.Name`. Before this
' blade the kHostPseudoRows table had no "name" row, so hostPseudoRtlSymbol fell back to
' `vb6_<obj>_<source-spelling>` and there was no such RTL global -> C2065 (CheckBoxCombo demo:
' `MsgBox ..., UserControl.Name` x2). The fix adds the name row (Vb6Type::String -> BSTR) plus the
' extern BSTR vb6_UserControl_Name declaration and definition. The row also makes the RTL spelling
' authoritative: a differently-cased source `UserControl.name` must normalize to the SAME symbol
' vb6_UserControl_Name (not vb6_UserControl_name). Locks the normalization shape + the fixture
' builds clean (symbol declared and defined -> links).
Public Function Title() As String
    Dim s1 As String
    Dim s2 As String
    s1 = UserControl.Name
    s2 = UserControl.name
    If s2 = "" Then s2 = s1
    Title = s1
End Function
Public Sub Show()
    MsgBox "nope", vbExclamation, UserControl.Name
End Sub
