Attribute VB_Name = "Mod791"
Option Explicit

' Blade 375 (b791): VB6 scopes enum members per-enum. Three/four enums may each
' declare a member with the SAME name (here [None], the CheckBoxCombo.ctl pattern).
' Before the fix, registering the bare member name into a flat symbol table made the
' 2nd/3rd same-named member trip VB3002 (duplicate declaration) and abort emit. The
' qualified-access value came from a flat bare-name lookup, so two same-named members
' with DIFFERENT values would resolve to the first-won value.
'
' This fixture asserts BOTH: declaration compiles, AND each qualified reference
' inlines its OWN enum's value (eA/None=10, eB/None=100, plus distinct second members).
Public Enum eA791
    [None] = 10
    [Xa] = 20
End Enum

Public Enum eB791
    [None] = 100
    [Yb] = 200
End Enum

Public Enum eC791
    [None]
    [Zc]
End Enum

Sub Main()
    Dim aNone As Long, bNone As Long, cNone As Long
    Dim aX As Long, bY As Long, cZ As Long
    aNone = eA791.None
    bNone = eB791.None
    cNone = eC791.None
    aX = eA791.Xa
    bY = eB791.Yb
    cZ = eC791.Zc
    If aNone = 10 And bNone = 100 And cNone = 0 And aX = 20 And bY = 200 And cZ = 1 Then
        Debug.Print "B791-PASS"
    Else
        Debug.Print "B791-FAIL:" & aNone & "/" & bNone & "/" & cNone & "/" & aX & "/" & bY & "/" & cZ
    End If
End Sub
