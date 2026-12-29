Attribute VB_Name = "ModMain"
' No Option Explicit on purpose: ImplicitMacroProbe uses implicit Variant names
' that collide with Win32 macros (EBuilder SYSObj.cls shape).

Public Sub Main()
    Dim h As New LibPrj.Helper
    Dim d As Double
    Dim o1 As Variant
    Dim o2 As Variant
    Dim tmpDir As String

    Debug.Print "VBG-CLS="; h.Compute(4, 2)
    Debug.Print "VBG-MKDIR-TRUE="; h.MKDir("abc")
    Debug.Print "VBG-MKDIR-FALSE="; h.MKDir("")

    WithOnErrorProbe h
    Debug.Print "VBG-WITH-ERR="; h.LastErr; "/"; h.Value
    Debug.Print "VBG-PROP-MACRO="; h.MacroProp
    Debug.Print "VBG-MACRO="; ImplicitMacroProbe()

    d = 1.5
    Debug.Print "VBG-TRIM="; Trim(d * CStr(2))
    d = 2.5
    Debug.Print "VBG-TRIM2="; Trim(d * CStr(2))
    Debug.Print "VBG-MULSTR="; (CStr(6) * "7")

    o1 = 9
    o2 = 4
    PushVariant o2 - o1
    PushVariant o2 ^ o1

    tmpDir = App.Path & "\eb_tmp_probe"
    MkDir (tmpDir)
    Debug.Print "VBG-MKDIR-STMT=OK"
    RmDir (tmpDir)

    Debug.Print "VBG-DONE"
End Sub

Private Sub WithOnErrorProbe(h As LibPrj.Helper)
    With h
        On Error GoTo EH
        .FailIt
        .Value = 7
        On Error GoTo 0
        Exit Sub
EH:
        .LastErr = Err.Number
        Resume Next
    End With
End Sub

Private Function ImplicitMacroProbe() As Long
    TOKEN_QUERY = 3
    TOKEN_ADJUST_PRIVILEGES = 4
    SE_PRIVILEGE_ENABLED = 5
    ImplicitMacroProbe = TOKEN_QUERY + TOKEN_ADJUST_PRIVILEGES + SE_PRIVILEGE_ENABLED
End Function

Private Sub PushVariant(ByRef v As Variant)
    Debug.Print "VBG-PUSH="; CDbl(v)
End Sub
