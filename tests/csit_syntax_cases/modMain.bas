Attribute VB_Name = "modMain"
Option Explicit

Private Declare Function GetPrivateProfileStringA Lib "kernel32" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long

' UDT field names Status/TTL collide with module-level shadow variable names
' (CS Internet Tools FrmIpScan/FrmPing: #define Status vb6_shadow_Status__... also
' rewrote p->Status in UDT accesses).
Public Type TProbeInfo
    Status As Long
    TTL As Long
End Type

Private Status As String
Private error As Long

Public Function FileCopy(src As String, dst As String) As Boolean
    ' Statement keyword used as a Function name returning via assignment.
    FileCopy = False
    If Len(src) > 0 And Len(dst) > 0 Then FileCopy = True
End Function

Public Sub Main()
    Dim h As New Helper
    Dim p As TProbeInfo
    Dim s As String
    Dim f As String
    Dim flag As Long

    flag = 0
    If flag > 0 Then GoTo done:
    flag = 1
done:
    Debug.Print "CSIT-GOTO="; flag

    Debug.Print "CSIT-FC-FALSE="; FileCopy("", "x")
    Debug.Print "CSIT-FC-TRUE="; FileCopy("a", "b")

    p.Status = 5
    p.TTL = 7
    Status = "shadow"
    Debug.Print "CSIT-SHADOW="; p.Status + p.TTL
    error = 9
    error = error + 1
    Debug.Print "CSIT-ERRVAR="; error

    f = App.Path & "\csit_input.txt"
    Open f For Output As #1
    Print #1, "hello"
    Close #1
    Open f For Binary As #1
    s = Input(LOF(1), #1)
    Close #1
    Kill f
    If Right$(s, 1) = Chr$(10) Then s = Left$(s, Len(s) - 1)
    If Right$(s, 1) = Chr$(13) Then s = Left$(s, Len(s) - 1)
    Debug.Print "CSIT-INPUT="; s

    Debug.Print "CSIT-CLASS="; h.IsBraceGuid("{X}")

    ' Binary Get # into String must keep bytes 0x00/0x80+ and embedded NUL
    ' (CS Internet Tools ModSound.NoiseGet loads a WAV for sndPlaySound SND_MEMORY);
    ' Trim$ must not truncate at the first NUL.
    Dim bb(0 To 5) As Byte
    bb(0) = 82: bb(1) = 73: bb(2) = 70: bb(3) = 0: bb(4) = 200: bb(5) = 32
    Open f For Binary As #1
    Put #1, , bb
    Close #1
    Dim bs As String
    bs = String$(6, Chr$(0))
    Open f For Binary As #1
    Get #1, , bs
    Close #1
    Kill f
    Debug.Print "CSIT-BINLEN="; Len(bs)
    Debug.Print "CSIT-BINNUL="; InStr(bs, Chr$(0))
    Debug.Print "CSIT-BINTRIM="; Len(Trim$(bs))

    ' Declare ... (ByVal lpKeyName As Any) called with CStr(Variant) must pass
    ' ANSI bytes, not the raw UTF-16 BSTR (CS Internet Tools FrmSettings INI).
    Open f For Output As #1
    Print #1, "[settings]"
    Print #1, "maximized=1"
    Close #1
    Dim iniBuf As String
    Dim iniRet As Long
    iniBuf = String$(64, 0)
    iniRet = GetPrivateProfileStringA("settings", CStr("maximized"), "", iniBuf, 64, f)
    Kill f
    Debug.Print "CSIT-INI="; iniRet; Left$(iniBuf, iniRet)

    ' VB6 implicit String -> Long accepts thousands separators (vb6_CLng(BSTR));
    ' FrmBandwidth parses Label Captions like "1,234,567" into Long this way.
    Dim sl As Long
    sl = "12,345"
    Debug.Print "CSIT-STRLNG="; sl

    Debug.Print "CSIT-DONE"
End Sub
