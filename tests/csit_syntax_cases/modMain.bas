Attribute VB_Name = "modMain"
Option Explicit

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
    Debug.Print "CSIT-DONE"
End Sub
