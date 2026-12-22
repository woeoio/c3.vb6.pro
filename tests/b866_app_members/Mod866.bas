Attribute VB_Name = "Mod866"
Option Explicit

Private Function FileHas(logFile As String, needle As String) As Boolean
    Dim fn As Integer, ln As String
    On Error GoTo NoFile
    fn = FreeFile
    Open logFile For Input As #fn
    Do While Not EOF(fn)
        Line Input #fn, ln
        If InStr(1, ln, needle) > 0 Then
            Close #fn
            FileHas = True
            Exit Function
        End If
    Loop
    Close #fn
    FileHas = False
    Exit Function
NoFile:
    FileHas = False
End Function

Private Function FirstLine(logFile As String) As String
    Dim fn As Integer, ln As String
    On Error GoTo NoFile
    fn = FreeFile
    Open logFile For Input As #fn
    If Not EOF(fn) Then Line Input #fn, ln
    Close #fn
    FirstLine = ln
    Exit Function
NoFile:
    FirstLine = ""
End Function

Sub Main()
    Dim logFile As String, logFile2 As String, o As Object
    Dim fn As Integer, line1 As String, line2 As String

    Debug.Print "B866-STARTMODE=" & CStr(App.StartMode) & "/" & TypeName(App.StartMode)
    Debug.Print "B866-TASKVIS=" & CStr(App.TaskVisible) & "/" & TypeName(App.TaskVisible)
    Debug.Print "B866-NONMODAL=" & CStr(App.NonModalAllowed) & "/" & TypeName(App.NonModalAllowed)
    Debug.Print "B866-UNATTENDED=" & CStr(App.UnattendedApp) & "/" & TypeName(App.UnattendedApp)
    Debug.Print "B866-RETAINED=" & CStr(App.RetainedProject) & "/" & TypeName(App.RetainedProject)
    Debug.Print "B866-BUSYTIMEOUT=" & CStr(App.OleServerBusyTimeout) & "/" & TypeName(App.OleServerBusyTimeout)
    Debug.Print "B866-BUSYTITLE=" & App.OleServerBusyMsgTitle & "/" & TypeName(App.OleServerBusyMsgTitle)
    Debug.Print "B866-BUSYTEXT=[" & App.OleServerBusyMsgText & "]/" & TypeName(App.OleServerBusyMsgText)
    Debug.Print "B866-BUSYRAISE=" & CStr(App.OleServerBusyRaiseError) & "/" & TypeName(App.OleServerBusyRaiseError)
    Debug.Print "B866-REQTIMEOUT=" & CStr(App.OleRequestPendingTimeout) & "/" & TypeName(App.OleRequestPendingTimeout)
    Debug.Print "B866-REQTITLE=" & App.OleRequestPendingMsgTitle & "/" & TypeName(App.OleRequestPendingMsgTitle)
    Debug.Print "B866-REQTEXT=[" & App.OleRequestPendingMsgText & "]/" & TypeName(App.OleRequestPendingMsgText)
    Debug.Print "B866-HELPFILE=" & App.HelpFile & "/" & TypeName(App.HelpFile)
    Debug.Print "B866-LOGMODE0=" & CStr(App.LogMode) & "/" & TypeName(App.LogMode)
    Debug.Print "B866-LOGPATH0=[" & App.LogPath & "]"
    Debug.Print "B866-THREADID=" & CStr(App.ThreadID > 0) & "/" & TypeName(App.ThreadID)

    App.TaskVisible = False
    Debug.Print "B866-TASKVIS-SET=" & CStr(App.TaskVisible)
    App.TaskVisible = True
    App.OleServerBusyTimeout = 12345
    App.OleServerBusyMsgTitle = "BT866"
    App.OleServerBusyMsgText = "BX866"
    App.OleServerBusyRaiseError = True
    App.OleRequestPendingTimeout = 6789
    App.OleRequestPendingMsgTitle = "RT866"
    App.OleRequestPendingMsgText = "RX866"
    App.HelpFile = "new866.hlp"
    Debug.Print "B866-SET=" & CStr(App.TaskVisible) & "|" & CStr(App.OleServerBusyTimeout) & "|" & App.OleServerBusyMsgTitle & "|" & App.OleServerBusyMsgText & "|" & CStr(App.OleServerBusyRaiseError) & "|" & CStr(App.OleRequestPendingTimeout) & "|" & App.OleRequestPendingMsgTitle & "|" & App.OleRequestPendingMsgText & "|" & App.HelpFile

    App.Title = "B866 Changed Title"
    Debug.Print "B866-FOLLOW=" & App.OleServerBusyMsgTitle & "|" & App.OleRequestPendingMsgTitle
    App.OleServerBusyMsgTitle = ""
    Debug.Print "B866-RESET-FOLLOW=" & App.OleServerBusyMsgTitle

    On Error Resume Next
    Err.Clear
    App.OleRequestPendingTimeout = -5
    Debug.Print "B866-NEGTIMEOUT-ERR=" & CStr(Err.Number) & "|VAL=" & CStr(App.OleRequestPendingTimeout)
    Err.Clear
    App.StartLogging "x", 99
    Debug.Print "B866-BADMODE-ERR=" & CStr(Err.Number) & "|MODE=" & CStr(App.LogMode)
    Err.Clear

    logFile = App.Path & "\b866_evt.txt"
    logFile2 = App.Path & "\b866_evt2.txt"
    Kill logFile
    Kill logFile2
    Err.Clear
    App.StartLogging logFile, vbLogToFile
    Debug.Print "B866-LOG-FILE=" & CStr(Err.Number) & "|MODE=" & CStr(App.LogMode) & "|PATHOK=" & CStr(App.LogPath = logFile)
    App.LogEvent "B866-MSG-A"
    App.LogEvent "B866-MSG-B", vbLogEventTypeError
    Err.Clear
    App.LogEvent "B866-MSG-BAD", 0
    Debug.Print "B866-BADEVENT-ERR=" & CStr(Err.Number)
    Err.Clear
    App.StartLogging logFile, vbLogOff
    Debug.Print "B866-LOG-OFF=" & CStr(Err.Number) & "|MODE=" & CStr(App.LogMode) & "|PATHEMPTY=" & CStr(App.LogPath = "")
    line1 = FirstLine(logFile)
    Debug.Print "B866-LOG1-HAS=" & CStr(FileHas(logFile, "Logged: B866-MSG-A")) & "|INFO=" & CStr(InStr(1, line1, "Information Application ") = 1)
    Debug.Print "B866-LOG2-HAS=" & CStr(FileHas(logFile, "Logged: B866-MSG-B")) & "|ERR=" & CStr(InStr(1, FirstLineAfterFirst(logFile), "Error       Application ") = 1)

    Set o = App
    Debug.Print "B866-LATE-TYPE=" & TypeName(o) & "|SM=" & CStr(o.StartMode) & "|TV=" & CStr(o.TaskVisible) & "|BT=" & CStr(o.OleServerBusyTimeout) & "|HF=" & o.HelpFile
    o.TaskVisible = False
    o.HelpFile = "late866.hlp"
    Debug.Print "B866-LATE-SET=" & CStr(o.TaskVisible) & "|" & o.HelpFile
    o.StartLogging logFile2, 2
    o.LogEvent "B866-LATE-MSG", vbLogEventTypeInformation
    Debug.Print "B866-LATE-LOG=" & CStr(o.LogMode) & "|PATHOK=" & CStr(o.LogPath = logFile2) & "|HAS=" & CStr(FileHas(logFile2, "Logged: B866-LATE-MSG"))
    o.StartLogging logFile2, 1
    o.TaskVisible = True

    Debug.Print "B866-DONE"
End Sub

Private Function FirstLineAfterFirst(logFile As String) As String
    Dim fn As Integer, ln As String
    On Error GoTo NoFile
    fn = FreeFile
    Open logFile For Input As #fn
    If Not EOF(fn) Then Line Input #fn, ln
    If Not EOF(fn) Then Line Input #fn, ln
    Close #fn
    FirstLineAfterFirst = ln
    Exit Function
NoFile:
    FirstLineAfterFirst = ""
End Function