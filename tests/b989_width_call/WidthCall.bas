Attribute VB_Name = "ModB989"
Option Explicit

' b989: VBA _HiddenModule Width(FileNumber As Integer, Width As Integer)
' (msvbvm60.dll TYPELIB resource #1). `Call Width(1, 80)` is the Call form of
' the `Width #1, 80` file statement; it used to be emitted as a raw `Width(...)`
' C call and fail to link with LNK2019. Both literal and Integer-variable args
' are locked here, together with the statement form.

Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long

Private Function ReadWrapped(ByVal p As String) As String
    Dim fn As Integer, ln As String, all As String, n As Long
    fn = FreeFile
    Open p For Input As #fn
    Do While Not EOF(fn)
        Line Input #fn, ln
        n = n + 1
        If Len(all) > 0 Then all = all & "|"
        all = all & ln
    Loop
    Close #fn
    ReadWrapped = CStr(n) & ":" & all
End Function

Public Sub Main()
    Dim d As String, p1 As String, p2 As String, p3 As String
    Dim fn As Integer, wn As Integer
    Dim v As Variant

    d = App.Path & "\b989_probe_" & CStr(GetCurrentProcessId())
    Call MkDir(d)
    p1 = d & "\call_lit.txt"
    p2 = d & "\stmt.txt"
    p3 = d & "\call_var.txt"

    Open p1 For Output As #1
    Call Width(1, 5)
    Print #1, "ABCDEFGHIJKL"
    Close #1
    Debug.Print "B989-CALL=" & ReadWrapped(p1)

    Open p2 For Output As #2
    Width #2, 5
    Print #2, "ABCDEFGHIJKL"
    Close #2
    Debug.Print "B989-STMT=" & ReadWrapped(p2)

    fn = 3
    v = 4
    wn = 10
    Open p3 For Output As #fn
    Call Width(fn, wn)
    Print #fn, "ABCDEFGHIJKL"
    Close #fn
    Debug.Print "B989-VAR=" & ReadWrapped(p3)

    Call Kill(p1)
    Call Kill(p2)
    Open d & "\call_vararg.txt" For Output As #4
    Call Width(v, 5)
    Print #4, "ABCDEFGHIJKL"
    Close #4
    Debug.Print "B989-VARARG=" & ReadWrapped(d & "\call_vararg.txt")
    Call Kill(d & "\call_vararg.txt")
    Call Kill(p3)
    Call RmDir(d)
    Debug.Print "B989-DONE"
End Sub
