Option Explicit
Option Compare Binary

' §11.247: Replace 只返回 start 起的后缀；省略的 count 仍按 -1。
Private Function T270Show(ByVal s As String) As String
    T270Show = Replace(s, Chr(0), "~")
End Function

Public Sub Main()
    Dim r As String
    On Error Resume Next

    Err.Clear
    r = Replace("aaa", "a", "b", 1, 0)
    Debug.Print "R01=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", 2, 0)
    Debug.Print "R02=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", 4, 0)
    Debug.Print "R03=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("a" & Chr(0) & "B", "b", "X", 1, 0)
    Debug.Print "R04=" & T270Show(r) & "|" & CStr(Len(r)) & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "", "b", 2, 0)
    Debug.Print "R05=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", 2)
    Debug.Print "R06=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("a" & Chr(0) & "B", "B", "X", 3, -1, 0)
    Debug.Print "R07=" & T270Show(r) & "|" & CStr(Len(r)) & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("a" & Chr(0) & "B", "b", "X", 3, -1, 1)
    Debug.Print "R08=" & T270Show(r) & "|" & CStr(Len(r)) & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("a" & Chr(0) & "B", Chr(0), "X", 2, -1, 0)
    Debug.Print "R09=" & T270Show(r) & "|" & CStr(Len(r)) & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("a" & Chr(0) & "B", "B", "X", 3, 0, 0)
    Debug.Print "R10=" & T270Show(r) & "|" & CStr(Len(r)) & "/" & CStr(Err.Number)

    Err.Clear
    r = Replace("AaA", "a", "b", Compare:=0)
    Debug.Print "R11=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", Start:=2)
    Debug.Print "R12=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", Start:=2, Compare:=0)
    Debug.Print "R13=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", Count:=0)
    Debug.Print "R14=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("AaA", "a", "b", Compare:=0, Count:=1)
    Debug.Print "R15=" & r & "/" & CStr(Err.Number)

    Err.Clear
    r = Replace("aaa", "a", "b", 1, , 0)
    Debug.Print "R16=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", , 1, 0)
    Debug.Print "R17=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("AaA", "a", "b", 1, , 0)
    Debug.Print "R18=" & r & "/" & CStr(Err.Number)
    Err.Clear
    r = Replace("aaa", "a", "b", 2, , 0)
    Debug.Print "R19=" & r & "/" & CStr(Err.Number)

    On Error GoTo 0
End Sub
