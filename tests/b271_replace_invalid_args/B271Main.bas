Option Explicit
Option Compare Binary

' §11.248: Replace 的 start < 1 / count < -1 报 5，String/Variant/Let 目标均不动。
Public Sub Main()
    Dim r As String
    Dim v As Variant
    On Error Resume Next

    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 0, -1)
    Debug.Print "A1=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 1, -2)
    Debug.Print "A2=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 4, -2)
    Debug.Print "A3=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("", "a", "b", 0, 0)
    Debug.Print "A4=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("", "a", "b", 1, -2)
    Debug.Print "A5=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", -1, 0)
    Debug.Print "A6=" & r & "/" & CStr(Err.Number)

    v = "KEEP"
    Err.Clear
    v = Replace("aaa", "a", "b", 0, -1)
    Debug.Print "V1=" & CStr(v) & "/" & CStr(Err.Number)
    v = "KEEP"
    Err.Clear
    v = Replace("aaa", "a", "b", 1, -2)
    Debug.Print "V2=" & CStr(v) & "/" & CStr(Err.Number)

    r = "KEEP"
    Err.Clear
    Let r = Replace("aaa", "a", "b", 0, -1)
    Debug.Print "L1=" & r & "/" & CStr(Err.Number)
    v = "KEEP"
    Err.Clear
    Let v = Replace("aaa", "a", "b", 1, -2)
    Debug.Print "L2=" & CStr(v) & "/" & CStr(Err.Number)

    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 4, 0)
    Debug.Print "N1=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 4, -1)
    Debug.Print "N2=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 1, 0)
    Debug.Print "N3=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    r = Replace("aaa", "a", "b", 1, -1)
    Debug.Print "N4=" & r & "/" & CStr(Err.Number)
    r = "KEEP"
    Err.Clear
    Let r = Replace("aaa", "a", "b", 2)
    Debug.Print "L3=" & r & "/" & CStr(Err.Number)
    v = "KEEP"
    Err.Clear
    Let v = Replace("aaa", "a", "b", 1, 0)
    Debug.Print "L4=" & CStr(v) & "/" & CStr(Err.Number)

    On Error GoTo 0
End Sub
