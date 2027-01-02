Attribute VB_Name = "ModB993"
Option Explicit

' b993: _NewEnum on the VB.Global late-bound Forms / Printers collections.
' For Each f In g.Forms must call the Forms IDispatch _NewEnum (DISPID -4) and
' yield the wrapped form host objects; Printers honours Count (0 => no items).
Public Sub Main()
    Dim g As VB.Global
    Dim f As Object
    Dim p As Object
    Dim n As Long
    Dim names As String

    Set g = VB.Global
    Load Form993

    n = 0
    names = ""
    For Each f In g.Forms
        n = n + 1
        names = names & TypeName(f) & ":" & f.Name & ";"
    Next
    Debug.Print "B993-FE=" & CStr(n) & "|" & names

    ' a second For Each must start from the first item again (fresh enumerator)
    n = 0
    For Each f In g.Forms
        n = n + 1
    Next
    Debug.Print "B993-FE2=" & CStr(n)

    ' Printers: empty collection (Count = 0) enumerates zero times without error
    n = 0
    For Each p In g.Printers
        n = n + 1
    Next
    Debug.Print "B993-PE=" & CStr(n) & "|" & CStr(g.Printers.Count)

    ' static Forms For Each regression guard
    n = 0
    For Each f In Forms
        n = n + 1
    Next
    Debug.Print "B993-STATIC=" & CStr(n)

    Unload Form993
    Debug.Print "B993-DONE"
End Sub
