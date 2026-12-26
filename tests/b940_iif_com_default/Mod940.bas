Attribute VB_Name = "Mod940"
Option Explicit

Public Sub Main()
    Dim rs As ADODB.Recordset
    Dim s As String
    Dim b As Boolean

    Set rs = CreateObject("ADODB.Recordset")
    rs.Fields.Append "Flag", 11, 1, 64
    rs.Open
    rs.AddNew
    rs.Fields(0).Value = True

    b = IIf(rs.Fields(0), True, False)
    Debug.Print "B941-COND=" & CStr(b)
    s = IIf(IsNull(rs.Fields(0)), "", rs.Fields(0))
    Debug.Print "B940-STR=" & s
    s = IIf(False, "", rs.Fields(0))
    Debug.Print "B940-FALSE=" & s

    rs.Close
    Debug.Print "B940-DONE"
End Sub
