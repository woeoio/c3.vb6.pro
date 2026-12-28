Attribute VB_Name = "B961AdoRaw"
' b961: native ADODB object model regression fixture (raw IDispatch + ODBC, no msado*.dll).
' Uses late-bound CreateObject only, so it does not need the ADO typelib at compile time.
Option Explicit

Sub Main()
    Dim rs As Object, flds As Object, f As Object
    Set rs = CreateObject("ADODB.Recordset")
    Debug.Print "B961-RS-TYPE=" & TypeName(rs)
    Set flds = rs.Fields
    flds.Append "F1", 129, 8, 16
    flds.Append "F2", 129, 8, 16
    flds.Append "F3", 3, 4, 0
    Debug.Print "B961-RS-COLS=" & flds.Count
    rs.Open
    Dim i As Integer
    For i = 1 To 21
        rs.AddNew
        rs.Fields(0) = "A" & CStr(i)
        rs.Fields(1) = "B" & CStr(i)
        rs!F3 = i
    Next i
    Debug.Print "B961-RS-COUNT=" & rs.RecordCount
    rs.MoveFirst
    Debug.Print "B961-RS-FIRST=" & rs.Fields(0) & "|" & rs!F2 & "|" & rs!F3
    Dim bm As Variant
    bm = rs.Bookmark
    rs.MoveLast
    Debug.Print "B961-RS-LAST=" & rs.Fields(0) & "|" & rs!F3
    rs.Bookmark = bm
    Debug.Print "B961-RS-BM=" & rs.Fields(0)
    rs.AbsolutePosition = 11
    Debug.Print "B961-RS-ABS=" & rs.Fields(0)
    rs.Move -2
    Debug.Print "B961-RS-MOVE=" & rs.Fields(0)
    flds.Append "Nullable", 202, 10, 0
    rs.MoveLast
    rs.AddNew
    rs.Fields(0) = "Z1"
    rs.Fields(3) = "notnull"
    Debug.Print "B961-ISNULL-STR=" & CStr(IsNull(rs.Fields("Nullable")))
    rs.Fields(3) = Null
    Debug.Print "B961-ISNULL-NULL=" & CStr(IsNull(rs.Fields(3)))
    rs.Update

    Dim cmd As Object, ps As Object, p As Object
    Set cmd = CreateObject("ADODB.Command")
    Debug.Print "B961-CMD-TYPE=" & TypeName(cmd)
    cmd.CommandText = "select * from t where id=?"
    Set ps = cmd.Parameters
    Set p = cmd.CreateParameter("id", 3, 1, 4, 7)
    ps.Append p
    Debug.Print "B961-CMD-PARAMS=" & ps.Count & "|" & ps(0).Name & "|" & ps(0).Value

    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = 65001
    st.Open
    st.WriteText "hello-ado"
    Debug.Print "B961-STREAM-POS=" & st.Position & "|" & st.Size
    st.Position = 0
    Debug.Print "B961-STREAM=" & st.ReadText
    st.Close

    Dim cn As Object
    Set cn = CreateObject("ADODB.Connection")
    Debug.Print "B961-CONN=" & TypeName(cn) & "|" & CStr(cn.State) & "|" & CStr(cn.Errors.Count)
    Debug.Print "B961-DONE"
End Sub
