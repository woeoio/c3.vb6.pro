Attribute VB_Name = "B296Main"

' 第二百八十九刀（续）：Error 语句的号门 + Err.Raise 的「缺省 vs 显式空串」边界。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function Q(ByVal s As String) As String
    Q = "[" & s & "]"
End Function

Private Function R() As String
    R = CStr(Err.Number) & "|" & Q(Err.Source) & "|" & Q(Err.Description)
End Function

Public Sub Main()
    On Error Resume Next
    Dim x As Variant

    ' ---- Error 语句：号的边缘 ----
    Err.Clear: Error 5
    Say "E01|Error 5|" & R()

    Err.Clear: Error 0
    Say "E02|Error 0|" & R()

    Err.Clear: Error 65536
    Say "E03|Error 65536|" & R()

    Err.Clear: Error -1
    Say "E04|Error -1|" & R()

    Err.Clear: Error 5.6
    Say "E05|Error 5.6|" & R()

    Err.Clear: Error 5.4
    Say "E06|Error 5.4|" & R()

    Err.Clear: Error 3
    Say "E07|Error 3|" & R()

    Err.Clear: Error 20
    Say "E08|Error 20|" & R()

    Err.Clear: Error 94
    Say "E09|Error 94|" & R()

    Err.Clear: Error 3000
    Say "E10|Error 3000|" & R()

    ' ---- Err.Raise：缺省 / 显式空串 / Null 串 ----
    Err.Clear: Err.Raise 5, , , , 7
    Say "E11|Raise 5,,,,7|" & R()

    Err.Clear: Err.Raise 5, vbNullString, "D2"
    Say "E12|Raise 5,NullStr,D2|" & R()

    Err.Clear: Err.Raise 5, Empty, "D3"
    Say "E13|Raise 5,Empty,D3|" & R()

    Err.Clear: Err.Raise 5, "S", , , 9
    Say "E14|Raise 5,S,,,9|" & R()

    ' 先有一次错误，再缺参 raise（source 空但旧 source 有值）
    Err.Clear: Err.Raise 13, "OldSrc", "OldDesc": Err.Raise 5
    Say "E15|13SD then 5|" & R()

    ' 先 Clear 掉 source 之后缺参 raise
    Err.Clear: Err.Raise 13, "OldSrc", "OldDesc": Err.Clear: Err.Raise 5
    Say "E16|13SD,Clear,5|" & R()

    On Error Resume Next
    Say "B296-DONE"
End Sub
