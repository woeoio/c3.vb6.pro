Attribute VB_Name = "B295Main"

' 第二百八十九刀：Err.Source / Err.Description 的口径普查。
' 每一格都先 Err.Clear，再制造一种「号/来源/描述」的组合，然后把三格原样打出来。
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
    Dim a(2) As Long
    Dim i As Long

    ' ---- 运行期错误：号、来源、描述三格 ----
    Err.Clear: x = CLng("abc")
    Say "N01|CLng(abc)|" & R()

    Err.Clear: x = CStr(Null)
    Say "N02|CStr(Null)|" & R()

    Err.Clear: x = CInt(300000)
    Say "N03|CInt(300000)|" & R()

    Err.Clear: i = a(5)
    Say "N04|a(5)|" & R()

    Err.Clear: i = 1 / 0
    Say "N05|1/0|" & R()

    Err.Clear: x = Mid("abc", 0)
    Say "N06|Mid(abc,0)|" & R()

    Err.Clear: x = 1 + "abc"
    Say "N07|1+abc|" & R()

    ' ---- Err.Raise 的三种缺参 ----
    Err.Clear: Err.Raise 5
    Say "N08|Raise 5|" & R()

    Err.Clear: Err.Raise 5, "MySrc", "MyDesc"
    Say "N09|Raise 5,S,D|" & R()

    Err.Clear: Err.Raise 5, , "D2"
    Say "N10|Raise 5,,D2|" & R()

    Err.Clear: Err.Raise 5, "S3"
    Say "N11|Raise 5,S3|" & R()

    Err.Clear: Err.Raise 5, "", ""
    Say "N12|Raise 5,,|" & R()

    ' ---- 被拒绝的 raise（0 / 65536 / 负数）----
    Err.Clear: Err.Raise 0
    Say "N13|Raise 0|" & R()

    Err.Clear: Err.Raise 65536
    Say "N14|Raise 65536|" & R()

    Err.Clear: Err.Raise -1
    Say "N15|Raise -1|" & R()

    Err.Clear: Err.Raise -1, "NegSrc", "NegDesc"
    Say "N16|Raise -1,S,D|" & R()

    ' ---- 写面与 Clear ----
    Err.Clear: Err.Source = "s1": Err.Description = "d1"
    Say "N17|assign s1/d1|" & R()

    Err.Raise 5, "MySrc", "MyDesc": Err.Clear
    Say "N18|after Clear|" & R()

    ' ---- 连续两次 raise：第二次数缺参时描述要不要沿用 ----
    Err.Clear: Err.Raise 5: Err.Raise 13
    Say "N19|Raise5,Raise13|" & R()

    Err.Clear: Err.Raise 5, "S", "D": Err.Raise 13
    Say "N20|Raise5SD,Raise13|" & R()

    Err.Clear: x = CLng("abc"): Err.Raise 5
    Say "N21|CLng,Raise5|" & R()

    ' ---- Error 语句 / Resume Next 之后 ----
    Err.Clear: Error 5
    Say "N22|Error 5|" & R()

    Err.Clear: x = CLng("abc"): Resume Next
    Say "N23|after Resume Next|" & R()

    Err.Clear: On Error GoTo 0: x = CLng("abc")
    Say "N24|GoTo0 then err|" & R()

    On Error Resume Next
    Say "P312-DONE"
End Sub
