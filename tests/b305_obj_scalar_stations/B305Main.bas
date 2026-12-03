Attribute VB_Name = "B305Main"

' 第二百九十五刀 (§11.277)：**静态 Object 变量**进取值站。
' 真机读数（VB6Mini P326，15 格里本夹具收 13 格；G10 `Select Case obj` 真机编译不过，
' G11 Abs / G12 Hex / G13 `obj + 1` / G14 LenB 见账里「仍开着」）：
'   · Nothing（Dim 了没 Set，C 侧是空针）⇒ 一律 **91**，值仍是空档（0 / False）；
'   · 活对象（Collection）⇒ 一律 **450**，值同样是空档；
'   · `If obj Then` 两档都走**真**分支；`IsObject` 两档都 True 且不报错。
Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Public Sub Main()
    On Error Resume Next
    Dim nObj As Object
    Dim lObj As Object
    Dim n As Long
    Dim d As Double
    Dim b As Boolean
    Dim x As Long

    Set lObj = New Collection

    Err.Clear: n = CLng(nObj)
    Say "G01|CLng(nObj)|n=" & n & "|" & RR()
    Err.Clear: n = CLng(lObj)
    Say "G02|CLng(lObj)|n=" & n & "|" & RR()
    Err.Clear: d = CDbl(lObj)
    Say "G03|CDbl(lObj)|d=" & d & "|" & RR()
    Err.Clear: b = CBool(nObj)
    Say "G04|CBool(nObj)|b=" & b & "|" & RR()
    Err.Clear: b = CBool(lObj)
    Say "G05|CBool(lObj)|b=" & b & "|" & RR()
    Err.Clear: n = Len(nObj)
    Say "G06|Len(nObj)|n=" & n & "|" & RR()
    Err.Clear: n = Len(lObj)
    Say "G07|Len(lObj)|n=" & n & "|" & RR()
    Err.Clear: x = 0: If nObj Then x = 1
    Say "G08|If nObj Then|x=" & x & "|" & RR()
    Err.Clear: x = 0: If lObj Then x = 1
    Say "G09|If lObj Then|x=" & x & "|" & RR()
    Err.Clear: b = IsObject(nObj)
    Say "G15|IsObject(nObj)|b=" & b & "|" & RR()
    Err.Clear: b = IsObject(lObj)
    Say "G16|IsObject(lObj)|b=" & b & "|" & RR()

    Say "B305-DONE"
End Sub
