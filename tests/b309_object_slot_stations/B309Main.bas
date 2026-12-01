Attribute VB_Name = "B309Main"

' 绗簩鐧句節鍗佷節鍒€ (搂11.281): 瀵硅薄鍊肩珯鐨?*妲?* 鈥斺€?鏁扮粍鍏冪礌 `a(0)` / 杩?Object 鐨勮繃绋?`F()`銆俙r
' 鐪熸満璇绘暟锛圴B6Mini P337锛?0 鏍硷級锛歂othing 鈬?91銆佹椿 Collection 鈬?450锛岀洰鏍囦竴涓瓧閮戒笉鍐欙紱
' 鏀瑰墠鏈粨鎶婅繖涓ゅ舰鐩存帴浜ょ粰 `vb6_Abs`锛圕2440: 鏃犳硶浠?void* 杞负 double锛夈€俙r
Public gObj As Object

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Private Function GetObj() As Object
    Set GetObj = Nothing
End Function

Private Function GetLive() As Object
    Set GetLive = gObj
End Function

Public Sub Main()
    On Error Resume Next
    Dim lObj As Object
    Dim a(1) As Object
    Dim n As Long
    Dim d As Double
    Dim s As String
    Dim b As Boolean
    Dim v As Variant
    Set lObj = New Collection
    Set gObj = lObj

    Set a(0) = Nothing: n = 7
    Err.Clear: n = -a(0)
    Say "G01|-a(0) nothing|n=" & n & "|" & RR()

    Set a(0) = Nothing: s = "Z"
    Err.Clear: s = a(0) & "x"
    Say "G02|a(0)&x nothing|s=[" & s & "]" & "|" & RR()

    Set a(0) = Nothing: n = 7
    Err.Clear: n = LenB(a(0))
    Say "G03|LenB(a(0)) nothing|n=" & n & "|" & RR()

    Set a(0) = Nothing: n = 7
    Err.Clear: n = Sgn(a(0))
    Say "G04|Sgn(a(0)) nothing|n=" & n & "|" & RR()

    Set a(0) = Nothing: s = "Z"
    Err.Clear: s = Hex(a(0))
    Say "G05|Hex(a(0)) nothing|s=[" & s & "]" & "|" & RR()

    n = 7
    Err.Clear: n = -GetObj()
    Say "G06|-GetObj() nothing|n=" & n & "|" & RR()

    Set a(0) = Nothing: b = True
    Err.Clear: b = (a(0) = 1)
    Say "G07|a(0) = 1 nothing|b=" & b & "|" & RR()

    Set a(0) = Nothing: d = 7
    Err.Clear: d = a(0) * 2
    Say "G08|a(0)*2 nothing|d=" & d & "|" & RR()

    Set a(0) = Nothing: v = 7
    Err.Clear: v = a(0) + 2
    Say "G09|v=a(0)+2 nothing|vt=" & VarType(v) & "[" & v & "]" & "|" & RR()

    Set a(0) = Nothing: n = 7
    Err.Clear: n = Abs(a(0))
    Say "G10|Abs(a(0)) nothing|n=" & n & "|" & RR()

    Set a(0) = lObj: d = 7
    Err.Clear: d = a(0) + 1
    Say "L01|a(0)+1 live|d=" & d & "|" & RR()

    Set a(0) = lObj: d = 7
    Err.Clear: d = GetLive() + 1
    Say "L02|GetLive()+1|d=" & d & "|" & RR()

    n = 7
    Err.Clear: n = -GetLive()
    Say "L03|-GetLive() live|n=" & n & "|" & RR()

    Set a(0) = lObj: s = "Z"
    Err.Clear: s = GetLive() & "x"
    Say "L04|GetLive()&x|s=[" & s & "]" & "|" & RR()

    Set a(0) = lObj: n = 7
    Err.Clear: n = LenB(a(0))
    Say "L05|LenB(a(0)) live|n=" & n & "|" & RR()

    b = True
    Err.Clear: b = (GetLive() = 1)
    Say "L06|GetLive() = 1|b=" & b & "|" & RR()

    Set a(0) = lObj: v = 7
    Err.Clear: v = a(0) + 2
    Say "L07|v=a(0)+2 live|vt=" & VarType(v) & "[" & v & "]" & "|" & RR()

    n = 7
    Err.Clear: n = Abs(GetLive())
    Say "L08|Abs(GetLive()) live|n=" & n & "|" & RR()

    Set a(0) = lObj: n = 7
    Err.Clear: n = Fix(a(0))
    Say "L09|Fix(a(0)) live|n=" & n & "|" & RR()

    d = 7
    Err.Clear: d = GetLive() / 2
    Say "L10|GetLive()/2|d=" & d & "|" & RR()

    Say "B309Main-DONE"
End Sub
