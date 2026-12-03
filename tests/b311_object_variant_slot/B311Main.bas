Attribute VB_Name = "B311Main"
' 第三百零一刀 (§11.283): 对象进**变体/UDT 槽**后的各站读数 + 写语境的 91 + 空 With。
' 真机读数 (VB6Mini P339, 二十格): 变体装活 Collection 时 Abs/+/& 答 438 (没有默认成员),
' Nothing 答 13; Len 例外 (450/91); UDT 的 Object 字段 91/450; 写语境 nObj.P=1 答 91,
' 右值先出错时保右值 (Boom ⇒ 5); 空 With 体不碰接收者 (err=0)。
Public gObj As Object

Type TUdt
    o As Object
End Type

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Private Function Boom() As Long
    Err.Raise 5
    Boom = 0
End Function

Public Sub Main()
    On Error Resume Next
    Dim lObj As Object
    Set lObj = New Collection
    Set gObj = lObj

    Dim nObj As Object
    Dim v As Variant
    Dim u As TUdt
    Dim x As Object
    Dim n As Long
    Dim s As String
    Dim dt As Date
    Dim c As Currency

    Set v = lObj
    n = 7: Err.Clear
    n = Abs(v)
    Say "X01|Abs(v) obj|n=" & n & "|" & RR()

    Set v = Nothing
    n = 7: Err.Clear
    n = Abs(v)
    Say "X02|Abs(v) Nothing|n=" & n & "|" & RR()

    Set v = lObj
    n = 7: Err.Clear
    n = v + 1
    Say "X03|v+1 obj|n=" & n & "|" & RR()

    n = 7: Err.Clear
    n = Len(v)
    Say "X04|Len(v) obj|n=" & n & "|" & RR()

    s = "Z": Err.Clear
    s = v & "x"
    Say "X05|v&x obj|s=[" & s & "]|" & RR()

    n = 7: Err.Clear
    n = Abs(u.o)
    Say "X06|Abs(u.o) Nothing|n=" & n & "|" & RR()

    Set u.o = lObj
    n = 7: Err.Clear
    n = Abs(u.o)
    Say "X07|Abs(u.o) live|n=" & n & "|" & RR()

    Set x = Nothing
    Err.Clear
    Set x = nObj.Count
    Say "X08|Set x=nObj.Count|xNull=" & (x Is Nothing) & "|" & RR()

    dt = #1/1/2000#
    Err.Clear
    dt = nObj.Count
    Say "X09|dt=nObj.Count|kept=" & (dt = #1/1/2000#) & "|" & RR()

    c = 7
    Err.Clear
    c = nObj.Count
    Say "X10|c=nObj.Count|kept=" & (c = 7) & "|" & RR()

    n = 7: Err.Clear
    With nObj
    End With
    Say "X11|With empty|n=" & n & "|" & RR()

    n = 7: Err.Clear
    With nObj
        n = 1
    End With
    Say "X12|With assign|n=" & n & "|" & RR()

    n = 7: Err.Clear
    With nObj
        n = .Count
    End With
    Say "X13|With read|n=" & n & "|" & RR()

    n = 7: Err.Clear
    n = nObj.Count
    Say "X14|n=nObj.Count|n=" & n & "|" & RR()

    Set v = Nothing
    n = 7: Err.Clear
    n = v + 1
    Say "X15|Nothing+1|n=" & n & "|" & RR()

    n = 7: Err.Clear
    n = Len(v)
    Say "X16|Len(v) Nothing|n=" & n & "|" & RR()

    s = "Z": Err.Clear
    s = v & "x"
    Say "X17|Nothing&x|s=[" & s & "]|" & RR()

    Err.Clear
    nObj.P = 1
    Say "X18|nObj.P=1|" & RR()

    Err.Clear
    nObj.P = Boom()
    Say "X19|nObj.P=Boom|" & RR()

    Err.Clear
    Set nObj.P = lObj
    Say "X20|Set nObj.P=lObj|" & RR()

    Say "B311Main-DONE"
End Sub