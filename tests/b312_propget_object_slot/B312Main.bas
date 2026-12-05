Attribute VB_Name = "B312Main"
' 第三百零二刀 (§11.284): 类实例 **Property Get 返回槽**（`c.Prop` 声明 As Object）。
' 真机读数（VB6Mini P340，十九格）：Abs / Len / & / + 四站 Nothing ⇒ 91、活对象 ⇒ 450，
' 目标一个字不写；Variant 目标 **不带 Set** 时 91/450 且目标被清成 Empty（vt=0），
' 带 Set 才是 vt=9 + err=0；而 `v = Boom()` / `v = Abs(lObj)` 那一族保持旧值。
Public gLive As Object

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
    Set GetLive = gLive
End Function

Private Function Boom() As Long
    Err.Raise 5
    Boom = 0
End Function

Public Sub Main()
    On Error Resume Next
    Dim c As B312Cls
    Dim lObj As Object
    Dim n As Long
    Dim s As String
    Dim v As Variant

    Set lObj = New Collection
    Set gLive = lObj
    Set c = New B312Cls

    c.SetObj Nothing
    n = 7: Err.Clear
    n = Abs(c.Prop)
    Say "X01|Abs(c.Prop) Nothing|n=" & n & "|" & RR()

    c.SetObj lObj
    n = 7: Err.Clear
    n = Abs(c.Prop)
    Say "X02|Abs(c.Prop) live|n=" & n & "|" & RR()

    c.SetObj Nothing
    n = 7: Err.Clear
    n = Len(c.Prop)
    Say "X03|Len(c.Prop) Nothing|n=" & n & "|" & RR()

    c.SetObj lObj
    n = 7: Err.Clear
    n = Len(c.Prop)
    Say "X04|Len(c.Prop) live|n=" & n & "|" & RR()

    c.SetObj Nothing
    s = "Z": Err.Clear
    s = c.Prop & "x"
    Say "X05|c.Prop&x Nothing|s=[" & s & "]|" & RR()

    c.SetObj lObj
    s = "Z": Err.Clear
    s = c.Prop & "x"
    Say "X06|c.Prop&x live|s=[" & s & "]|" & RR()

    c.SetObj Nothing
    n = 7: Err.Clear
    n = c.Prop + 1
    Say "X07|c.Prop+1 Nothing|n=" & n & "|" & RR()

    c.SetObj lObj
    n = 7: Err.Clear
    n = c.Prop + 1
    Say "X08|c.Prop+1 live|n=" & n & "|" & RR()

    c.SetObj Nothing
    v = Empty: Err.Clear
    v = c.Prop
    Say "X09|v=c.Prop Nothing|vt=" & VarType(v) & "|" & RR()

    c.SetObj lObj
    v = Empty: Err.Clear
    v = c.Prop
    Say "X10|v=c.Prop live|vt=" & VarType(v) & "|" & RR()

    c.SetObj Nothing
    v = Empty: Err.Clear
    Set v = c.Prop
    Say "X11|Set v=c.Prop Nothing|vt=" & VarType(v) & "|" & RR()

    c.SetObj lObj
    v = Empty: Err.Clear
    Set v = c.Prop
    Say "X12|Set v=c.Prop live|vt=" & VarType(v) & "|" & RR()

    c.SetObj Nothing
    v = 7: Err.Clear
    v = c.Prop
    Say "X13|v=7 v=c.Prop Nothing|vt=" & VarType(v) & "[" & v & "]|" & RR()

    c.SetObj lObj
    v = 7: Err.Clear
    v = c.Prop
    Say "X14|v=7 v=c.Prop live|vt=" & VarType(v) & "[" & v & "]|" & RR()

    v = 7: Err.Clear
    v = GetObj()
    Say "X15|v=7 v=GetObj() Nothing|vt=" & VarType(v) & "[" & v & "]|" & RR()

    v = 7: Err.Clear
    v = GetLive()
    Say "X16|v=7 v=GetLive() live|vt=" & VarType(v) & "[" & v & "]|" & RR()

    v = 7: Err.Clear
    v = Boom()
    Say "X17|v=7 v=Boom()|vt=" & VarType(v) & "[" & v & "]|" & RR()

    v = 7: Err.Clear
    v = Abs(lObj)
    Say "X18|v=7 v=Abs(lObj)|vt=" & VarType(v) & "[" & v & "]|" & RR()

    v = 7: Err.Clear
    v = Int(lObj)
    Say "X19|v=7 v=Int(lObj)|vt=" & VarType(v) & "[" & v & "]|" & RR()

    Say "B312Main-DONE"
End Sub