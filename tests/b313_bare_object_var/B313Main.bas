Attribute VB_Name = "B313Main"
' 第三百零三刀 (§11.285): **裸对象变量**进 Variant（`v = lObj`，不带 Set）。
' 真机读数（VB6Mini P341/P343/P344）：
'   Nothing ⇒ 91、活对象 ⇒ 450（工程类实例无默认成员 ⇒ 438），三档**目标都保持**原值
'   （v=7 仍是 2[7]）；`v = Nothing` 字面量相反 —— 目标先清成 Empty 再报 91；
'   带 Set 才是 vt=9 + err=0。默认成员那一档（As Object 持有带默认成员的类 ⇒ 42）
'   已接：见 tests/b314_slot_default_member 的 D01/D02。
Public gLive As Object

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|" & "[" & Err.Description & "]"
End Function

Private Function VT(ByRef v As Variant) As String
    Select Case VarType(v)
    Case 0
        VT = "vt=0"
    Case 2
        VT = "vt=2[" & CStr(v) & "]"
    Case 8
        VT = "vt=8[" & CStr(v) & "]"
    Case 9
        VT = "vt=9"
    Case Else
        VT = "vt=" & CStr(VarType(v))
    End Select
End Function

Public Sub Main()
    On Error Resume Next
    Dim v As Variant
    Dim nObj As Object
    Dim lObj As Object
    Dim oObj As Object
    Dim c As Collection
    Dim tObj As B313Cls
    Dim n As Long
    Dim s As String

    Set lObj = New Collection
    Set gLive = lObj
    Set oObj = New B313Cls
    Set tObj = New B313Cls
    Set nObj = Nothing

    v = 7: Err.Clear
    v = nObj
    Say "X01|v=7 v=nObj|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = lObj
    Say "X02|v=7 v=lObj|" & VT(v) & "|" & RR()

    v = Empty: Err.Clear
    v = nObj
    Say "X03|v=Empty v=nObj|" & VT(v) & "|" & RR()

    v = Empty: Err.Clear
    v = lObj
    Say "X04|v=Empty v=lObj|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = nObj
    Say "X05|v=7 Set v=nObj|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = lObj
    Say "X06|v=7 Set v=lObj|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = Nothing
    Say "X07|v=7 v=Nothing|" & VT(v) & "|" & RR()

    v = "S": Err.Clear
    v = lObj
    Say "X08|v=S v=lObj|" & VT(v) & "|" & RR()

    n = -1: Err.Clear
    n = lObj.Count
    Say "X09|lObj.Count after raises|n=" & n & "|" & RR()

    Set c = New Collection
    v = 7: Err.Clear
    v = c
    Say "X10|v=7 v=c(As Collection)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = tObj
    Say "X11|v=7 v=tObj(As B313Cls)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = oObj
    Say "X12|v=7 v=oObj(As Object,class no default)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = tObj
    Say "X13|Set v=tObj|IsObject=" & CStr(IsObject(v)) & " TypeName=" & TypeName(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = oObj
    Say "X14|Set v=oObj|IsObject=" & CStr(IsObject(v)) & " TypeName=" & TypeName(v) & "|" & RR()

    Say "B313Main-DONE"
End Sub