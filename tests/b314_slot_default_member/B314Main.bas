Attribute VB_Name = "B314Main"
' 第三百零三刀（续，§11.285）: 两个台子一次量完 ——
'   A) **槽形目标**进 Variant（数组元素 / UDT 的 Variant 字段 / 类实例的 Variant 字段 /
'      With 成员）：与裸变量同一站，Nothing ⇒ 91、活对象 ⇒ 450、`= Nothing` 字面量先清再 91，
'      三档目标都保持原值。真机 P345 十格。
'   B) **默认成员**（`Attribute M.VB_UserMemId = 0`）：`As Object` 持有的实例与静态类变量
'      （`Dim t As CDef`）取回默认成员的值（Long ⇒ 3[42]、String ⇒ 8[DEF]），
'      没有默认成员的类一律 438 且目标不动；带 Set 才是对象。真机 P342/P346。
'   ⚠ VB6Mini 的 VarType 对**装对象的 Variant** 答 3（不是 9），所以这一族只问
'      IsObject/TypeName/CStr，不问 VarType（账里 item 2）。
Option Explicit

Public Type TV
    v As Variant
End Type

Private a(1 To 3) As Variant
Private u As TV
Private b As B314Box
Private t As B314Def
Private s As B314DefS
Private c As B314Plain
Private nObj As Object
Private lObj As Object
Private dObj As Object
Private sObj As Object

Private Sub Say(ByVal s2 As String)
    Debug.Print s2
End Sub

Private Function RR() As String
    RR = CStr(Err.Number) & "|[" & Err.Description & "]"
End Function

Private Function VT(ByRef v As Variant) As String
    Select Case VarType(v)
    Case 0
        VT = "vt=0"
    Case 2
        VT = "vt=2[" & CStr(v) & "]"
    Case 3
        VT = "vt=3[" & CStr(v) & "]"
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
    Set lObj = New Collection
    Set nObj = Nothing
    Set t = New B314Def
    Set s = New B314DefS
    Set c = New B314Plain
    Set b = New B314Box
    Set dObj = New B314Def
    Set sObj = New B314DefS

    ' ---- A) 槽形目标 ----
    a(1) = 7: Err.Clear
    a(1) = nObj
    Say "S01|a(1)=7 a(1)=nObj|" & VT(a(1)) & "|" & RR()

    a(1) = 7: Err.Clear
    a(1) = lObj
    Say "S02|a(1)=7 a(1)=lObj|" & VT(a(1)) & "|" & RR()

    u.v = 7: Err.Clear
    u.v = nObj
    Say "S03|u.v=7 u.v=nObj|" & VT(u.v) & "|" & RR()

    u.v = 7: Err.Clear
    u.v = lObj
    Say "S04|u.v=7 u.v=lObj|" & VT(u.v) & "|" & RR()

    b.P = 7: Err.Clear
    b.P = nObj
    Say "S05|b.P=7 b.P=nObj|" & VT(b.P) & "|" & RR()

    b.P = 7: Err.Clear
    b.P = lObj
    Say "S06|b.P=7 b.P=lObj|" & VT(b.P) & "|" & RR()

    u.v = 7: Err.Clear
    With u
        .v = lObj
    End With
    Say "S07|With u .v=7 .v=lObj|" & VT(u.v) & "|" & RR()

    b.P = 7: Err.Clear
    With b
        .P = nObj
    End With
    Say "S08|With b .P=7 .P=nObj|" & VT(b.P) & "|" & RR()

    a(1) = 7: Err.Clear
    a(1) = Nothing
    Say "S09|a(1)=7 a(1)=Nothing|" & VT(a(1)) & "|" & RR()

    u.v = 7: Err.Clear
    u.v = Nothing
    Say "S10|u.v=7 u.v=Nothing|" & VT(u.v) & "|" & RR()

    ' ---- B) 默认成员：静态类变量 ----
    Dim v As Variant
    v = 7: Err.Clear
    v = t
    Say "T01|v=7 v=t(As B314Def default)|" & VT(v) & "|" & RR()

    a(1) = 7: Err.Clear
    a(1) = t
    Say "T02|a(1)=7 a(1)=t|" & VT(a(1)) & "|" & RR()

    u.v = 7: Err.Clear
    u.v = t
    Say "T03|u.v=7 u.v=t|" & VT(u.v) & "|" & RR()

    b.P = 7: Err.Clear
    b.P = t
    Say "T04|b.P=7 b.P=t|" & VT(b.P) & "|" & RR()

    b.P = 7: Err.Clear
    With b
        .P = t
    End With
    Say "T05|With b .P=7 .P=t|" & VT(b.P) & "|" & RR()

    v = 7: Err.Clear
    v = s
    Say "T06|v=7 v=s(As B314DefS default)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = c
    Say "T07|v=7 v=c(As B314Plain no default)|" & VT(v) & "|" & RR()

    u.v = 7: Err.Clear
    u.v = s
    Say "T09|u.v=7 u.v=s(String default)|" & VT(u.v) & "|" & RR()

    a(1) = 7: Err.Clear
    a(1) = c
    Say "T10|a(1)=7 a(1)=c(no default)|" & VT(a(1)) & "|" & RR()

    ' ---- B) 默认成员：As Object 持有的实例 ----
    v = 7: Err.Clear
    v = dObj
    Say "D01|v=7 v=dObj(As Object,Long default)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    v = sObj
    Say "D02|v=7 v=sObj(As Object,String default)|" & VT(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = dObj
    Say "D03|Set v=dObj|IsObject=" & CStr(IsObject(v)) & " TypeName=" & TypeName(v) & "|" & RR()

    v = 7: Err.Clear
    Set v = t
    Say "D04|Set v=t|IsObject=" & CStr(IsObject(v)) & " TypeName=" & TypeName(v) & "|" & RR()

    Say "B314Main-DONE"
End Sub