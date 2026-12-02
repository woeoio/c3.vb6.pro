Attribute VB_Name = "B619Main"
Option Explicit

' filterList 刀 (第 350 格): **Variant 槽当 COM 接收者**。
'
' 形参 `ByRef v As Variant`（或 Variant 局部）在 C 侧是整只 vb6_VARIANT，而
' vb6_ComGetIntProp / ComCallObject / ComCall / ComGetObjectProp 收的是 IDispatch*
' —— 直接发就是 C2172「实参不是指针」:
'   vb6_ComGetIntProp((*v), L"Count")          ← 成员读
'   vb6_ComCallObject((*v), L"Exists", …)      ← 成员调用
'   vb6_ComCall((*v), L"RemoveAll", NULL, 0)   ← 无括号方法
' 宿主 filterList 的 `LoadRecordset(rs As Variant)` 整条链（rs.Fields.Count /
' rs(x) / rs.EOF / rs.MoveNext）就断在这里。
' 修法: 接收者位置的 Variant 槽经 variantReceiverToObject 统一换
' vb6_VariantToObjectVal(槽) —— 与「Variant 取对象指针」的唯一主人同名同义。
'
' 用 Scripting.Dictionary 而不是 ADODB.Recordset: 本机 ADO 的 `Open` 语义
' （server 游标 + 无连接）自己就报 0x80040154，与编译器无关（见 .temp/k349/adoprobe.ps1），
' 那台机器上根本走不到这条链。Dictionary 是同一个「Variant 里装着 IDispatch」的形状。
'
' 真 VB6 读数: 619-a=1 / 619-b=True / 619-c=1 / 619-d=2 / 619-e=0 /
'             619-f=0 / 619-g=1 / 619-h=7

Private Sub Probe(ByRef v As Variant)
    Debug.Print "619-a=" & v.Count              ' 成员读 → 对象指针
    Debug.Print "619-b=" & v.Exists("k")        ' 成员调用 (带实参, 返回 Boolean)
    Debug.Print "619-c=" & v("k")               ' 默认成员 (槽下标那一形)
    v.Add "z", 3                                ' 写穿透
    Debug.Print "619-d=" & v.Count
    v.RemoveAll                                 ' 无括号方法
    Debug.Print "619-e=" & v.Count
End Sub

Public Sub Main()
    Dim d As Object
    Dim v As Variant

    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", 1
    Set v = d
    Probe v
    Debug.Print "619-f=" & d.Count              ' 写穿透在调用方可见

    ' 同一问的第二个来源: Variant **局部** (不是形参)
    Set v = d
    d.Add "q", 7
    Debug.Print "619-g=" & v.Count
    Debug.Print "619-h=" & v("q")
End Sub