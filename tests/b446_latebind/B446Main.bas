Option Explicit

' 账 #305 第二百六十二刀 (丙): 晚绑定出口的「非 IDispatch 接收者」护栏 —— 三种形状钉在**一个**计数里。
' 形状一 (宿主伪对象): RTL 内建 Collection 不是 IDispatch, 但宿主模型应答 ⇒ **0 漏**。
' 形状二 (工程类进 Object 槽): 应发包装器 ⇒ **0 漏**; 这里要是响了一声, 那就是晚绑定真落空了。
' 形状三 (负控): Nothing 接收者 ⇒ **恰好 1 漏** —— 护栏不响, 就是护栏自己坏了。
Public gObj As Object

Sub Main()
    Dim col As Object
    Set col = New Collection
    Dim nCnt As Long
    nCnt = col.Count
    Debug.Print "B446-coll=" & nCnt

    Set gObj = New B446Cls
    Dim sPing As String
    sPing = gObj.Ping()
    Debug.Print "B446-ping=" & sPing

    ' §11.282 (第三百刀): 静态 Object 变量上的成员调用现在先过 vb6_ObjectRequireSet
    ' （Nothing ⇒ 91），与真机 P338 M09 同档 —— 所以这一发**不再**进晚绑定、不落 miss。
    ' 负控改由变体槽承担：Empty 变体经 vb6_VariantToObject 交回 NULL，仍走进
    ' vb6_ComCall(NULL, …) ⇒ 恰好 1 声 miss（护栏本身仍然被证明能响）。
    Dim z As Object
    On Error Resume Next
    z.Ping()
    Dim vz As Variant
    vz.Ping()
    On Error GoTo 0
    Debug.Print "B446-DONE"
End Sub
