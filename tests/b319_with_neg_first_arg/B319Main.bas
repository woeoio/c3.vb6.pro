Attribute VB_Name = "B319Main"
' 账 #305 §11.300（第三百二十刀）：With 块里的前导点成员 + 负数首参。
'
'   With c
'       .Add -10
'   End With
'
' 前导点成员在 AST 里是 **WithMemberExpr**，而语句级「负数首参折叠」的判据只认
' MemberAccessExpr ⇒ 整句落空，发成
'   (vb6_ComGetIntProp(_vb6_with_0, L"Add") - 10);
' 也就是「读一个叫 Add 的属性再减 10」。编得过，运行期要么 438
' （VB6 Runtime Error: Object doesn't support this property or method），
' 要么静默少一行数据 —— filterList / Charts2020 的 ucChartArea 都是这样。
'
' VB6 语句级没有「表达式语句」，所以裸成员访问后跟 -数字 只能是调用的负数首参。
' 显式接收者 (`c.Add -3`) 一直是对的，本条只补 WithMemberExpr 那一形。
' 读数来自 C3 生成 exe 与 VB6 逐位对照（Collection 存 -10 / -15 / 7 / -3）。
Option Explicit

Private Sub Say(ByVal s As String)
    Debug.Print s
End Sub

Public Sub Main()
    Dim c As Collection
    Set c = New Collection
    With c
        .Add -10
        .Add -15
        .Add 7
    End With
    Say "B319-1=" & c(1)
    Say "B319-2=" & c(2)
    Say "B319-3=" & c(3)
    Say "B319-COUNT=" & c.Count
    ' 显式接收者同一口径（回归保护：这一形改前就对）
    c.Add -3
    Say "B319-4=" & c(4)
    Say "B319Main-DONE"
End Sub
