Attribute VB_Name = "B649Use"
' 账 §56.57（C2198 族）：Optional 形参的 `_has_` 尾标记在**窗体模块 → 模块限定调用**路上漏发。
'
'   Private Sub Form_Load()
'       B649Use.OptCallee          ' 零实参、无括号
'   End Sub
'
' PhotoDemon 同形：MainWindow.frm 的 `Menus.UpdateAgainstCurrentTheme`
' （声明 Optional ByVal redrawMenuBar As Boolean = True）。
' 模块内自呼（.bas → .bas）今天是对的，所以本夹子必须由**窗体模块**发起。
Option Explicit

Public Sub OptCallee(Optional ByVal flag As Boolean = True)
    Debug.Print "OPT=" & flag
End Sub

Public Sub Main()
    Load XOptForm
    Unload XOptForm
    Debug.Print "B649-DONE"
End Sub
