Attribute VB_Name = "B648Use"
' 账 §56.57（C2198 族）：**非数组**控件的 MouseEnter/MouseLeave 处理器带形参。
'
' PhotoDemon 的 picPreview/picInputArrows 等处理器声明为 4 参
' (Button, Shift, x, y)。子类派发 evCallBlockUcIndex 只给「控件数组」那一支
' 按真实签名发实参，非数组一律落 `extern void fn(); fn();`
' ⇒ C2198（PhotoDemon 实测 6 条）。
Option Explicit

Public Sub Main()
    Load XMouseForm
    Unload XMouseForm
    Debug.Print "B648-DONE"
End Sub
