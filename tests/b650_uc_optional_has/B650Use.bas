Attribute VB_Name = "B650Use"
' 账 §56.57（C2198 族）：工程内 UserControl 里对**私有 Optional 过程**的调用。
'
'   Public Function CheckIt() As Boolean
'       CheckIt = CanRaise(True)
'   End Function
'   Private Function CanRaise(Optional ByVal ignoreTimer As Boolean = False) ...
'
' PhotoDemon 同形：pdAccelerator.ctl 的 `CanIRaiseAnAcceleratorEvent(True)`。
' .ctl 的方法体走 cgen_form_uc_methods.inc 那条路，与 .cls/.bas 的补全不是同一份。
Option Explicit

Public Sub Main()
    Load XUcForm
    Unload XUcForm
    Debug.Print "B650-DONE"
End Sub
