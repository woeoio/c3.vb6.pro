VERSION 5.00
Begin VB.UserControl Uc386 
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
End
Attribute VB_Name = "Uc386"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 386 (b802): minimal repro of the CheckBoxCombo "dynamic Controls.Add combo not showing /
' startup AV". UserControl_Initialize does Controls.Add("VB.ComboBox",...) (needs the ControlsAdd
' native VB.* branch to actually create it). UserControl_ReadProperties then does
' `Set cmbX.MouseIcon = PropBag.ReadProperty("MouseIcon", Nothing)` -- once cmbX is a live host
' object, that Set-ref Picture path reaches vb6_FPP_picFromVar with a bad VARIANT pointer -> AV
' (0xC0000005, read near null). This fixture reproduces that in isolation so the marshaling fix
' (vb6_ComSetRefRcv host branch / Host_SetPropRef Picture) can be pinned + locked.
Dim WithEvents cmbX As ComboBox
Private Sub UserControl_Initialize()
    Set cmbX = UserControl.Controls.Add("VB.ComboBox", "cmbX")
End Sub
Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Set cmbX.MouseIcon = PropBag.ReadProperty("MouseIcon", Nothing)
End Sub
Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("MouseIcon", cmbX.MouseIcon, Nothing)
End Sub
