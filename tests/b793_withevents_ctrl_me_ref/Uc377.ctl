VERSION 5.00
Begin VB.UserControl Uc377 
   ClientHeight    =   800
   ClientWidth     =   1200
   ScaleHeight     =   800
   ScaleWidth      =   1200
End
Attribute VB_Name = "Uc377"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 377 (b793): a UserControl (class module) declares `Dim WithEvents cmbX As ComboBox`
' and binds it to a dynamically-created control (Controls.Add). The control's HWND lives in
' the instance FIELD me->cmbX. Old codegen emitted the WithEvents-control-variable property
' get/set (and a With-block) using the BARE name `cmbX` -> C2065 undeclared inside the class.
' The prop read/write sites must reference me->cmbX. (On a Form the same var is a file-scope
' global, so bare is correct there -- the fix only qualifies class modules.)
Dim WithEvents cmbX As ComboBox
Private Sub UserControl_Initialize()
    Set cmbX = UserControl.Controls.Add("VB.ComboBox", "cmbX")
    cmbX.Text = "hi"
    With cmbX
        .Width = 500
    End With
End Sub
Public Function ReadT() As String
    ReadT = cmbX.Text
End Function
