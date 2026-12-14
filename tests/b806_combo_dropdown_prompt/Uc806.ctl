VERSION 5.00
Begin VB.UserControl Uc806 
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
End
Attribute VB_Name = "Uc806"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 392 (b806): a UC-hosted dynamic VB.ComboBox must carry its default prompt text.
' Regression for the CheckBoxCombo demo, which shows "---Select item(s)---" /
' "---Select Countries---" on open. Root cause: Controls.Add built the combo as
' CBS_DROPDOWNLIST (no Edit child, SetWindowText ignored). VB6 default ComboBox Style is
' 0 (Dropdown) with an Edit child -- exactly what the UC subclasses (its SethWnd does
' FindWindowEx(cmb.hWnd, 0, "", "") to grab that Edit). So after `cmb.Text = PROMPT`,
' reading `cmb.Text` back must yield the prompt, and the combo must expose an Edit child.

Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long

Private Const PROMPT806 As String = "---PROMPT806---"

Dim WithEvents cmb806 As ComboBox

Private Sub UserControl_Initialize()
    Set cmb806 = UserControl.Controls.Add("VB.ComboBox", "cmb806")
End Sub

Public Sub Set806()
    cmb806.Text = PROMPT806
End Sub

' Round-trip the prompt through the VB6 property (host-model read of "Text"). On the old
' CBS_DROPDOWNLIST style the combo has no edit and reads back empty; on CBS_DROPDOWN it
' returns the prompt.
Public Function TxtViaProp806() As String
    TxtViaProp806 = cmb806.Text
End Function

' The proof it is an editable combo (CBS_DROPDOWN / Style 0), not DropdownList.
Public Function HasEdit806() As Long
    If FindWindowEx(cmb806.hWnd, 0, "Edit", vbNullString) <> 0 Then HasEdit806 = 1
End Function
