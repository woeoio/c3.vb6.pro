VERSION 5.00
Begin VB.UserControl Uc385 
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
   Begin VB.ListBox lstInner 
      Height          =   615
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "Uc385"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 385 (b801): a UserControl with ONE design-time child that is a VB.ListBox (`lstInner`),
' placed on a form. C3's UC design-child creation emission (cgen_form.cpp ucHostInit loop) covers
' TextBox/Timer/PictureBox/Label/Image/ListView/project-UC, but NOT ListBox/ComboBox/Button/Frame.
' So the design slot `vb6_hwnd_lstInner` (= *vb6_UC_DesignSlotOf(me,"lstInner")) is declared but no
' vb6_UC_CreateDesign* is emitted for a ListBox -> the slot stays NULL and the control never exists.
' This is exactly why CheckBoxCombo demo's design child `lstListCheckBox` (a ListBox) is missing.
' Fix (this blade): add RTL vb6_UC_CreateDesignListBox + a backend case for FrmControlType::ListBox.
Public Function Count() As Long
    Count = lstInner.ListCount
End Function
