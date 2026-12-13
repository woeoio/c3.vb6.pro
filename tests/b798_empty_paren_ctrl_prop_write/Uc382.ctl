VERSION 5.00
Begin VB.UserControl Uc382 
   ClientHeight    =   1200
   ClientWidth     =   1600
   ScaleHeight     =   1200
   ScaleWidth      =   1600
   Begin VB.ListBox List1 
      Height          =   720
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1320
   End
End
Attribute VB_Name = "Uc382"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 382 (b798): a scalar control property written as an EMPTY-PAREN call in an assignment
' target -- `List1.MousePointer() = v` (CheckBoxCombo Property Let MousePointer wrote exactly this
' for lstListCheckBox -> C2106 "left operand must be lvalue"). Old code guarded the control-prop
' write interception with `!positional.empty()`, so the empty-argument form fell through to the
' generic path which emitted the READ function as an lvalue (vb6_GetMousePointer(hwnd) = v).
' The fix drops that guard: with empty positional the interception emits the RTL SETTER with no
' index argument -- vb6_SetMousePointer((void*)vb6_hwnd_List1, v). Must build clean (rc=0).
Public Sub ApplyMousePointer(ByVal v As Long)
    List1.MousePointer() = v
End Sub
Public Sub ApplyEnabled(ByVal b As Boolean)
    List1.Enabled() = b
End Sub
