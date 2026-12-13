VERSION 5.00
Begin VB.UserControl Uc383 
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
Attribute VB_Name = "Uc383"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 383 (b799): a With block bound to a design control calls a control METHOD that is not in
' any read/zero/one/three-arg method table -- `.Refresh` (CheckBoxCombo: With lstListCheckBox then
' .Refresh). The With FormControl "unknown member" fallback used to emit a raw struct member access
' (`_vb6_with_N.Refresh`) which is C2039 (HWND__ has no member "Refresh"). The fix aligns that
' fallback with the non-With branch (cgen_expr_member_form_builtin) and the With Unknown-ctrlType
' branch: mark it COM-late-bound -> vb6_ComCall(tempVar, L"Refresh", NULL, 0). Must build clean.
Public Sub RepaintList()
    With List1
        .Refresh
    End With
End Sub
Public Sub RepaintListParens()
    With List1
        .Refresh()
    End With
End Sub
