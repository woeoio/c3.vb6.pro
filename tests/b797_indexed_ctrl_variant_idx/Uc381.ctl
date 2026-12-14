VERSION 5.00
Begin VB.UserControl Uc381 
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
Attribute VB_Name = "Uc381"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 381 (b797): the indexed ListBox/ComboBox accessors (vb6_GetSelected / vb6_SetSelected /
' vb6_GetListItem / vb6_RemoveItem) take an `int index` in RTL, but a VB caller frequently passes
' an `As Variant` index (CheckBoxCombo.RemoveItem(ByVal Index_or_Item As Variant) does
' .Selected(Index_or_Item) / .List(Index_or_Item) / .RemoveItem Index_or_Item inside With). Before
' this blade the Variant was delivered raw to the int parameter -> C2440. The fix (ctrlIndexIntArg)
' wraps a definitely-Variant index in vb6_VariantToLong; likewise a Variant value for
' `.Selected(i) = IIf(...)` (vb6_IIfVariant) is folded to vb6_VariantToBool. Real int / literal
' indexes are left untouched. This fixture must build clean (rc=0).
Public Function Probe(ByVal ix As Variant) As String
    Dim s As String
    With List1
        If .Selected(ix) Then
            .Selected(ix) = False
        End If
        s = .List(ix)
        .RemoveItem ix
    End With
    List1.Selected(ix) = IIf(ix = 0, True, False)
    Probe = s
End Function
