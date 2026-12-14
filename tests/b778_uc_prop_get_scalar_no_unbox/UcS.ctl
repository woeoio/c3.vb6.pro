VERSION 5.00
Begin VB.UserControl UcS 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "UcS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Same-named property as UcO.P, but returns a SCALAR (Long).
' Emit side must resolve the form-placed control to the concrete
' vb6_UcS_prop_get_P (int32_t) and MUST NOT wrap it in vb6_VariantToLong,
' even though a same-named class-returning property exists elsewhere
' (ComCtlsDemo OLEDraggedItem cluster).
Public Property Get P() As Long
    P = 42
End Property
