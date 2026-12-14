VERSION 5.00
Begin VB.UserControl Uc358 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc358"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' ComCtlsDemo VListBox FindVirtualItem cluster: a UC event whose parameter is
' declared a CONCRETE scalar (Boolean), raised with an IIf(...) argument. VB6 IIf
' always returns Variant, so the RaiseEvent argument is a vb6_VARIANT; before the
' fix it was passed straight into the int16_t slot -> cl C2440. The emit must
' unbox it (vb6_VariantToBool) for the Boolean parameter.
Public Event Ev(ByVal a As Long, ByVal b As Boolean, ByRef c As Long)

Public Sub Fire(ByVal x As Long, ByRef f As Long)
    f = -1
    RaiseEvent Ev(x, IIf(x = 2, True, False), f)
End Sub
