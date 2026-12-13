VERSION 5.00
Begin VB.UserControl Uc378 
   ClientHeight    =   800
   ClientWidth     =   1200
   ScaleHeight     =   800
   ScaleWidth      =   1200
End
Attribute VB_Name = "Uc378"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 378 (b794): a UserControl (class module) declares `Dim WithEvents c4 As ComboBox`
' and binds it to a dynamically-created control via Controls.Add -> the C-side field holds an
' IDispatch object, NOT an HWND. Recognized props (Text) and the OLE/method props
' (OLEDragMode / OLEDropMode / Refresh) must ALL dispatch through COM
' (vb6_ComSetProp / vb6_ComGetIntProp / vb6_ComGetStringProp / vb6_ComCall), never a bare
' struct member (me->c4.OLEDragMode -> old C2224) and never a handle accessor
' (vb6_SetControlText(me->c4 -> object-as-HWND, runtime-wrong). A Form-level
' `Dim WithEvents x As <control>` bound to a design control is a real HWND and stays on the
' handle path; this fixture locks only the class-module (object) representation.
Dim WithEvents c4 As ComboBox
Private Sub UserControl_Initialize()
    Set c4 = UserControl.Controls.Add("VB.ComboBox", "c4")
    c4.OLEDragMode = 1
    c4.OLEDropMode = 0
    c4.Text = "hi"
    c4.Refresh
End Sub
Public Function Probe() As String
    Dim m As Long
    m = c4.OLEDragMode
    If m = 1 Then
        Probe = "B794"
    Else
        Probe = "B794"
    End If
End Function
