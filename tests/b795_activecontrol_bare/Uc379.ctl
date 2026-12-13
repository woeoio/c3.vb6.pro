VERSION 5.00
Begin VB.UserControl Uc379 
   ClientHeight    =   800
   ClientWidth     =   1200
   ScaleHeight     =   800
   ScaleWidth      =   1200
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1080
   End
End
Attribute VB_Name = "Uc379"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 379 (b795): a UserControl body references the IMPLICIT `Me.ActiveControl` by its BARE
' name `ActiveControl` (VB6: the contained control that currently has focus). It is not a
' declared symbol and it is not written as `UserControl.ActiveControl`, so it does not route
' through the host-pseudo member table; before this blade it fell to the undeclared-identifier
' fallback and was emitted as a bare C token `ActiveControl` -> C2065. The fix folds the bare
' identifier to the existing focused-control accessor vb6_Screen_ActiveControl() (same authority
' as the qualified .ActiveControl member), yielding a pointer comparison in `Is`.
Public Function IsFocused() As Boolean
    If Not Text1 Is ActiveControl Then
        IsFocused = False
    Else
        IsFocused = True
    End If
End Function
