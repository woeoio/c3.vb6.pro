VERSION 5.00
Begin VB.UserControl Uc938 
   ClientHeight    =   600
   ClientWidth     =   800
   ScaleHeight     =   600
   ScaleWidth      =   800
End
Attribute VB_Name = "Uc938"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' b938: APIBible MySysTray pattern. Bare `Picture` inside a designer
' UserControl is UserControl.Picture (vb6_UserControl_Picture), not an
' implicit Variant Empty and not a leaked class member's Variant.
' Old codegen: Set TrayIcon = Picture -> &(Picture*){vb6_VariantEmpty()} C2440;
'              ReadProperty(..., Picture) -> VariantToObjectVal(vb6_UserControl_Picture) C2440.
Private gTrayIcon As StdPicture
Private Const sTrayIcon = "TrayIcon"

Private Sub UserControl_InitProperties()
    Set TrayIcon = Picture
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    With PropBag
        Set TrayIcon = .ReadProperty(sTrayIcon, Picture)
    End With
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    With PropBag
        .WriteProperty sTrayIcon, gTrayIcon
    End With
End Sub

Public Property Set TrayIcon(Icon As StdPicture)
    Set gTrayIcon = Icon
    Set Picture = Icon
End Property

Public Property Get TrayIcon() As StdPicture
    Set TrayIcon = gTrayIcon
End Property