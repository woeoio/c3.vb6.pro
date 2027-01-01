VERSION 5.00
Begin VB.UserControl Uc986 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc986"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' b986: the 9 AmbientProperties members from the VBRUN typelib that were missing
' (AmbientProperties has 16 read-only members in msvbvm60.dll TYPELIB resource #3).
Private Sub UserControl_Initialize()
    Debug.Print "B986-LCID-POS=" & CStr(Ambient.LocaleID > 0)
    Debug.Print "B986-MR=" & CStr(Ambient.MessageReflect)
    Debug.Print "B986-SU=" & Ambient.ScaleUnits
    Debug.Print "B986-TA=" & CStr(Ambient.TextAlign)
    Debug.Print "B986-UD=" & CStr(Ambient.UIDead)
    Debug.Print "B986-SGH=" & CStr(Ambient.ShowGrabHandles)
    Debug.Print "B986-SH=" & CStr(Ambient.ShowHatching)
    Debug.Print "B986-SM=" & CStr(Ambient.SupportsMnemonics)
    Debug.Print "B986-PAL=" & CStr(Ambient.Palette Is Nothing)
End Sub
