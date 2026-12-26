VERSION 5.00
Begin VB.UserControl Uc937 
   ClientHeight    =   600
   ClientWidth     =   800
   ScaleHeight     =   600
   ScaleWidth      =   800
End
Attribute VB_Name = "Uc937"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade b937: vkCommand.ctl declares its own Public Sub Refresh(Optional ...),
' then calls the built-in `UserControl.Refresh` inside that method. The qualified
' built-in helper vb6_UserControl_Refresh takes NO parameters; it must not borrow
' this class's own optional parameter table and emit vb6_UserControl_Refresh(-1, 0)
' (new MSVC rejects that with C2197). The bare `Refresh(False)` call still targets
' the class's own method with the implicit me receiver.
Public Sub Refresh(Optional ByVal ShowFocusRects As Boolean = True)
    If ShowFocusRects Then
        Call UserControl.Refresh
    Else
        Call UserControl.Refresh
    End If
End Sub
Public Sub DoBare()
    Call Refresh(False)
End Sub
Public Sub DoBuiltinNoCall()
    UserControl.Refresh
End Sub
Public Sub DoBuiltinArgs()
    Dim tw As Long
    tw = UserControl.TextWidth("abc")
    UserControl.Size 12, 34
End Sub