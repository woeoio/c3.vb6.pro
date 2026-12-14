VERSION 5.00
Begin VB.UserControl Uc403 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc403"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Regression fixture (账 #305 第四百三刀): the ambient UserControl.MousePointer written and read
' with a BARE identifier, exactly like McListBox.ctl (:1619/1621 `MousePointer = vbArrow/vbCustom`
' inside a non-MousePointer proc). Before the fix this fell to a generic identifier assignment ->
' bare `MousePointer = ...` -> C2065 (undefined). After adding HPF_BARE to the row + the bare-write
' route (vb6_UC_SetMousePointer, which also writes vb6_UserControl_MousePointer), the write compiles
' and a subsequent bare read round-trips. Note: this UC deliberately has NO Property Get/Let
' MousePointer, so the bare name resolves to the ambient (classes that own their MousePointer
' property are handled by the retSlot path and are NOT affected by this route).
Private Sub UserControl_Initialize()
    MousePointer = vbArrow
    MousePointer = vbCustom
    Dim m As Long
    m = UserControl.MousePointer
    Debug.Print "B403-MP=" & m
End Sub
