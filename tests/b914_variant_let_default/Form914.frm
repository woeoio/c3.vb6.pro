VERSION 5.00
Begin VB.Form Form914 
   Caption         =   "B914"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition =   3
End
Attribute VB_Name = "Form914"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub TakePic(ByRef q As StdPicture, ByRef dst As B914Item)
    dst.Icon = q
End Sub

Private Sub Form_Load()
    Dim p As StdPicture
    Dim v As Variant
    Dim d As B914Def
    Dim it As B914Item
    Dim it2 As B914Item
    Set p = LoadPicture(App.Path & "\..\tests\b914_variant_let_default\B914.bmp")
    Let v = p
    Debug.Print "B914-PICTURE=" & CStr(v <> 0)
    Set d = New B914Def
    Let v = d
    Debug.Print "B914-DEFAULT=" & CStr(CLng(v))
    Set it = New B914Item
    it.Icon = p
    Debug.Print "B914-PROP=" & CStr(it.Icon <> 0)
    Set it2 = New B914Item
    TakePic p, it2
    Debug.Print "B914-PARAM=" & CStr(it2.Icon <> 0)
    Debug.Print "B914-DONE"
    Unload Me
End Sub