VERSION 5.00
Begin VB.Form Fr816Test 
   Caption         =   "b816 test"
   ClientHeight    =   1800
   ClientLeft      =   120
   ClientTop       =   375
   ClientWidth     =   3000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1800
   ScaleWidth      =   3000
   StartUpPosition =   3  'Windows Default
End
Attribute VB_Name = "Fr816Test"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub RunChecks()
    Debug.Print "B816-XIDX=" & CStr(Fr816Main.List1.ListIndex)
    Debug.Print "B816-XCOUNT=" & CStr(Fr816Main.List1.ListCount)
    Debug.Print "B816-XVAL=" & CStr(Val(Fr816Main.Text1))
    Fr816Main.List1.ListIndex = 1
    Debug.Print "B816-XSET=" & CStr(Fr816Main.List1.ListIndex)
End Sub
