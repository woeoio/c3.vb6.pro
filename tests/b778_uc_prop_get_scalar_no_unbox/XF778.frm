VERSION 5.00
Begin VB.Form XF778 
   Caption         =   "XF778"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4680
   StartUpPosition =   3  'Windows Default
   Begin B778.UcS S1 
      Height          =   600
      Left            =   120
      Top             =   120
      Width           =   1200
   End
   Begin B778.UcO O1 
      Height          =   600
      Left            =   120
      Top             =   900
      Width           =   1200
   End
End
Attribute VB_Name = "XF778"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' The regression target: S1.P is a form-placed UserControl property whose
' concrete getter returns int32. Because a same-named class-returning property
' (UcO.P) collides in the module symbol table, the compiler used to infer
' UcS.P as Variant and wrap the assignment as vb6_VariantToLong(int32) -> C2440.
Public Sub DoRead()
    Dim i As Long
    Dim d As clsD
    i = S1.P
    Set d = O1.P
    Debug.Print "B778-I=" & CStr(i)
End Sub
