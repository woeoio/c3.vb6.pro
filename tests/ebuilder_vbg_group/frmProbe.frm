VERSION 5.00
Begin VB.Form frmProbe
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3015
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1
      Height          =   285
      Left            =   360
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Compile-only probe: `Me.<Ctrl>.<Prop>` numeric property into a String target.
' Before the control-member type oracle fix this emitted vb6_BSTR_Assign(&s, int32)
' (C2440). Never called at runtime.
Public Function Probe() As String
    Dim s As String
    s = Me.Text1.Width
    Probe = s
End Function
