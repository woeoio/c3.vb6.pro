VERSION 5.00
Begin VB.Form frmLine
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   ScaleHeight     =   3015
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1
      Height          =   1815
      Left            =   240
      Top             =   240
      Width           =   2655
   End
End
Attribute VB_Name = "frmLine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Compile-only: CS Internet Tools PRO.bas uses `pb.Line (0,0)-(x,y), , BF`
' (omitted color argument); parser must keep the slot and mark it omitted.
Public Sub ProbeLine()
    Picture1.Line (0, 0)-(10, 10), , BF
    ' CS Internet Tools PRO.bas: second point with -Step(...)
    Picture1.Line (0, 0)-Step(10, 10), , BF
    ' CS Internet Tools PRO.bas (Draw_Make3d): chained COM property as ScaleX arg
    Me.ScaleX Me.Picture.Height, 8, 1
    Me.ScaleY Me.Picture.Width, 8, 1
    ' CS Internet Tools FrmBandwidth: String Caption -> Long conversion (parse, not pointer)
    Dim capN As Long
    capN = Me.Caption
End Sub
