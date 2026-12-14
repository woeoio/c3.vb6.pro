VERSION 5.00
Begin VB.Form F783 
   Caption         =   "B783"
   ClientHeight    =   765
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   3495
   LinkTopic       =   "Form1"
   ScaleHeight     =   765
   ScaleWidth      =   3495
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Test"
      Height          =   495
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "F783"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim obj As Object
    Set obj = Command1
    Dim s As Long
    s = obj.Style
    If s = 0 Then
        Debug.Print "B783-PASS"
    Else
        Debug.Print "B783-FAIL:" & s
    End If
    Unload Me
End Sub
