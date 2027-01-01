VERSION 5.00
Begin VB.Form Form984 
   Caption         =   "B984HyperionCompat"
   ClientHeight    =   1200
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   2400
   LinkTopic       =   "Form1"
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   StartUpPosition =   3
   Begin VB.PictureBox pic 
      Height          =   400
      Index           =   0
      Left            =   120
      ScaleHeight     =   345
      ScaleWidth      =   480
      Top             =   120
      Width           =   540
   End
   Begin VB.PictureBox pic 
      Height          =   400
      Index           =   1
      Left            =   720
      ScaleHeight     =   345
      ScaleWidth      =   480
      Top             =   120
      Width           =   540
   End
   Begin VB.Timer Timer1 
      Enabled         =   -1  'True
      Interval        =   300
      Left            =   1800
      Top             =   600
   End
   Begin VB.PictureBox picOne 
      Height          =   400
      Left            =   120
      ScaleHeight     =   345
      ScaleWidth      =   480
      Top             =   600
      Width           =   540
   End
End
Attribute VB_Name = "Form984"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Dim aKeys(1 To 2) As String
    Dim aItems(1 To 2) As Variant
    Dim s As String
    Dim p As PictureBox
    Dim cnt As Long
    Dim c As Class984

    Debug.Print "B984-START"
    aKeys(1) = "K"
    aItems(1) = "V"
    s = aKeys(1) + Chr$(30) + aItems(1) + Chr$(29)
    Debug.Print "B984-CONCAT-LEN=" & CStr(Len(s))

    Set c = New Class984
    Debug.Print "B984-COL-ITEM=" & c.GetFirst
    c.RemoveFirst
    Debug.Print "B984-COL-COUNT=" & CStr(c.GetCount)

    With c
        .Items.Add 99
    End With
    Debug.Print "B984-COL-AFTER-ADD=" & CStr(c.GetCount)

    For Each p In pic
        cnt = cnt + 1
    Next
    Debug.Print "B984-CTRLARR-FOREACH=" & CStr(cnt)

    If Forms = 1 Then Debug.Print "B984-FORMS-EQ=1"

    With picOne
        Set .Picture = LoadPicture("")
    End With
    Debug.Print "B984-PICTURE-SET"
    Debug.Print "B984-DONE"
    Unload Me
End Sub
