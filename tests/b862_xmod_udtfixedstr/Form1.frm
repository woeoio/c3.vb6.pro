VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "B862"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4500
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim r As TNotif
    r.szTip = "abc" & vbNullChar
    Debug.Print "B862-DIRECT-POS=" & CStr(InStr(r.szTip, vbNullChar))
    Debug.Print "B862-DIRECT-LEFT=" & Left$(r.szTip, 3)
    With r
        .szTip = "xyz" & vbNullChar
        .uID = 1
        Debug.Print "B862-WITH-POS=" & CStr(InStr(.szTip, vbNullChar))
        Debug.Print "B862-WITH-LEFT=" & Left$(.szTip, 3)
        Debug.Print "B862-WITH-UID=" & CStr(.uID)
    End With
    Debug.Print "B862-LEN=" & CStr(Len(r.szTip))
    Debug.Print "B862-DONE"
    Unload Me
End Sub