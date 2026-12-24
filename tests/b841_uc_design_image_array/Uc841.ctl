VERSION 5.00
Begin VB.UserControl Uc841 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   Begin VB.Image imgButton 
      Height          =   480
      Index           =   0
      Left            =   60
      Picture         =   "Uc841.ctx":0000
      Top             =   60
      Width           =   480
   End
   Begin VB.Image imgButton 
      Height          =   480
      Index           =   1
      Left            =   60
      Picture         =   "Uc841.ctx":0100
      Top             =   60
      Width           =   480
   End
End
Attribute VB_Name = "Uc841"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private m_Index As Long
Private m_Log As Long

Public Sub ShowPic(ByVal i As Long)
    Debug.Print "B841-ARRC=" & CStr(Me.imgButton.Count) & ":" & CStr(Me.imgButton.LBound) & ":" & CStr(Me.imgButton.UBound)
    m_Index = i
    m_Log = 1
    UserControl.Refresh
End Sub

Private Sub UserControl_Paint()
    If m_Log Then
        UserControl.PaintPicture imgButton(m_Index).Picture, 0, 0, 60, 60, 0, 0, 106, 106
        Debug.Print "B841-I" & CStr(m_Index) & "=" & CStr(GetPixel(UserControl.hDC, 1, 1))
        m_Log = 0
    End If
End Sub
