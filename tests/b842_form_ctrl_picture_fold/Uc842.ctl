VERSION 5.00
Begin VB.UserControl Uc842 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   480
End
Attribute VB_Name = "Uc842"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private m_Picture As Picture
Private m_Log As Long

Public Property Get Picture() As Picture
    Set Picture = m_Picture
End Property

Public Property Set Picture(ByVal New_Picture As Picture)
    Set m_Picture = New_Picture
    m_Log = 1
    UserControl.Refresh
End Property

Public Function HasPic() As String
    HasPic = CStr(Not (m_Picture Is Nothing))
End Function

Public Sub Report()
    m_Log = 1
    UserControl.Refresh
End Sub

Private Sub UserControl_Paint()
    If m_Log Then
        If m_Picture Is Nothing Then
            Debug.Print "B842-PX=NONE"
        Else
            UserControl.PaintPicture m_Picture, 0, 0, 60, 60, 0, 0, 106, 106
            Debug.Print "B842-PX=" & CStr(GetPixel(UserControl.hDC, 1, 1))
            m_Log = 0
        End If
    End If
End Sub
