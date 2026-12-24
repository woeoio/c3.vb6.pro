VERSION 5.00
Begin VB.UserControl Uc838 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   480
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   480
End
Attribute VB_Name = "Uc838"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private m_Picture As Picture
Private m_Log As Long

Public Property Set Skin(ByVal New_Skin As Picture)
    Set m_Picture = New_Skin
End Property

Public Function HasSkin() As String
    HasSkin = CStr(Not (m_Picture Is Nothing))
End Function

Public Sub Report()
    m_Log = 1
    UserControl.Refresh
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Set m_Picture = PropBag.ReadProperty("Skin", Nothing)
End Sub

Private Sub UserControl_Paint()
    If m_Log Then
        If m_Picture Is Nothing Then
            Debug.Print "B838-PX=NONE"
        Else
            UserControl.PaintPicture m_Picture, 0, 0, 60, 60, 0, 0, 106, 106
            Debug.Print "B838-PX=" & CStr(GetPixel(UserControl.hDC, 1, 1))
            m_Log = 0
        End If
    End If
End Sub
