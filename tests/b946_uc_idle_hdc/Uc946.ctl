VERSION 5.00
Begin VB.UserControl Uc946 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
End
Attribute VB_Name = "Uc946"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_lngHdc As LongPtr
Private m_lngDpi As Long
Private m_lngBmp As LongPtr
Private m_lngDCBack As LongPtr

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_lngHdc = UserControl.hDC
    m_lngDpi = GetDeviceCaps(UserControl.hDC, 88)
    m_lngDCBack = CreateCompatibleDC(UserControl.hDC)
    m_lngBmp = CreateCompatibleBitmap(UserControl.hDC, 120, 80)
End Sub

Public Property Get HdcAtRead() As Boolean
    HdcAtRead = (m_lngHdc <> 0)
End Property

Public Property Get DpiAtRead() As Long
    DpiAtRead = m_lngDpi
End Property

Public Property Get BmpAtRead() As Boolean
    BmpAtRead = (m_lngBmp <> 0)
End Property

Public Property Get IdleHdcValid() As Boolean
    IdleHdcValid = (UserControl.hDC <> 0)
End Property

Private Sub UserControl_Terminate()
    If m_lngBmp <> 0 Then DeleteObject m_lngBmp
    If m_lngDCBack <> 0 Then DeleteDC m_lngDCBack
End Sub