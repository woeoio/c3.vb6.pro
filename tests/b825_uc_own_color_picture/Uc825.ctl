VERSION 5.00
Begin VB.UserControl Uc825 
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
End
Attribute VB_Name = "Uc825"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type POINTAPI
    x As Long
    y As Long
End Type
Private Declare PtrSafe Function GetPixel Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare PtrSafe Function MoveToEx Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long, ByRef lppt As POINTAPI) As Long
Private Declare PtrSafe Function LineTo Lib "gdi32" (ByVal hdc As LongPtr, ByVal x As Long, ByVal y As Long) As Long

Private m_P As Picture
Private m_PicSet As Long
Private m_BackSet As Long
Private m_ForeSet As Long
Private m_PaintDone As Long

Public Property Get Picture() As Picture
    Set Picture = m_P
End Property

Public Property Set Picture(ByVal New_P As Picture)
    Set m_P = New_P
    m_PicSet = m_PicSet + 1
End Property

Public Property Get BackColor() As OLE_COLOR
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal New_BackColor As OLE_COLOR)
    m_BackSet = m_BackSet + 1
    UserControl.BackColor() = New_BackColor
End Property

Public Property Get ForeColor() As OLE_COLOR
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal New_ForeColor As OLE_COLOR)
    m_ForeSet = m_ForeSet + 1
    UserControl.ForeColor() = New_ForeColor
End Property

Public Function PicState() As String
    PicState = CStr(m_PicSet) & ":" & CStr(m_P Is Nothing)
End Function

Public Function ColorState() As String
    ColorState = CStr(m_BackSet) & ":" & CStr(m_ForeSet)
End Function

Private Sub UserControl_Paint()
    If m_PaintDone = 0 Then
        m_PaintDone = 1
        Dim pt As POINTAPI
        UserControl.ForeColor = vbRed
        MoveToEx UserControl.hDC, 10, 10, pt
        LineTo UserControl.hDC, 40, 10
        Debug.Print "B825-BG=" & CStr(GetPixel(UserControl.hDC, 1, 1))
        Debug.Print "B825-LINE=" & CStr(GetPixel(UserControl.hDC, 20, 10))
    End If
End Sub