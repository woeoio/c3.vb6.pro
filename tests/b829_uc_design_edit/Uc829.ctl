VERSION 5.00
Begin VB.UserControl Uc829 
   ClientHeight    =   420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1020
   Begin VB.TextBox Txt 
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   900
   End
End
Attribute VB_Name = "Uc829"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private m_KeyPress As Long
Private m_KeyDown As Long
Private m_Change As Long
Private m_Click As Long
Private m_MouseDown As Long
Private m_MouseUp As Long
Private m_F4 As Long

Private Sub Txt_Change()
    m_Change = m_Change + 1
End Sub

Private Sub Txt_Click()
    m_Click = m_Click + 1
End Sub

Private Sub Txt_KeyDown(KeyCode As Integer, Shift As Integer)
    m_KeyDown = m_KeyDown + 1
    If KeyCode = 115 Then m_F4 = m_F4 + 1
End Sub

Private Sub Txt_KeyPress(KeyAscii As Integer)
    m_KeyPress = m_KeyPress + 1
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub

Private Sub Txt_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    m_MouseDown = m_MouseDown + 1
End Sub

Private Sub Txt_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    m_MouseUp = m_MouseUp + 1
End Sub

Public Sub RunChecks()
    Dim h As LongPtr
    h = Txt.hWnd
    ' '1' accepted, 'a' swallowed by KeyPress (KeyAscii=0), '2' accepted.
    SendMessageW h, &H102&, CLngPtr(49), CLngPtr(1)
    SendMessageW h, &H102&, CLngPtr(97), CLngPtr(1)
    SendMessageW h, &H102&, CLngPtr(50), CLngPtr(1)
    Debug.Print "B829-TEXT=" & Txt.Text
    Debug.Print "B829-KEYPRESS=" & CStr(m_KeyPress)
    Debug.Print "B829-CHANGE=" & CStr(m_Change)
    ' F4 (VK_F4 = 0x73) reaches Txt_KeyDown.
    SendMessageW h, &H100&, CLngPtr(115), CLngPtr(0)
    Debug.Print "B829-F4=" & CStr(m_F4) & ":" & CStr(m_KeyDown)
    ' Left button down/up on the design EDIT raises MouseDown/MouseUp/Click.
    SendMessageW h, &H201&, CLngPtr(1), CLngPtr(5 Or (5 * 65536))
    SendMessageW h, &H202&, CLngPtr(0), CLngPtr(5 Or (5 * 65536))
    Debug.Print "B829-MOUSE=" & CStr(m_MouseDown) & ":" & CStr(m_MouseUp) & ":" & CStr(m_Click)
End Sub