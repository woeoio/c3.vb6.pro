VERSION 5.00
Begin VB.UserControl Uc836 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   Begin VB.TextBox Txt 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
End
Attribute VB_Name = "Uc836"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetTextColor Lib "gdi32" (ByVal hdc As LongPtr) As Long

Private Const GWL_STYLE As Long = -16
Private Const WS_BORDER As LongPtr = &H800000

Private m_Id As Long
Private m_Log As Long

Public Property Let MyId(ByVal v As Long)
    m_Id = v
End Property

Public Property Let MyFore(ByVal v As Long)
    UserControl.ForeColor = v
End Property

Public Function BorderState() As String
    Dim st As LongPtr
    st = GetWindowLongPtrW(UserControl.hWnd, GWL_STYLE)
    BorderState = CStr((st And WS_BORDER) <> 0)
End Function

Public Function TxtVisible() As Long
    TxtVisible = IsWindowVisible(Txt.hwnd)
End Function

Public Sub Report()
    m_Log = 1
    UserControl.Refresh
End Sub

Private Sub UserControl_Paint()
    If m_Log Then Debug.Print "B836-FC=" & CStr(m_Id) & ":" & CStr(GetTextColor(UserControl.hDC))
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    UserControl.BackColor = PropBag.ReadProperty("BackColor", &HFFFFFF)
    Txt.BackColor = PropBag.ReadProperty("TxtBack", &HFFFFFF)
    Txt.ForeColor = PropBag.ReadProperty("TxtFore", &H0)
    UserControl.BorderStyle = PropBag.ReadProperty("BorderStyle", 1)
    Txt.Text = PropBag.ReadProperty("Value", "seed")
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "BorderStyle", UserControl.BorderStyle, 1
End Sub

Public Function TxtState() As String
    TxtState = CStr(Txt.BackColor) & ":" & CStr(Txt.ForeColor) & ":" & Txt.Text
End Function