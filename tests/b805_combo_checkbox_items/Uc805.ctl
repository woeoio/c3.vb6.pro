VERSION 5.00
Begin VB.UserControl Uc805 
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
   Begin VB.ListBox lst805 
      Height          =   600
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   240
      Visible         =   0   'False
      Width           =   2400
   End
End
Attribute VB_Name = "Uc805"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 390 (b805): the dropdown mirror must show CHECKBOX items and let the user tick them.
' VB6 reference (Desktop\curl\CBC.exe): every row has a checkbox, clicking a row toggles it and
' the list stays open; the checked state is the ListBox's per-item selection, which the UC reads
' back as `lstListCheckBox.Selected(i)`.
'
' Shape under test:
'   - cut 390 creates a Style=1 (Checkbox) design ListBox with LBS_MULTIPLESEL (per-item
'     selection = the tick state) and, because the .ctl keeps it hidden, LBS_OWNERDRAWFIXED
'     + LBS_HASSTRINGS so the popup host can paint "checkbox + text";
'   - the mirror is reparented under our own popup host ("VB6_ComboPopup390"), which is what
'     receives WM_DRAWITEM (forwarded from the UC host, see vb6_UC_ComboPopupOwnerDraw390);
'   - clicking a row = LB multi-select toggle, so `Selected(i)` flips and the list stays open.

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Private Declare Function GetDesktopWindow Lib "user32" () As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long

Private Const CB_SHOWDROPDOWN As Long = &H14F
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const GWL_STYLE As Long = -16
Private Const LBS_OWNERDRAWFIXED As Long = &H10

Dim WithEvents cmb805 As ComboBox

Private Sub UserControl_Initialize()
    Dim i As Long
    Set cmb805 = UserControl.Controls.Add("VB.ComboBox", "cmb805")
    For i = 1 To 4
        lst805.AddItem "Row" & CStr(i)
    Next i
End Sub

' mirror = the popup host's ListBox child (cut 390 reparents it there)
Private Function MirrorHwnd805() As Long
    Dim hHost As Long
    hHost = FindWindowEx(GetDesktopWindow(), 0, "VB6_ComboPopup390", vbNullString)
    If hHost = 0 Then Exit Function
    MirrorHwnd805 = FindWindowEx(hHost, 0, "ListBox", vbNullString)
End Function

Public Sub Open805()
    SendMessage cmb805.hWnd, CB_SHOWDROPDOWN, 1, 0
    DoEvents
End Sub

Public Function MirrorVisible805() As Long
    MirrorVisible805 = IsWindowVisible(MirrorHwnd805())
End Function

' Is the mirror really an owner-draw list box (that is what makes the host paint checkboxes)?
Public Function OwnerDraw805() As Long
    Dim st As Long
    st = GetWindowLong(MirrorHwnd805(), GWL_STYLE)
    If (st And LBS_OWNERDRAWFIXED) <> 0 Then OwnerDraw805 = 1
End Function

' Click row `i` (0-based) inside the mirror, the same WM_LBUTTONDOWN the ComboLBox relay sends.
Public Sub ClickRow805(ByVal i As Long)
    Dim h As Long
    h = MirrorHwnd805()
    If h = 0 Then Exit Sub
    SendMessage h, WM_LBUTTONDOWN, 0, (16 * i + 8) * 65536 + 30
    SendMessage h, WM_LBUTTONUP, 0, (16 * i + 8) * 65536 + 30
    DoEvents
End Sub

Public Function Selected805(ByVal i As Long) As Long
    If lst805.Selected(i) Then Selected805 = 1
End Function
