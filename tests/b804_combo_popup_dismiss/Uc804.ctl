VERSION 5.00
Begin VB.UserControl Uc804 
   ClientHeight    =   900
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
   Begin VB.ListBox lst804 
      Height          =   600
      Left            =   0
      TabIndex        =   0
      Top             =   240
      Visible         =   0   'False
      Width           =   2400
   End
End
Attribute VB_Name = "Uc804"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Blade 389 (b804): VB.ComboBox dropdown mirror must DISMISS.
' User report on the CheckBoxCombo demo: after the mirror pops, clicking anywhere else
' leaves it on screen; minimizing the app leaves it floating on the desktop too.
' Old (388) shape: the only hide hook was WM_KILLFOCUS on the mirror, and that never
' arrives -- SetFocus(mirror) fails (WS_CHILD of the desktop) and the real capture owner
' is the native ComboLBox. So: ComboLBox subclass (click outside / capture loss) + top-level
' form subclass (WM_ACTIVATE / WM_ACTIVATEAPP / WM_SIZE minimized) + CB_SHOWDROPDOWN(FALSE)
' so the combo's own "dropped" state is reset (one click reopens instead of two).
'
' This fixture drives the three channels deterministically (no real mouse needed):
'   1) CB_SHOWDROPDOWN(TRUE)              -> mirror visible
'   2) WM_CAPTURECHANGED on the ComboLBox -> hidden      (user clicked another window)
'   3) one CB_SHOWDROPDOWN(TRUE)          -> visible     (state was reset, not stuck)
'   4) WM_ACTIVATE(WA_INACTIVE) on form   -> hidden      (user clicked elsewhere)
'   5) one CB_SHOWDROPDOWN(TRUE)          -> visible
'   6) WM_SIZE(SIZE_MINIMIZED) on form    -> hidden      (user minimized the app)
'   7) one CB_SHOWDROPDOWN(TRUE)          -> visible

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Private Declare Function GetDesktopWindow Lib "user32" () As Long

Private Const CB_SHOWDROPDOWN As Long = &H14F
Private Const WM_CAPTURECHANGED As Long = &H215

Dim WithEvents cmb804 As ComboBox

Private Sub UserControl_Initialize()
    Dim i As Long
    Set cmb804 = UserControl.Controls.Add("VB.ComboBox", "cmb804")
    For i = 1 To 4
        lst804.AddItem "Item" & CStr(i)
    Next i
End Sub

' The mirror is the sibling ListBox after the RTL reparents it under its own popup host
' (cut 390 added that host window so owner-draw items can be painted).
Private Function MirrorHwnd804() As Long
    Dim hHost As Long
    hHost = FindWindowEx(GetDesktopWindow(), 0, "VB6_ComboPopup390", vbNullString)
    If hHost = 0 Then Exit Function
    MirrorHwnd804 = FindWindowEx(hHost, 0, "ListBox", vbNullString)
End Function

Public Sub Open804()
    SendMessage cmb804.hWnd, CB_SHOWDROPDOWN, 1, 0
    DoEvents
End Sub

Public Function MirrorVisible804() As Long
    MirrorVisible804 = IsWindowVisible(MirrorHwnd804())
End Function

' Capture owner of a dropped combo is the native ComboLBox (a desktop child, hidden by
' the mirror code). Losing capture = the user clicked another window / another app.
Public Sub CapChange804()
    Dim h As Long
    h = FindWindowEx(GetDesktopWindow(), 0, "ComboLBox", vbNullString)
    SendMessage h, WM_CAPTURECHANGED, 0, 0
    DoEvents
End Sub
