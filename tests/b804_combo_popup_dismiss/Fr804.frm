VERSION 5.00
Begin VB.Form Fr804 
   Caption         =   "B804"
   ClientHeight    =   2400
   ClientWidth     =   3600
   Begin Uc804.Uc804 Uc8041 
      Height          =   900
      Left            =   240
      Top             =   240
      Width           =   2400
      _Version        =   393216
      _ExtentX        =   4233
      _ExtentY        =   1588
      _StockProps     =   79
   End
End
Attribute VB_Name = "Fr804"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Blade 389 (b804) driver: every channel that must dismiss the combo dropdown mirror.
' Needles are emitted as one line of key=value tokens so run_tests.ps1 can pin each half.

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Const WM_ACTIVATE As Long = &H6
Private Const WM_SIZE As Long = &H5
Private Const WA_INACTIVE As Long = 0
Private Const SIZE_MINIMIZED As Long = 1

Private Sub Form_Load()
    Dim r As String
    ' 1) open -> visible
    Uc8041.Open804
    r = "B804-OPEN=" & CStr(Uc8041.MirrorVisible804())
    ' 2) capture lost (clicked another window) -> hidden
    Uc8041.CapChange804
    r = r & " B804-CAP=" & CStr(Uc8041.MirrorVisible804())
    ' 3) one reopen call must work (combo state was reset) -> visible
    Uc8041.Open804
    r = r & " B804-REOPEN1=" & CStr(Uc8041.MirrorVisible804())
    ' 4) form deactivated (clicked elsewhere in/out of the app) -> hidden
    SendMessage Me.hWnd, WM_ACTIVATE, WA_INACTIVE, 0
    r = r & " B804-ACT=" & CStr(Uc8041.MirrorVisible804())
    ' 5) reopen again
    Uc8041.Open804
    r = r & " B804-REOPEN2=" & CStr(Uc8041.MirrorVisible804())
    ' 6) form minimized -> hidden
    SendMessage Me.hWnd, WM_SIZE, SIZE_MINIMIZED, 0
    r = r & " B804-MIN=" & CStr(Uc8041.MirrorVisible804())
    ' 7) reopen again
    Uc8041.Open804
    r = r & " B804-REOPEN3=" & CStr(Uc8041.MirrorVisible804())
    r = r & " B804-DONE"
    Debug.Print r
    Unload Me
End Sub
