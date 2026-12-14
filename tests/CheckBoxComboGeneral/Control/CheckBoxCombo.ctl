VERSION 5.00
Begin VB.UserControl CheckBoxCombo 
   ClientHeight    =   2610
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4170
   ClipControls    =   0   'False
   ControlContainer=   -1  'True
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   14.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LockControls    =   -1  'True
   ScaleHeight     =   2610
   ScaleWidth      =   4170
   ToolboxBitmap   =   "CheckBoxCombo.ctx":0000
   Begin VB.ListBox lstListCheckBox 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   60
      ItemData        =   "CheckBoxCombo.ctx":0312
      Left            =   0
      List            =   "CheckBoxCombo.ctx":0314
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   -200
      Visible         =   0   'False
      Width           =   135
   End
End
Attribute VB_Name = "CheckBoxCombo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'========================================================
'=                  CheckBoxCombo 1.4.1                 =
'=         (Multi-select ComboBox User Control)         =
'--------------------------------------------------------
'=  Developer: P. G. B. Prasanna (a Software developer  =
'=  from Sri Lanka)                                     =
'=  E-mail: pgbsoft@gmail.com                           =
'--------------------------------------------------------
'=  License Agreement:                                  =
'=  ------------------                                  =
'=  LICENSING                                           =
'=  ~~~~~~~~~                                           =
'=  Free for any commercial and non-commercial use with =
'=  the copyright information and author credits.       =
'=                                                      =
'=  DISCLAIMER OF USE                                   =
'=  ~~~~~~~~~~~~~~~~~                                   =
'=  The user must assume the entire risk of use.        =
'=  No support guaranteed.                              =
'--------------------------------------------------------
'=               Copyright ฉ 2018 PGBSoft               =
'=                 All rights reserved                  =
'========================================================

Option Explicit

'User Control specific declarations---------------------------------------------------------------------------

Private Declare Sub Sleep Lib "kernel32" _
    (ByVal dwMilliseconds As Long)
    
Private Declare Function KillTimer Lib "user32.dll" _
    (ByVal hWnd As Long, _
    ByVal nIDEvent As Long) As Long
    
Private Declare Function SetTimer Lib "user32.dll" _
    (ByVal hWnd As Long, _
    ByVal nIDEvent As Long, _
    ByVal uElapse As Long, _
    ByVal lpTimerFunc As Long) As Long
    
Private Declare Function GetWindowTheme Lib "UxTheme.dll" _
    (ByVal hWnd As Long) As Long
    
Private Declare Function SetParent Lib "user32" _
    (ByVal hWndChild As Long, _
    ByVal hWndNewParent As Long) As Long
    
Private Declare Function GetWindowRect Lib "user32" _
    (ByVal hWnd As Long, _
    lpRect As RECT) As Long

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
    
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" _
    (ByVal hWnd As Long, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As Long) As Long

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" _
    (ByVal hWnd As Long, _
    ByVal nIndex As Long) As Long
    
Private Const GWL_EXSTYLE = (-20)
Private Const SWP_SHOWWINDOW = &H40
'Private Const WS_EX_PALETTEWINDOW = &H188
Private Const WS_EX_APPWINDOW = &H40000
Private Const WS_VSCROLL = &H200000
Private Const WS_HSCROLL = &H100000
Private Const GWL_STYLE = (-16)
Private Const WS_EX_TOPMOST = &H8&
Private Const WS_EX_TOOLWINDOW = &H80&
Private Const WS_EX_WINDOWEDGE = &H100
Private Const WS_EX_PALETTEWINDOW = (WS_EX_WINDOWEDGE Or WS_EX_TOOLWINDOW Or WS_EX_TOPMOST)
Private Const WS_EX_STATICEDGE = &H20000
Private Const WS_EX_DLGMODALFRAME = &H1&
Private Const WS_EX_CLIENTEDGE = &H200

Private Declare Function SetWindowPos Lib "user32" _
    (ByVal hWnd As Long, _
    ByVal hWndInsertAfter As WndInsertAfterEnum, _
    ByVal x As Long, _
    ByVal y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal wFlags As SetWindowPosFlagsEnum) As Long

Private Enum SetWindowPosFlagsEnum
    SWP_FRAMECHANGED = &H20
    SWP_DRAWFRAME = SWP_FRAMECHANGED
    SWP_HIDEWINDOW = &H80
    SWP_NOACTIVATE = &H10
    SWP_NOCOPYBITS = &H100
    SWP_NOMOVE = &H2
    SWP_NOOWNERZORDER = &H200
    SWP_NOREDRAW = &H8
    SWP_NOREPOSITION = SWP_NOOWNERZORDER
    SWP_NOSIZE = &H1
    SWP_NOZORDER = &H4
    'SWP_SHOWWINDOW = &H40
End Enum

Private Enum WndInsertAfterEnum
    HWND_BOTTOM = 1
    HWND_BROADCAST = &HFFFF&
    HWND_DESKTOP = 0
    HWND_NOTOPMOST = -2
    HWND_TOP = 0
    HWND_TOPMOST = -1
End Enum

'Windows messages for subclassing/hooking
Private Const WM_CTLCOLORLISTBOX As Long = &H134
Private Const WM_ACTIVATEAPP As Long = &H1C
Private Const WM_NCLBUTTONDOWN As Long = &HA1
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_CUT As Long = &H300
'Private Const WM_COPY As Long = &H301
Private Const WM_PASTE As Long = &H302
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_ACTIVATE As Long = &H6
Private Const WM_MOVING As Long = &H216
Private Const WM_SIZING As Long = &H214
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_SYSCOMMAND As Long = &H112
Private Const WM_NCHITTEST As Long = &H84
Private Const WM_MOUSEWHEEL As Long = &H20A

Private Const WM_COMMAND   As Long = &H111

Private Const SC_MAXIMIZE = &HF030
Private Const SC_MINIMIZE = &HF020
Private Const SC_CLOSE = &HF060
Private Const SC_RESTORE = &HF120

Private Const HTHSCROLL = 6
Private Const HTVSCROLL = 7

Private Declare Function TrackMouseEvent Lib "user32" _
    (ByRef lpEventTrack As tagTRACKMOUSEEVENT) As Long
    
Private Const TME_LEAVE = &H2&

Private Type tagTRACKMOUSEEVENT
    cbSize As Long
    dwFlags As Long
    hwndTrack As Long
    dwHoverTime As Long
End Type

Private Declare Function GetSystemMetrics Lib "user32" _
    (ByVal nIndex As Long) As Long
    
Private Const SM_CXHTHUMB = 10

Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" _
  (ByVal hWnd1 As Long, _
   ByVal hWnd2 As Long, _
   ByVal lpsz1 As String, _
   ByVal lpsz2 As String) As Long
   
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" _
   (ByVal hWnd As Long, _
   ByVal wMsg As Long, _
   ByVal wParam As Long, _
   ByVal lParam As Long) As Long
   
'Private Declare Function SendMessageByAny Lib "user32" Alias "SendMessageW" _
'    (ByVal hwnd As Long, _
'    ByVal Msg As Long, _
'    wParam As Long, _
'    lParam As Any) As Long
    
Private Declare Function SendMessageByAny Lib "user32" Alias "SendMessageW" _
    (ByVal hWnd As Long, _
    ByVal wMsg As Long, _
    ByVal wParam As Long, _
    lParam As Any) As Long
    
'Private Const CB_SHOWDROPDOWN = &H14F

'Private Const CBN_CLOSEUP As Long = 8
'Private Const CBN_DROPDOWN As Long = 7

Private Const LB_SETHORIZONTALEXTENT = &H194
Private Const LB_GETITEMHEIGHT = &H1A1&
Private Const LB_FINDSTRINGEXACT = &H1A2&
Private Const LB_FINDSTRING = &H18F&
Private Const LB_GETSELCOUNT = &H190
Private Const LB_GETSELITEMS = &H191
Private Const LB_GETITEMDATA = &H199&
Private Const LB_SETITEMDATA = &H19A&
'Private Const LB_SELITEMRANGE = &H19B
'Private Const LB_GETCARETINDEX = &H19F

'Private Declare Function AnimateWindow Lib "user32" _
'    (ByVal Hwnd As Long, _
'    ByVal dwTime As Long, _
'    ByVal dwFlags As Long) As Boolean

'Private Const AW_HOR_POSITIVE = &H1
'Private Const AW_HOR_NEGATIVE = &H2
'Private Const AW_VER_POSITIVE = &H4
'Private Const AW_VER_NEGATIVE = &H8
'Private Const AW_CENTER = &H10
'Private Const AW_HIDE = &H10000
'Private Const AW_ACTIVATE = &H20000
'Private Const AW_SLIDE = &H40000
'Private Const AW_BLEND = &H80000

'Private Declare Sub GetMem2 Lib "msvbvm60.dll" _
'    (ByVal Ptr As Long, _
'    ByRef RetVal As Integer)
    
Private Declare Function GetCursorPos Lib "user32" _
    (lpPoint As POINTAPI) As Long

Private Declare Function LBItemFromPt Lib "comctl32" _
    (ByVal hLB As Long, _
    ByVal x As Long, _
    ByVal y As Long, _
    ByVal bAutoScroll As Boolean) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
    (lpDst As Any, _
    lpSrc As Any, _
    ByVal Length As Long)

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Type MSLLHOOKSTRUCT
    pt As POINTAPI
    MouseData As Long
    flags As Long
    time As Long
    dwExtraInfo As Long
End Type

'Private Type MOUSEHOOKSTRUCT
'    pt As POINTAPI
'    hwnd As Long
'    wHitTestCode As Long
'    dwExtraInfo As Long
'End Type

Private Declare Function WindowFromPoint Lib "user32" _
    (ByVal xPoint As Long, _
    ByVal yPoint As Long) As Long
    
Private Declare Function ShowWindow Lib "user32" _
    (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long

Private Const SW_HIDE = 0
Private Const SW_SHOWNORMAL = 1
Private Const SW_SHOW  As Long = 5

Private Declare Function InitCommonControlsEx Lib "comctl32" _
    (pInitCtrls As tInitCommonControlsEx) As Long
    
Private Type tInitCommonControlsEx
   dwSize As Long: dwICC As Long
End Type

Private Const ICC_USEREX_CLASSES = &H200&

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" _
    (ByVal lpLibFileName As Long) As Long
    
Private Declare Function FreeLibrary Lib "kernel32" _
    (ByVal hLibModule As Long) As Long
    
Private hShell32 As Long

Private Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExW" _
    (pVerInfo As OSVERSIONINFO) As Long

Private Type OSVERSIONINFO
    dwOSVersionInfoSize As Long
    dwMajorVersion As Long
    dwMinorVersion As Long
    dwBuildNumberLo As Integer
    dwBuildNumberHi As Integer
    dwPlatformId As Long
    szCSDVersion(1 To 128&) As Integer
End Type

Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoW" ( _
    ByVal hMonitor As Long, _
    ByRef MONITORINFO As MONITORINFO) As Long
    
Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As MONITORINFO_FLAGS
End Type

Private Enum MONITORINFO_FLAGS
    MONITORINFOF_PRIMARY = &H1&
End Enum

Private Declare Function MonitorFromWindow Lib "user32" ( _
    ByVal hWnd As Long, _
    Optional ByVal dwFlags As MONITORFROMWINDOW_FLAGS = &H1&) As Long
    
Private Enum MONITORFROMWINDOW_FLAGS
    MONITOR_DEFAULTTONULL = &H0&
    MONITOR_DEFAULTTOPRIMARY = &H1&
    MONITOR_DEFAULTTONEAREST = &H2&
End Enum

Private Declare Function GetDC Lib "user32" _
    (ByVal hWnd As Long) As Long
    
Private Declare Function ReleaseDC Lib "user32" _
    (ByVal hWnd As Long, _
    ByVal hDC As Long) As Long

Private Const WM_GETFONT = &H31&

Private Declare Function GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32W" _
    (ByVal hDC As Long, _
    ByVal lpStr As Long, _
    ByVal cchStr As Long, _
    lpSize As SIZE32) As Long

Private Type SIZE32
   cx As Long
   cy As Long
End Type

Private Declare Function SelectObject Lib "gdi32" _
    (ByVal hDC As Long, _
    ByVal hObject As Long) As Long

Private Declare Function DeleteObject Lib "gdi32" _
    (ByVal hObject As Long) As Long

Private Declare Function ShowScrollBar Lib "user32" _
    (ByVal hWnd As Long, _
    ByVal wBar As Long, _
    ByVal bShow As Long) As Long

Private Const SBS_HORZ = 0
Private Const SBS_VERT = 1

'Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" _
'    (ByVal uAction As Long, _
'    ByVal uParam As Long, _
'    ByRef lpvParam As Any, _
'    ByVal fuWinIni As Long) As Long

'Private Const SPI_GETCOMBOBOXANIMATION = &H1004

Private Declare Function MoveWindow Lib "user32" _
    (ByVal hWnd As Long, _
    ByVal x As Long, _
    ByVal y As Long, _
    ByVal nWidth As Long, _
    ByVal nHeight As Long, _
    ByVal bRepaint As Long) As Long

Private Enum eEfectStatus
    sON = 1
    sOFF = 2
End Enum

Private Enum eRectBoundary
    Bottom = 1
    Right = 2
End Enum

Public Enum SelectionType
    Index = 1
    Item = 2
End Enum

Public Enum eLTDisplayMode
    [None]
    [Scrolled]
    [Autosized]
End Enum

Public Enum eSortOrder
    [None]
    [Alphabetical]
    [InverseAlphabetical]
End Enum

Public Enum eDelimiterConcatChar
    [Chr(28) - File separator]
    [Chr(29) - Group separator]
    [Chr(30) - Record separator]
    [Chr(31) - Unit separator]
    [None]
End Enum

'Type for the list item
Private Type listData
    Item As String
    ItemData As Long
    'Reference As Long
End Type

Private Type ListItem
    Item As String
    ItemData As Long
    Selecte As Boolean
End Type

Private listDataArray() As listData
Private lListCount As Long

Private bEditBoxFocus As Boolean
Private bTrap As Boolean
Private bTemp As Boolean

Private bHookActivated As Boolean
Private bHookTmrActivated  As Boolean

Private bVisibility As Boolean
Private bHooked As Boolean
Private bSubclassed As Boolean
Private bAllItemSelected As Boolean
Private ePreviouSortOrder As eSortOrder
Private lPreviousListCount As Long
Private lLongestTextWidth As Long

Private sSelText As String
Private sSelItemData As String
Private sSelIndex As String
Private lSelCount As Long

Private lhWnd As Long
Private lhWndCombo As Long
Private lhWndListBox As Long
Private lhWndEditBox As Long
Private lhWndParent As Long

Private m_ItemsToDisplay As Long
Private m_PromptText As String
Private m_Delimiter As String
Private m_SelectAllonRC As Boolean
Private m_OnListSearch As Boolean
Private m_CBCUpdate As Boolean

'Private m_List As Collection
'Private m_Enabled As Boolean
Private m_LtdisplayMode As eLTDisplayMode
Private m_SortOrder As eSortOrder
Private m_DelimiterConcatChar As eDelimiterConcatChar

Dim WithEvents cmbComboCheckBox As ComboBox
Attribute cmbComboCheckBox.VB_VarHelpID = -1
'Dim WithEvents lstListCheckBox As ListBox

'Default values
Private Const m_PromptText_Default As String = "---Select item(s)---"
Private Const m_ItemsToDisplay_Default As Long = 25
Private Const m_Delimiter_Default As String = "," 'ฆ~ปฏ"
Private Const m_SelectAllonRC_Default As Boolean = False
Private Const m_OnListSearch_Default As Boolean = False
Private Const UC_WIDTH_DEFAULT As Integer = 1560 '1215

'Default string compare method
Private Const STR_COMPARE_METHOD = vbBinaryCompare

'Public events available for the UserControl
Public Event CBCUpdateCompleted()
Public Event Click()
Public Event DblClick()
Public Event DropDown()
Public Event CloseUp()
Public Event ItemCheck(Item As Integer)
Public Event KeyDown(KeyCode As Integer, Shift As Integer)
Public Event KeyUp(KeyCode As Integer, Shift As Integer)
Public Event KeyPress(KeyAscii As Integer)
Public Event OLECompleteDrag(Effect As Long)
Public Event OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
Public Event OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
Public Event OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
Public Event OLESetData(Data As DataObject, DataFormat As Integer)
Public Event OLEStartDrag(Data As DataObject, AllowedEffects As Long)
Public Event Scroll()

'*****************************************************************************************************
'* Speciall credits go to Paul Caton, a VB and programming genius, for his great, safe and compact   *
'* approach on self-subclassing and hooking.                                                         *
'* And LaVolpe, another genius, for the more robust version on Paul's approach, used in this module. *
'*****************************************************************************************************

' Subclasser declarations
'========================================================================================

Private z_IDEflag           As Long         'Flag indicating we are in IDE
Private z_ScMem             As Long         'Thunk base address
Private z_scFunk            As Collection   'hWnd/thunk-address collection
Private z_hkFunk            As Collection   'hook/thunk-address collection
Private z_cbFunk            As Collection   'callback/thunk-address collection
Private Const IDX_INDEX     As Long = 2     'index of the subclassed hWnd OR hook type
Private Const IDX_CALLBACKORDINAL As Long = 22 ' Ubound(callback thunkdata)+1, index of the callback

' Declarations:
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
Private Declare Function IsBadCodePtr Lib "kernel32" (ByVal lpfn As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal dwFreeType As Long) As Long
Private Declare Function GetModuleHandleA Lib "kernel32" (ByVal lpModuleName As String) As Long
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As Long) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Enum eThunkType
    SubclassThunk = 0
    HookThunk = 1
    CallbackThunk = 2
End Enum

'-Selfsub specific declarations----------------------------------------------------------------------------
Private Enum eMsgWhen                                                   'When to callback
    MSG_BEFORE = 1                                                        'Callback before the original WndProc
    MSG_AFTER = 2                                                         'Callback after the original WndProc
    MSG_BEFORE_AFTER = MSG_BEFORE Or MSG_AFTER                            'Callback before and after the original WndProc
End Enum

'Private Const IDX_SHUTDOWN  As Long = 1     'Thunk data index of the termination flag
'Private Const IDX_INDEX     As Long = 2     'Thunk data index of the subclassed hWnd
'Private Const IDX_EBMODE    As Long = 3     'Thunk data index of the EbMode function address
'Private Const IDX_CWP       As Long = 4     'Thunk data index of the CallWindowProc function address
'Private Const IDX_SWL       As Long = 5     'Thunk data index of the SetWindowsLong function address
'Private Const IDX_FREE      As Long = 6     'Thunk data index of the VirtualFree function address
'Private Const IDX_BADPTR    As Long = 7     'Thunk data index of the IsBadCodePtr function address
'Private Const IDX_OWNER     As Long = 8     'Thunk data index of the Owner object's vTable address
Private Const IDX_WNDPROC   As Long = 9     'Thunk data index of the original WndProc
'Private Const IDX_CALLBACK  As Long = 10    'Thunk data index of the callback method address
Private Const IDX_BTABLE    As Long = 11    'Thunk data index of the Before table
Private Const IDX_ATABLE    As Long = 12    'Thunk data index of the After table
Private Const IDX_PARM_USER As Long = 13    'Thunk data index of the User-defined callback parameter data index
'Private Const IDX_EBX       As Long = 16    'Thunk code patch index of the thunk data
Private Const IDX_UNICODE   As Long = 75    'Must be Ubound(subclass thunkdata)+1; index for unicode support
Private Const ALL_MESSAGES  As Long = -1    'All messages callback
Private Const MSG_ENTRIES   As Long = 32    'Number of msg table entries. Set to 1 if using ALL_MESSAGES for all subclassed windows

' \\LaVolpe - Added non-ANSI version API calls
Private Declare Function CallWindowProcA Lib "user32" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function CallWindowProcW Lib "user32" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, lpdwProcessId As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsWindowUnicode Lib "user32.dll" (ByVal hWnd As Long) As Long
Private Declare Function SendMessageA Lib "user32.dll" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function SendMessageW Lib "user32.dll" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByRef lParam As Any) As Long
Private Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowLongW Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
'-------------------------------------------------------------------------------------------------

'-SelfHook specific declarations----------------------------------------------------------------------------
Private Declare Function SetWindowsHookExA Lib "user32" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function SetWindowsHookExW Lib "user32" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function GetDesktopWindow Lib "user32.dll" () As Long

Private Enum eHookType  ' http://msdn2.microsoft.com/en-us/library/ms644990.aspx
    WH_MSGFILTER = -1
    WH_JOURNALRECORD = 0
    WH_JOURNALPLAYBACK = 1
    WH_KEYBOARD = 2
    WH_GETMESSAGE = 3
    WH_CALLWNDPROC = 4
    WH_CBT = 5
    WH_SYSMSGFILTER = 6
    WH_MOUSE = 7
    WH_DEBUG = 9
    WH_SHELL = 10
    WH_FOREGROUNDIDLE = 11
    WH_CALLWNDPROCRET = 12
    WH_KEYBOARD_LL = 13       ' NT/2000/XP+ only, Global hook only
    WH_MOUSE_LL = 14          ' NT/2000/XP+ only, Global hook only
End Enum
'========================================================================================

'Load default values
Private Sub UserControl_InitProperties()
    
    On Error Resume Next
    
    m_PromptText = m_PromptText_Default
    m_ItemsToDisplay = m_ItemsToDisplay_Default
    'm_Delimiter = m_Delimiter_Default & Chr(30)
    m_SelectAllonRC = m_SelectAllonRC_Default
    m_OnListSearch = m_OnListSearch_Default
    m_CBCUpdate = True
    
    m_LtdisplayMode = eLTDisplayMode.None
    m_SortOrder = eSortOrder.None
    m_DelimiterConcatChar = [Chr(28) - File separator]
    m_Delimiter = m_Delimiter_Default & GetDelimConcatChar()
    
    cmbComboCheckBox.Text = m_PromptText
    cmbComboCheckBox.ForeColor = vbWindowText
    lstListCheckBox.ForeColor = vbWindowText
    cmbComboCheckBox.BackColor = vbWindowBackground
    lstListCheckBox.BackColor = vbWindowBackground
    Set cmbComboCheckBox.Font = Ambient.Font
    Set lstListCheckBox.Font = Ambient.Font
    
    UserControl.Width = UC_WIDTH_DEFAULT
    
    On Error GoTo 0
     
End Sub

'Read Properties
Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    
    With PropBag
        'cmbComboCheckBox.Text = .ReadProperty("Text", m_PromptText_Default)
        'm_PromptText = cmbComboCheckBox.Text
        
        cmbComboCheckBox.Text = .ReadProperty("DefaultText", m_PromptText_Default)
        m_PromptText = cmbComboCheckBox.Text
        m_ItemsToDisplay = .ReadProperty("ItemsToDisplay", m_ItemsToDisplay_Default)
        m_DelimiterConcatChar = .ReadProperty("DelimiterConcat", eDelimiterConcatChar.[Chr(28) - File separator])
        m_Delimiter = .ReadProperty("Delimiter", m_Delimiter_Default & GetDelimConcatChar)
        m_SelectAllonRC = .ReadProperty("SelectAllOnRightClick", m_SelectAllonRC_Default)
        m_OnListSearch = .ReadProperty("OnListSearch", m_OnListSearch_Default)
        m_CBCUpdate = .ReadProperty("CBCUpdate", True)
        m_LtdisplayMode = .ReadProperty("LongestTextDisplayMode", eLTDisplayMode.None)
        m_SortOrder = .ReadProperty("Sorted", eSortOrder.None)
               
        cmbComboCheckBox.ForeColor = .ReadProperty("ForeColor", vbWindowText)
        lstListCheckBox.ForeColor = .ReadProperty("ForeColor", vbWindowText)
        cmbComboCheckBox.BackColor = .ReadProperty("BackColor", vbWindowBackground)
        lstListCheckBox.BackColor = .ReadProperty("BackColor", vbWindowBackground)
        cmbComboCheckBox.Enabled = .ReadProperty("Enabled", True)
        lstListCheckBox.Enabled = .ReadProperty("Enabled", True)
        Set Font = .ReadProperty("Font", Ambient.Font)
        cmbComboCheckBox.MousePointer = PropBag.ReadProperty("MousePointer", 0)
        lstListCheckBox.MousePointer = PropBag.ReadProperty("MousePointer", 0)
        Set cmbComboCheckBox.MouseIcon = PropBag.ReadProperty("MouseIcon", Nothing)
        Set lstListCheckBox.MouseIcon = PropBag.ReadProperty("MouseIcon", Nothing)
        cmbComboCheckBox.OLEDragMode = PropBag.ReadProperty("OLEDragMode", 0)
        cmbComboCheckBox.OLEDropMode = PropBag.ReadProperty("OLEDropMode", 0)
    End With
    
    If IsUserMode Then
        SethWnd
        'Apply primary subclassing
        DoSubclass
    End If
    
End Sub

'Write Properties
Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    
    With PropBag
        '.WriteProperty "Text", cmbComboCheckBox.Text , m_PromptText_Default
        .WriteProperty "DefaultText", m_PromptText, m_PromptText_Default
        .WriteProperty "ItemsToDisplay", m_ItemsToDisplay, m_ItemsToDisplay_Default
        .WriteProperty "DelimiterConcat", m_DelimiterConcatChar, eDelimiterConcatChar.[Chr(28) - File separator]
        .WriteProperty "Delimiter", m_Delimiter, m_Delimiter_Default & GetDelimConcatChar
        .WriteProperty "SelectAllOnRightClick", m_SelectAllonRC, m_SelectAllonRC_Default
        .WriteProperty "OnListSearch", m_OnListSearch, m_OnListSearch_Default
        .WriteProperty "CBCUpdate", m_CBCUpdate, True
        .WriteProperty "LongestTextDisplayMode", m_LtdisplayMode, eLTDisplayMode.None
        .WriteProperty "Sorted", m_SortOrder, eSortOrder.None
        
        .WriteProperty "ForeColor", cmbComboCheckBox.ForeColor, vbWindowText
        .WriteProperty "ForeColor", lstListCheckBox.ForeColor, vbWindowText
        .WriteProperty "BackColor", cmbComboCheckBox.BackColor, vbWindowBackground
        .WriteProperty "BackColor", lstListCheckBox.BackColor, vbWindowBackground
        .WriteProperty "Enabled", cmbComboCheckBox.Enabled, True
        .WriteProperty "Font", Font, Ambient.Font
        .WriteProperty "MousePointer", cmbComboCheckBox.MousePointer, 0
        .WriteProperty "MousePointer", lstListCheckBox.MousePointer, 0
        .WriteProperty "MouseIcon", cmbComboCheckBox.MouseIcon, Nothing
        .WriteProperty "MouseIcon", lstListCheckBox.MouseIcon, Nothing
        .WriteProperty "OLEDragMode", cmbComboCheckBox.OLEDragMode, 0
        .WriteProperty "OLEDropMode", cmbComboCheckBox.OLEDropMode, 0
    End With
    
End Sub

Private Sub UserControl_Resize()

    PlaceCtrls
    
    If Not IsUserMode Then 'In design-mode?
        UserControl.Height = cmbComboCheckBox.Height
        cmbComboCheckBox.Width = UserControl.Width
    Else
        cmbComboCheckBox.Width = UserControl.Width
        'UserControl.Width = lstListCheckBox.Width
    End If
    
End Sub

Private Sub UserControl_Initialize()
    
    InitStyles 'Initialize visual styles
    AddCtrls 'Adding controls
    
End Sub

Private Sub UserControl_Terminate()
   
    On Error GoTo CatchEnd
    
    If bSubclassed Then 'Remove subclassing
        Call ssc_UnSubclass(lhWndCombo)
        Call ssc_UnSubclass(lhWndEditBox)
        'Call ssc_UnSubclass(lhWndListBox)
    End If
     
    If bHooked Then 'Remove hooking & subclassing if available
        Call shk_UnHook(WH_MOUSE_LL)
        Call ssc_UnSubclass(lhWndParent)
        Call ssc_UnSubclass(lhWndListBox)
    End If
    
    'Stop all subclassing & hooking if exist
    Call ssc_Terminate
    Call shk_TerminateHooks
    
    'Set cmbComboCheckBox = Nothing
    
    TermStyles 'Release shell32 handle
    
    Exit Sub
    
CatchEnd:

End Sub

'Public properties exposed to the user
Public Property Get hWnd() As Long: hWnd = lhWnd: End Property
Public Property Get hWndcmb() As Long: hWndcmb = lhWndCombo: End Property
Public Property Get hWndlst() As Long: hWndlst = lhWndListBox: End Property
Public Property Get NewIndex() As String: NewIndex = lstListCheckBox.NewIndex: End Property
'Public Property Let Text(ByVal vNewValue As String): m_PromptText = vNewValue: cmbComboCheckBox.Text = m_PromptText: End Property
'Public Property Get TagText() As String: TagText = cmbComboCheckBox.Tag: End Property
Public Property Get DefaultText() As String: DefaultText = m_PromptText: End Property
Public Property Let DefaultText(ByVal vNewValue As String): m_PromptText = vNewValue: cmbComboCheckBox.Text = m_PromptText: End Property
Public Property Get ListCount() As Long: ListCount = lstListCheckBox.ListCount: End Property
Public Property Get ListIndex() As Long: ListIndex = lstListCheckBox.ListIndex: End Property
Public Property Let ListIndex(ByVal Index As Long): lstListCheckBox.ListIndex = Index: End Property
Public Property Get Selected(ByVal Index As Long) As Boolean: Selected = lstListCheckBox.Selected(Index): End Property
Public Property Let Selected(ByVal Index As Long, ByVal vNewValue As Boolean): lstListCheckBox.Selected(Index) = vNewValue: End Property
Public Property Get ItemsToDisplay() As Long: ItemsToDisplay = m_ItemsToDisplay: End Property
Public Property Let ItemsToDisplay(ByVal vNewValue As Long): m_ItemsToDisplay = Abs(vNewValue): End Property
Public Property Get Delimiter() As String: Delimiter = m_Delimiter: End Property
Public Property Let Delimiter(ByVal vNewValue As String): m_Delimiter = Replace(vNewValue, GetDelimConcatChar, vbNullString) & GetDelimConcatChar: End Property
Public Property Get ForeColor() As OLE_COLOR: ForeColor = cmbComboCheckBox.ForeColor: End Property
Public Property Let ForeColor(ByVal vNewValue As OLE_COLOR): cmbComboCheckBox.ForeColor = vNewValue: lstListCheckBox.ForeColor = vNewValue: End Property
Public Property Get BackColor() As OLE_COLOR: BackColor = cmbComboCheckBox.BackColor: End Property
Public Property Let BackColor(ByVal vNewValue As OLE_COLOR): cmbComboCheckBox.BackColor = vNewValue: lstListCheckBox.BackColor = vNewValue: End Property
Public Property Get Font() As StdFont: Set Font = cmbComboCheckBox.Font: End Property 'Call SelectedIndexOperation(2):  End Property
Public Property Set Font(ByVal vNewValue As StdFont): Set cmbComboCheckBox.Font = vNewValue: Set lstListCheckBox.Font = vNewValue: PropertyChanged "Font": End Property
Public Property Get Enabled() As Boolean: Enabled = cmbComboCheckBox.Enabled: End Property
Public Property Let Enabled(ByVal New_Enabled As Boolean): UserControl.Enabled = New_Enabled: cmbComboCheckBox.Enabled = New_Enabled: lstListCheckBox.Enabled = New_Enabled: PropertyChanged "Enabled": End Property
Public Property Get SelectAllOnRightClick() As Boolean: SelectAllOnRightClick = m_SelectAllonRC: End Property
Public Property Let SelectAllOnRightClick(ByVal New_Status As Boolean): m_SelectAllonRC = New_Status: End Property
Public Property Get OnListSearch() As Boolean: OnListSearch = m_OnListSearch: End Property
Public Property Let OnListSearch(ByVal New_Status As Boolean): m_OnListSearch = New_Status: End Property
Public Property Get LongestTextDisplayMode() As eLTDisplayMode: LongestTextDisplayMode = m_LtdisplayMode: End Property
Public Property Let LongestTextDisplayMode(ByVal New_Style As eLTDisplayMode): m_LtdisplayMode = New_Style: End Property
Public Property Get DelimiterConcat() As eDelimiterConcatChar: DelimiterConcat = m_DelimiterConcatChar: End Property
Public Property Let DelimiterConcat(ByVal New_Char As eDelimiterConcatChar): m_Delimiter = Replace(m_Delimiter, GetDelimConcatChar, vbNullString): m_DelimiterConcatChar = New_Char: m_Delimiter = m_Delimiter & GetDelimConcatChar: End Property
Public Property Get ItemData(ByVal Index As Long) As Long: ItemData = SendMessage(lstListCheckBox.hWnd, LB_GETITEMDATA, Index, ByVal 0&): End Property
Public Property Let ItemData(ByVal Index As Long, ByVal vNewValue As Long): SendMessage lstListCheckBox.hWnd, LB_SETITEMDATA, Index, ByVal vNewValue: End Property
Public Property Get CBCUpdate() As Boolean: CBCUpdate = m_CBCUpdate: End Property

Public Property Let CBCUpdate(ByVal New_Status As Boolean)
    
    'Property setting not allowed in design-mode
    If IsUserMode = False Then _
    MsgBox "This property setting not supported in design-time.", _
    vbExclamation, UserControl.Name: Exit Property
    
    m_CBCUpdate = New_Status
    
    'When CBCUpdate is set to true, update the the selection state
    If m_CBCUpdate Then
    
        On Error Resume Next
        
        Call SelectedIndexOperation(1)
        
        If Len(sSelText) > 3000 Then '5928 Then
            cmbComboCheckBox.Text = Left(sSelText, 3000)
        Else
            cmbComboCheckBox.Text = _
            IIf(sSelText <> "", sSelText, m_PromptText)
        End If
            
        On Error GoTo 0
        
        If cmbComboCheckBox.Text <> m_PromptText Then _
        SelectOnFocus cmbComboCheckBox
        'ExecuteSelect_ASYNC
                
        RaiseEvent CBCUpdateCompleted
    End If
    
End Property
Public Property Get Sorted() As eSortOrder: Sorted = m_SortOrder: End Property

Public Property Let Sorted(ByVal New_Style As eSortOrder)
    
    m_SortOrder = New_Style
    
    If IsUserMode Then
    
        On Error Resume Next
        
        'If the user has selected any sorting at runtime, do it
        Select Case m_SortOrder
            Case Alphabetical: Call Sort(lstListCheckBox, Alphabetical) 'Sort ascending (Alphabetical)
            Case InverseAlphabetical: Call Sort(lstListCheckBox, InverseAlphabetical) 'Sort descending (Alphabetical)
            Case Else
                If (ePreviouSortOrder <> m_SortOrder) Then
                    If m_CBCUpdate Then
                        m_CBCUpdate = False
                        SelectedIndexOperation (2)
                        CBCUpdate = True
                    Else
                        SelectedIndexOperation (2)
                    End If
                    ePreviouSortOrder = 0
                End If
        End Select
        
        On Error GoTo 0
    End If
    
End Property

Public Property Get OLEDragMode() As OLEDragConstants: OLEDragMode = cmbComboCheckBox.OLEDropMode: End Property
Public Property Let OLEDragMode(ByVal New_OLEDragMode As OLEDragConstants): cmbComboCheckBox.OLEDragMode() = New_OLEDragMode: PropertyChanged "OLEDragMode": End Property
Public Property Get OLEDropMode() As OLEDropConstants: OLEDropMode = cmbComboCheckBox.OLEDropMode: End Property
Public Property Let OLEDropMode(ByVal New_OLEDropMode As OLEDropConstants): cmbComboCheckBox.OLEDropMode() = New_OLEDropMode: PropertyChanged "OLEDropMode": End Property
Public Property Get MousePointer() As MousePointerConstants: MousePointer = cmbComboCheckBox.MousePointer: End Property
Public Property Let MousePointer(ByVal New_MousePointer As MousePointerConstants): cmbComboCheckBox.MousePointer() = New_MousePointer: lstListCheckBox.MousePointer() = New_MousePointer: PropertyChanged "MousePointer": End Property
Public Property Get MouseIcon() As Picture: Set MouseIcon = cmbComboCheckBox.MouseIcon: End Property

Public Property Set MouseIcon(ByVal New_MouseIcon As Picture)

    On Error GoTo PicErr
    
    Set cmbComboCheckBox.MouseIcon = New_MouseIcon
    Set lstListCheckBox.MouseIcon = New_MouseIcon
    PropertyChanged "MouseIcon"
    
    Exit Property
    
PicErr:
    MsgBox "Selection not supported, Try another!", vbExclamation, UserControl.Name
     
 End Property

'Get the Text contained in the Control
Public Property Get Text _
(Optional DelimiterConcatIncluded As Boolean = True) As String

    Text = IIf(DelimiterConcatIncluded, _
    cmbComboCheckBox.Text, _
    Replace(cmbComboCheckBox.Text, _
    DelimiterConcat, _
    ""))
    
End Property

'Get the selected item(s)
Public Property Get SelItem _
(Optional DelimiterConcatIncluded As Boolean = True) As String

    SelItem = IIf(DelimiterConcatIncluded, _
    sSelText, _
    Replace(sSelText, _
    DelimiterConcat, _
    ""))
    
End Property

'Get the selected ItemData value(s)
Public Property Get SelItemData _
(Optional DelimiterConcatIncluded As Boolean = True) As String

    SelItemData = IIf(DelimiterConcatIncluded, _
    sSelItemData, _
    Replace(sSelItemData, _
    DelimiterConcat, _
    ""))
    
End Property

'Get the selected item index(es)
Public Property Get SelIndex _
(Optional DelimiterConcatIncluded As Boolean = True) As String

    SelIndex = IIf(DelimiterConcatIncluded, _
    sSelIndex, _
    Replace(sSelIndex, _
    DelimiterConcat, _
    ""))
    
End Property

'Get the number of selected items
Public Property Get SelCount() As Long
    SelCount = lSelCount 'SendMessage(lstListCheckBox.hWnd, LB_GETSELCOUNT, 0&, 0&)
End Property

'Adding item to the list in run-time
Public Function AddItem(ByVal Item As String, _
                        Optional ByVal ItemData As Long, _
                        Optional ByVal Index As Long = -1, _
                        Optional ByVal Selected As Boolean = False) As Long
    
    'Check for the limit on 16-bit default value restriction,
    'however, this restriciton can be avoided by setting
    'the storage using Windows APIs, but this is almost enough
    'for the scope of this control
    If lstListCheckBox.ListCount = 32767 Then _
    Exit Function
    'MsgBox "CheckBoxCombo has reached the maximum no of list items", _
    vbExclamation, UserControl.Name: Exit Function
    
    Dim lReturnIndex As Long
    
    On Error GoTo AddItemErr

    'If the user has selected any form of sorting
    If m_SortOrder > 0 Then
    
        Dim id As Long
        
        With lstListCheckBox
            Select Case m_SortOrder
                Case Alphabetical
                    'Get the index in the list to be inserted
                    'when sorting alphabetically
                    id = SearchIndex(lstListCheckBox, Item, Alphabetical)
                    'Add/insert the item appropriately
                    If .ListCount = 0 Or .List(id) = Item Or _
                    StrComp(Item, .List(id)) = -1 Then
                        .AddItem Item, id
                        If (ItemData > 0) Then _
                        .ItemData(id) = ItemData
                        lReturnIndex = id
                    Else
                        .AddItem Item, id + 1
                        If (ItemData > 0) Then _
                        .ItemData(id + 1) = ItemData
                        lReturnIndex = id + 1
                    End If
                Case InverseAlphabetical
                    'Get the index in the list to be inserted
                    'when sorting inverse-alphabetically
                    id = SearchIndex(lstListCheckBox, Item, InverseAlphabetical)
                    'Add/insert the item appropriately
                    If .ListCount = 0 Or .List(id) = Item Or _
                    StrComp(Item, .List(id)) = 1 Then
                        .AddItem Item, id
                        If (ItemData > 0) Then _
                        .ItemData(id) = ItemData
                        lReturnIndex = id
                    Else
                        .AddItem Item, id + 1
                        If (ItemData > 0) Then _
                        .ItemData(id + 1) = ItemData
                        lReturnIndex = id + 1
                    End If
            End Select
        End With
    Else 'Adding items to the list without sorting
        With lstListCheckBox
            If Index < -1 Then 'If the user has given an index
                .AddItem Item, Index
                If (ItemData > 0) Then _
                .ItemData(Index) = ItemData
                lReturnIndex = Index
            Else 'No particular index given
                .AddItem Item
                If (ItemData > 0) Then _
                .ItemData(.NewIndex) = ItemData
                lReturnIndex = .NewIndex
            End If
        End With
    End If
    
    'If the item needs to be selected, do it
    If Selected Then _
    lstListCheckBox.Selected(lReturnIndex) = True
    
    'Focus on first item
    lstListCheckBox.ListIndex = 0
    
    AddItem = lReturnIndex
    
    'Update the width of the longest text
    Dim lItemWidth As Long
    lItemWidth = GetTextWidth(Item, lstListCheckBox)
    
    If lItemWidth > lLongestTextWidth Then _
    lLongestTextWidth = lItemWidth
    
    Exit Function
   
AddItemErr:
    'MsgBox "Error in adding item to the list.", vbExclamation, UserControl.Name
    AddItem = -1
   
End Function

'Remove item from the list in run-time
Public Function RemoveItem(ByVal Index_or_Item As Variant) As Long
    
    Dim lItemWidth As Long
    
    On Error GoTo RemoveItemErr

    With lstListCheckBox
    
        If VarType(Index_or_Item) = vbInteger Or _
        VarType(Index_or_Item) = vbLong Then
            'Unselect the item if selected
            If .Selected(Index_or_Item) Then _
            .Selected(Index_or_Item) = False
        
            lItemWidth = GetTextWidth(.List(Index_or_Item), lstListCheckBox)
            .RemoveItem Index_or_Item
        
            RemoveItem = .ListCount
        Else
            Dim lReturnIdx  As Long
            lReturnIdx = FindItem(CStr(Index_or_Item), True)
        
            If (lReturnIdx > -1) Then
                If .Selected(lReturnIdx) Then _
                .Selected(lReturnIdx) = False
                
                lItemWidth = GetTextWidth(.List(lReturnIdx), lstListCheckBox)
                .RemoveItem lReturnIdx
            Else
                GoTo RemoveItemErr
            End If
            
            RemoveItem = .ListCount
        End If
    
    End With
    
    'Update the width of the longest text when the item removes
    If lItemWidth = lLongestTextWidth Then _
    lLongestTextWidth = GetLongestTxtInPixels(lstListCheckBox)
    
    Exit Function
    
RemoveItemErr:
    'MsgBox "Error in removing item, check index.", vbExclamation, UserControl.Name
    RemoveItem = -1
    
End Function

'Check for the availability of a give item in the list
Public Function FindItem(ByVal Item As String, Optional Whole As Boolean = True) As Long
    
    If Whole Then
        'FindItem = IIf(SendMessage(lstListCheckBox.hWnd, _
        'LB_FINDSTRINGEXACT, -1&, StrPtr(Item)) = -1, False, True)
        FindItem = SendMessage(lstListCheckBox.hWnd, LB_FINDSTRINGEXACT, -1&, StrPtr(Item))
    Else
        'FindItem = IIf(SendMessage(lstListCheckBox.hWnd, _
        'LB_FINDSTRING, -1&, StrPtr(Item)) = -1, False, True)
        FindItem = SendMessage(lstListCheckBox.hWnd, LB_FINDSTRING, -1&, StrPtr(Item))
    End If
   
End Function

'Retrieve/set a list item of a given index
Public Function List(ByVal Index As Long, Optional ByVal Item As String, Optional ByVal ItemData As Long) As String

    On Error GoTo ListErr

    If Item <> vbNullString Then
        Dim sItem As String
        Dim bSelected As Boolean
        
        If lstListCheckBox.Selected(Index) Then _
        lstListCheckBox.Selected(Index) = False: bSelected = True
        
        sItem = lstListCheckBox.List(Index)
        
        lstListCheckBox.List(Index) = Item
        If ItemData > 0 Then lstListCheckBox.ItemData(Index) = ItemData
        
        If m_SortOrder = 0 Then _
        If bSelected Then lstListCheckBox.Selected(Index) = True
        
        If StrComp(Item, sItem, STR_COMPARE_METHOD) <> 0 Then
            Select Case m_SortOrder
                Case Alphabetical: Call Sort(lstListCheckBox, Alphabetical, True)  'Sort ascending (Alphabetical)
                Case InverseAlphabetical: Call Sort(lstListCheckBox, InverseAlphabetical, True)  'Sort descending (Alphabetical)
                Case Else: ePreviouSortOrder = 0 'If (ePreviouSortOrder <> m_SortOrder) Then _
                'SelectedIndexOperation (2): ePreviouSortOrder = 0
            End Select
            
            'If Len(Item) > Len(sItem) Then
                'Update the width of the longest text when the item changes
                Dim lItemWidth As Long
                lItemWidth = GetTextWidth(Item, lstListCheckBox)
            
                If lItemWidth > lLongestTextWidth Then _
                lLongestTextWidth = lItemWidth
            'End If
        End If
    End If
    
    List = lstListCheckBox.List(Index)
    
    Exit Function
    
ListErr:
    
End Function

'Retrieve/set ItemData of a given item
'Public Function ItemData(ByVal Index As Long, Optional ByVal Item_Data As Long) As Long
'
'    On Error GoTo ItemDataErr
'
'    If Item_Data <> 0 Then _
'    lstListCheckBox.ItemData(Index) = Item_Data
'
'    ItemData = lstListCheckBox.ItemData(Index)
'
'    Exit Function
'
'ItemDataErr:
'    ItemData = -1
'
'End Function

'Clear all items in the list
Public Sub Clear()
    
    If m_CBCUpdate Then
        m_CBCUpdate = False
        Call SelectedIndexOperation(2)
        CBCUpdate = True
    Else
        Call SelectedIndexOperation(2)
    End If
    
    lstListCheckBox.Clear
    cmbComboCheckBox.Text = m_PromptText
    'cmbComboCheckBox.Tag = ""
    
End Sub

'Select/Unselect All items on user request
Public Sub SelectAll(Optional ByVal Selected As Boolean = True)

    Dim i As Long
    
    For i = 0 To lstListCheckBox.ListCount - 1
        lstListCheckBox.Selected(i) = Selected
        DoEvents
    Next
    
    SelectOnFocus cmbComboCheckBox
    
    'SendMessage lstListCheckBox.hWnd, LB_SELITEMRANGE, IIf(Selected = True, 1, 0), _
    '(lstListCheckBox.ListCount - 1)
    
End Sub

'Select item(s) in the list based on given index(es) or item(s)
Public Sub SelectList(ByVal Selection As String, Optional ByVal SelectBy As SelectionType = Index, Optional ByVal Selected As Boolean = True)

    If Selection <> "" Then
    
        Dim selArray() As String
        Dim i As Long
        Dim idx  As Long
        
        On Error GoTo SelectListErr

        selArray = Split(Selection, m_Delimiter)
        
        For i = LBound(selArray) To UBound(selArray)
            If SelectBy = Index Then
                lstListCheckBox.Selected(selArray(i)) = Selected
            Else
                idx = FindItem(CStr(selArray(i)), True)
                If (idx > -1) Then _
                lstListCheckBox.Selected(idx) = Selected
            End If
            DoEvents
        Next i
    End If

    Exit Sub

SelectListErr:

End Sub

'Fill items through an given array as the data source
Public Sub FillListByArray(ByRef DataSource As Variant, _
                           Optional ByVal ClearList As Boolean = False, _
                           Optional ByVal SortOrder As eSortOrder = 0)
   
    Dim l As Long
    Dim splitedData() As String
    
    On Error GoTo FillByArrayErr
    
    If ClearList Then Clear
    
    If SortOrder <> 0 Then Sorted = SortOrder
    
    For l = LBound(DataSource) To UBound(DataSource)
        splitedData = Split(DataSource(l), m_Delimiter)
        Select Case UBound(splitedData)
            Case 0:  AddItem CStr(splitedData(0))
            Case 1:  AddItem CStr(splitedData(0)), CLng(splitedData(1))
            Case 2:  AddItem CStr(splitedData(0)), CLng(splitedData(1)), , CBool(splitedData(2))
        End Select
    Next l
    
    Exit Sub
    
FillByArrayErr:

End Sub

'Fill items through an given Recordset as the data source
Public Sub FillListByRecordset(ByVal DataSource As Object, _
                               ByVal DisplayMember As String, _
                               Optional ByVal ValueMember As String = "", _
                               Optional ByVal SelectedMember As String = "", _
                               Optional ByVal ClearList As Boolean = False, _
                               Optional ByVal SortOrder As eSortOrder = 0)
                               
    On Error GoTo FillByRecordsetErr

    Dim rstDataSource As Object
    
    Set rstDataSource = CreateObject("ADODB.Recordset")
    Set rstDataSource = DataSource
    
    If ClearList Then Clear
    If SortOrder <> 0 Then Sorted = SortOrder
    
    If rstDataSource.RecordCount > 0 Then
        Dim dm As String
        Dim vm As Long
        Dim sm As Boolean
        
        rstDataSource.MoveFirst
        
        'Loop from first record to the last record in
        'Recordset.
        Do Until rstDataSource.EOF
            dm = CStr(rstDataSource(DisplayMember))
        
            vm = 0
            If ValueMember <> "" Then _
            If Not rstDataSource(ValueMember) Is Nothing Then _
            vm = CLng(rstDataSource(ValueMember))
        
            sm = 0
            If SelectedMember <> "" Then _
            If Not rstDataSource(SelectedMember) Is Nothing Then _
            sm = CBool(rstDataSource(SelectedMember))
            
            'vm = IIf(Not rstDataSource(ValueMember) Is Nothing, CLng(rstDataSource(ValueMember)), 0)
            'sm = IIf(Not rstDataSource(SelectedMember) Is Nothing, CBool(rstDataSource(SelectedMember)), 0)
        
            AddItem dm, vm, , sm
            
            'Move to the next record of the Recordset.
            rstDataSource.MoveNext
        Loop
    End If
    
    Set rstDataSource = Nothing
    
    Exit Sub
    
FillByRecordsetErr:
    Set rstDataSource = Nothing
    
End Sub

Public Sub Refresh()

    cmbComboCheckBox.Refresh
    lstListCheckBox.Refresh
    
End Sub

'Show the drop-down list on user request
Public Sub DropDown()
    ShowDropDown
End Sub

'Hide the drop-down list on user request
Public Sub CloseUp()
    HideDropDown
End Sub

Private Sub lstListCheckBox_Click()
    RaiseEvent Click
End Sub

Private Sub lstListCheckBox_DblClick()
    RaiseEvent DblClick
End Sub

Private Sub lstListCheckBox_KeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
End Sub

Private Sub lstListCheckBox_KeyUp(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Private Sub lstListCheckBox_Scroll()
    RaiseEvent Scroll
End Sub

Private Sub cmbComboCheckBox_OLECompleteDrag(Effect As Long)
    RaiseEvent OLECompleteDrag(Effect)
End Sub

Private Sub cmbComboCheckBox_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
    RaiseEvent OLEDragDrop(Data, Effect, Button, Shift, Int(ScaleX(x, UserControl.ScaleMode, vbContainerPosition)), Int(ScaleY(y, UserControl.ScaleMode, vbContainerPosition)))
End Sub

Private Sub cmbComboCheckBox_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single, State As Integer)
    RaiseEvent OLEDragOver(Data, Effect, Button, Shift, Int(ScaleX(x, UserControl.ScaleMode, vbContainerPosition)), Int(ScaleY(y, UserControl.ScaleMode, vbContainerPosition)), State)
End Sub

Private Sub cmbComboCheckBox_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
    RaiseEvent OLEGiveFeedback(Effect, DefaultCursors)
End Sub

Private Sub cmbComboCheckBox_OLESetData(Data As DataObject, DataFormat As Integer)
    RaiseEvent OLESetData(Data, DataFormat)
End Sub

Private Sub cmbComboCheckBox_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    RaiseEvent OLEStartDrag(Data, AllowedEffects)
End Sub

Private Sub cmbComboCheckBox_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
       Case vbKeyRight, vbKeyLeft, vbKeyUp, vbKeyDown
            cmbComboCheckBox.Locked = False
            ShowDropDown
       Case vbKeyEscape
            HideDropDown
       Case Else
            cmbComboCheckBox.Locked = IIf(m_OnListSearch = _
            False, True, False)
    End Select
    
    'SelectOnFocus cmbComboCheckBox
    
    RaiseEvent KeyDown(KeyCode, Shift)
    
End Sub

Private Sub lstListCheckBox_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        Case vbKeyEscape, vbKeyReturn:
            HideDropDown
        Case vbKeyUp:
            If lstListCheckBox.ListIndex = 0 Then HideDropDown
        Case vbKeyDown:
            If lstListCheckBox.ListIndex = lstListCheckBox.ListCount - 1 Then _
            lstListCheckBox.ListIndex = -1
        Case vbKeyF4
            If bVisibility = True Then HideDropDown
    End Select
    
    RaiseEvent KeyDown(KeyCode, Shift)
    
End Sub

Private Sub cmbComboCheckBox_KeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
End Sub

Private Sub cmbComboCheckBox_KeyUp(KeyCode As Integer, Shift As Integer)

    cmbComboCheckBox.Locked = False
    RaiseEvent KeyUp(KeyCode, Shift)
    
End Sub

Private Sub cmbComboCheckBox_Change()
    
    'If bSysText = False And bEditBoxFocus Then
    If bEditBoxFocus Then 'And m_CBCUpdate = True Then
        If (bVisibility = False And cmbComboCheckBox.Text <> "") Then
            ShowDropDown
            cmbComboCheckBox.SetFocus
            cmbComboCheckBox.SelStart = Len(cmbComboCheckBox.Text)
        End If
        Call SearchInList(cmbComboCheckBox.Text)
    End If
    
End Sub

Private Sub cmbComboCheckBox_GotFocus()

    If m_OnListSearch Then _
    bEditBoxFocus = True
    
End Sub

Private Sub cmbComboCheckBox_LostFocus()

    If m_OnListSearch = True Then
       
        If Not lstListCheckBox Is ActiveControl Then
            bEditBoxFocus = False
            If bVisibility Then
                HideDropDown
            Else
                cmbComboCheckBox.Text = _
                IIf(sSelText <> "", sSelText, m_PromptText)
            End If
        End If
    End If
    
End Sub

Private Sub lstListCheckBox_GotFocus()

    If m_OnListSearch Then _
    bEditBoxFocus = False
    
End Sub

Private Sub lstListCheckBox_LostFocus()

    If m_OnListSearch = True Then
        If Not cmbComboCheckBox Is ActiveControl Then
            bEditBoxFocus = False
            HideDropDown
        End If
    Else
        HideDropDown
    End If
    
End Sub

Private Sub lstListCheckBox_ItemCheck(Item As Integer)
    
    If m_CBCUpdate Then
        Call SelectedIndexOperation(1)
        
        cmbComboCheckBox.Text = _
        IIf(sSelText <> "", sSelText, m_PromptText)
        
        DoEvents
        If Len(sSelText) > 3000 Then
            cmbComboCheckBox.Text = Left(sSelText, 3000)
        Else
            'cmbComboCheckBox.Text = _
            IIf(sSelText <> "", sSelText, m_PromptText)
        End If
        DoEvents
        
        'Highlight the Text in ComboBox, if we have
        'made a selection from the list
        If cmbComboCheckBox.Text <> m_PromptText Then _
        SelectOnFocus cmbComboCheckBox
        'ExecuteSelect_ASYNC
    End If
    
    RaiseEvent ItemCheck(Item)
    
End Sub

'Add Controls
Private Sub AddCtrls()

    Set cmbComboCheckBox = Controls.Add("VB.ComboBox", _
    "cmbComboCheckBox")
    
    With cmbComboCheckBox
        .Width = 0
        .Visible = True
    End With
    
    'Set lstListCheckBox = Controls.Add("VB.ListBox", _
    "lstListCheckBox")
    
    'With lstListCheckBox
    '    .Width = 0
    '    .Height = 0
    '    .Visible = False
    'End With
    
End Sub

'Place cotrols
Private Sub PlaceCtrls()

    cmbComboCheckBox.Top = 0
    lstListCheckBox.Top = 0
    cmbComboCheckBox.Left = 0
    lstListCheckBox.Top = 0
    
End Sub

'Get all the associated window handles
Private Sub SethWnd()

    lhWnd = UserControl.hWnd
    lhWndCombo = cmbComboCheckBox.hWnd
    lhWndListBox = lstListCheckBox.hWnd
    lhWndEditBox = FindWindowEx(cmbComboCheckBox.hWnd, _
    0&, vbNullString, vbNullString)
    
    On Error Resume Next
    lhWndParent = Parent.hWnd
    If Err Then Err.Clear
        
End Sub

'Get UserMode
Private Function IsUserMode() As Boolean

    On Error Resume Next
    
    IsUserMode = Ambient.UserMode
    If Err Then:  Err.Clear: IsUserMode = True
    
End Function

'Primary subclassing
Private Sub DoSubclass()
    
    'Subclassing ComboBox
    Call ssc_Subclass(lhWndCombo, , 1, , , True)
    Call ssc_AddMsg(lhWndCombo, WM_CTLCOLORLISTBOX, MSG_BEFORE)
    Call ssc_AddMsg(lhWndCombo, WM_MOUSEMOVE, MSG_BEFORE)
    Call ssc_AddMsg(lhWndCombo, WM_MOUSELEAVE, MSG_BEFORE)
        
    'Subclassing Edit Box
    Call ssc_Subclass(lhWndEditBox, , 1, , , True)
    Call ssc_AddMsg(lhWndEditBox, WM_CUT, MSG_BEFORE)
    Call ssc_AddMsg(lhWndEditBox, WM_PASTE, MSG_BEFORE)
    Call ssc_AddMsg(lhWndEditBox, WM_LBUTTONDBLCLK, MSG_BEFORE)
        
    'Subclassing ListBox
    'Call ssc_Subclass(lhWndListBox, , 1, , , True)
    'Call ssc_AddMsg(lhWndListBox, WM_RBUTTONDOWN)
    'If m_OnListSearch Then
    'Call ssc_AddMsg(lhWndListBox, WM_LBUTTONDOWN)
    
    'Subclassing parent
    'Call ssc_Subclass(lhWndParent, , 1, , , True)
    'Call ssc_AddMsg(lhWndParent, WM_ACTIVATE)
    'Call ssc_AddMsg(lhWndParent, WM_ACTIVATEAPP)
    'Call ssc_AddMsg(lhWndParent, WM_NCLBUTTONDOWN)
    'Call ssc_AddMsg(lhWndParent, WM_MOVING)
    'Call ssc_AddMsg(lhWndParent, WM_SIZING)
    'Call ssc_AddMsg(lhWndParent, WM_SYSCOMMAND)
    
    'Subclassing UC
    'Call ssc_Subclass(lhWnd, , 1, , , True)
    'Call ssc_AddMsg(lhWnd, WM_COMMAND, MSG_BEFORE)
        
    bSubclassed = True
       
End Sub

'Show our DropDown
Private Sub ShowDropDown()
    
    On Error GoTo ShowDropDownErr:
    
    'PLEASE DO NOT CHANGE THE SEQUENCE - Any change might lead to malfunction with weird behavior
    '============================================================================================
    
    If bVisibility = False And bHooked = False Then 'List is fully closed?
    
        RaiseEvent DropDown
        
        SetHook True 'Start hooking & subclassing
        
        With lstListCheckBox
            Dim ih As Long
            Dim wr As RECT
            
            GetWindowRect lhWndCombo, wr 'Get the ComboBox boundaries
            
            .Top = wr.Bottom * Screen.TwipsPerPixelY
            .Left = wr.Left * Screen.TwipsPerPixelX
        
            Dim lTempItems As Integer
            
            'Get a temporal item count if needed
            'If (.ListCount < m_ItemsToDisplay_Default) Or (.ListCount < m_ItemsToDisplay) Then
            If .ListCount < m_ItemsToDisplay Then
                If Not .ListCount = 0 Then _
                lTempItems = .ListCount
            End If
            
            'Get the height of the list based on number of items
            If .ListCount = 0 Then
                .Height = 300
            Else
                ih = ListItemHeight(.hWnd)
                .Height = (ih * IIf(lTempItems > 0, lTempItems, _
                m_ItemsToDisplay) + 4!) * Screen.TwipsPerPixelY
            End If
            
            'Set width of the list
            .Width = cmbComboCheckBox.Width
            
            'If hwnd has changed when the font is changed,
            'reset the lLongestTextWidth
            If .hWnd <> lhWndListBox Then _
            lLongestTextWidth = GetLongestTxtInPixels(lstListCheckBox)
            
            'Arrange list based on the Longest Text Display mode if applied
            Select Case m_LtdisplayMode
                Case eLTDisplayMode.Scrolled 'Scrolled?
                    Call SetScroll(lstListCheckBox)
                Case eLTDisplayMode.Autosized 'Autosized?
                    Call SetAutosize(lstListCheckBox)
                    'If our drop-down list expands beyond the RIGHT boundary of the display monitor
                    'when the 'Autosized' is applied, think about inverse display
                    If .Left + .Width > GetMonitorWorkArea(lhWndParent, eRectBoundary.Right) * Screen.TwipsPerPixelX Then _
                    .Left = (wr.Right * Screen.TwipsPerPixelX) - .Width
                'Case eLTDisplayMode.None
                '     If IsScrollVisible(.hwnd, "HS") Then  Call ShowScrollBar(.hwnd, SBS_HORZ, 1&)
            End Select
            
            'If our drop-down list drops beyond the BOTTOM boundary of the display monitor
            'think about inverse display
            If .Top + .Height > GetMonitorWorkArea(lhWndParent, eRectBoundary.Bottom) * Screen.TwipsPerPixelY Then _
            .Top = (wr.Top * Screen.TwipsPerPixelY) - .Height
                
            'Set the list style
            SetWindowLong .hWnd, GWL_EXSTYLE, WS_EX_PALETTEWINDOW Or WS_EX_CLIENTEDGE
            'Show the list
            ShowWindow .hWnd, SW_SHOWNORMAL
            .Refresh
            .SetFocus
            'Change parent
            SetParent .hWnd, GetDesktopWindow
            'Put the list on the top
            SetWindowPos .hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOSIZE Or SWP_NOMOVE
            
            If cmbComboCheckBox.Text <> m_PromptText Then _
            SelectOnFocus cmbComboCheckBox
            'ExecuteSelect_ASYNC
            cmbComboCheckBox.Locked = True
        End With
        
        DoEvents
                
        SetButtonEffect lhWndCombo, sON 'Set drop-down button effect
        'SetHook True 'Start hooking & subclassing
        bVisibility = True
    End If
    
    Exit Sub
        
ShowDropDownErr:
    'MsgBox Err.Description
    
End Sub

'Hide our drop-down list
Private Sub HideDropDown(Optional ByVal opt As Integer = 0)
   
    On Error Resume Next
    
    'PLEASE DO NOT CHANGE THE SEQUENCE - Any change might lead to malfunction with weird behavior
    '============================================================================================
    
    If bVisibility = True And bHooked = True Then 'List is visible?
        
        With lstListCheckBox
            SetParent .hWnd, hWnd 'Restore parent window
            .Width = 0
            .Height = 0
            .Top = 0
            .Left = 0
        
            'If IsScrollVisible(.hwnd, "HS") Then _
            Call ShowScrollBar(.hwnd, SBS_HORZ, 0&)
            'If IsScrollVisible(.hwnd, "VS") Then _
            Call ShowScrollBar(.hwnd, SBS_VERT, 0&)
        
            'Reset horizontal scroll bar if available
            If IsScrollVisible(.hWnd, "HS") Then _
            SendMessage .hWnd, LB_SETHORIZONTALEXTENT, 0&, 0&
        
            .Visible = False
        End With
        
        If opt = 0 Then
            If cmbComboCheckBox.Visible = True Then _
            cmbComboCheckBox.SetFocus
        End If
        
        If m_OnListSearch Then
            cmbComboCheckBox.Text = _
            IIf(sSelText <> "", sSelText, m_PromptText)
            SelectOnFocus cmbComboCheckBox
            'ExecuteSelect_ASYNC
        End If
        
        SetHook False 'Release hooking & subclassing
        bVisibility = False
        
        If bTemp = True Then
            bTemp = False
        Else
            SetButtonEffect lhWndCombo, sOFF 'Unset drop-down button effect
        End If
        
        RaiseEvent CloseUp
    End If
    
    On Error GoTo 0
    
End Sub

'Set/reset Hooking and subclassing only for our drop-down list
'only when it is opened and closed
Private Sub SetHook(ByVal opt As Boolean)

    If opt = True Then
        'Call shk_SetHook(eHookType.WH_MOUSE_LL, True, eMsgWhen.MSG_BEFORE, , 2) 'Set global hook on Mouse events
        'Call shk_SetHook(eHookType.WH_MOUSE, False, eMsgWhen.MSG_BEFORE, , 2)     'Set app-level hook on Mouse messages
        
        ExecuteHook_ASYNC
         
        Call ssc_Subclass(lhWndParent, , 1, , , True) 'Subclass the parent of UserControl
        Call ssc_AddMsg(lhWndParent, WM_ACTIVATE, MSG_BEFORE)
        Call ssc_AddMsg(lhWndParent, WM_ACTIVATEAPP, MSG_BEFORE)
        Call ssc_AddMsg(lhWndParent, WM_NCLBUTTONDOWN, MSG_BEFORE)
        Call ssc_AddMsg(lhWndParent, WM_MOVING, MSG_BEFORE)
        Call ssc_AddMsg(lhWndParent, WM_SIZING, MSG_BEFORE)
        Call ssc_AddMsg(lhWndParent, WM_SYSCOMMAND, MSG_BEFORE)
        
        'We should check whether our hWnd of the list has changed,
        'specially when the font is changed
        If lstListCheckBox.hWnd <> lhWndListBox Then _
        lhWndListBox = lstListCheckBox.hWnd
           
        Call ssc_Subclass(lhWndListBox, , 1, , , True)
        If m_SelectAllonRC Then _
        Call ssc_AddMsg(lhWndListBox, WM_RBUTTONDOWN, MSG_BEFORE)
        'If m_OnListSearch Then _
        Call ssc_AddMsg(lhWndListBox, WM_LBUTTONDOWN)
        Call ssc_AddMsg(lhWndListBox, WM_LBUTTONDOWN, MSG_BEFORE)
        Call ssc_AddMsg(lhWndListBox, WM_MOUSEMOVE, MSG_BEFORE)
        Call ssc_AddMsg(lhWndListBox, WM_MOUSELEAVE, MSG_BEFORE)
        Call ssc_AddMsg(lhWndListBox, WM_MOUSEWHEEL, MSG_BEFORE)
        Call ssc_AddMsg(lhWndListBox, WM_NCHITTEST)
        
        bHooked = True
    Else
        'Call shk_UnHook(WH_MOUSE_LL) 'Unset global hook
        'Call shk_UnHook(WH_MOUSE) 'Unset app-level hook
        
        If bHookActivated Then
            Call shk_UnHook(WH_MOUSE_LL)
            bHookActivated = False
        End If
        
        SetHook_TMR False
       
        Call ssc_UnSubclass(lhWndParent) 'Unset subclass of parent
        Call ssc_UnSubclass(lhWndListBox) 'Unset subclass of list
        
        bHooked = False
    End If
    
End Sub

'Internal method to Select/Unselect all list items on right-click on the list
Private Sub SelAllRC()

    If lstListCheckBox.ListCount > 0 Then
        Dim i As Long
        Dim bSelected As Boolean
        
        bSelected = False
        
        If m_CBCUpdate Then
            m_CBCUpdate = False
            SetChecked
            CBCUpdate = True
        Else
            SetChecked
        End If
    End If
    
End Sub

'Select/Unselect items
Private Sub SetChecked()

    Dim i As Long
    Dim bSelected As Boolean
        
    bSelected = False
        
    For i = 0 To lstListCheckBox.ListCount - 1
        If lstListCheckBox.Selected(i) = True Then
            bSelected = True
            Exit For
        End If
        DoEvents
    Next
   
    For i = 0 To lstListCheckBox.ListCount - 1
        lstListCheckBox.Selected(i) = Not bSelected
        DoEvents
    Next
    
End Sub


'Searching for a given text in the list
Private Sub SearchInList(ByVal txt As String)

    Dim l As Long

    For l = 0 To lstListCheckBox.ListCount - 1
        If InStr(1, UCase(lstListCheckBox.List(l)), UCase(txt)) <> 0 Then
            lstListCheckBox.ListIndex = l
            Exit For
        End If
        DoEvents
    Next l
    
End Sub

'Manipulate selected items
Private Sub SelectedIndexOperation(ByVal opt As Integer)
    
    Dim lCount As Long
    Dim lItems() As Long
    Dim l As Long
    Dim lRetVal As Long
    Dim sIndexes As String
    
    'Number of selected items.
    lCount = SendMessageByAny(lstListCheckBox.hWnd, LB_GETSELCOUNT, 0&, ByVal 0&)
    
    If (opt = 1) Then _
    ResetCBCStatus
    
    If lCount > 0 Then
        
        If opt = 1 Then _
        lSelCount = lCount
        
        ReDim lItems(0 To lCount - 1) As Long
        
        'Get the selected indexes/item numbers into the array
        lRetVal = SendMessageByAny(lstListCheckBox.hWnd, LB_GETSELITEMS, lCount, lItems(0))
        
        For l = 0 To lCount - 1
            Select Case opt
                Case 1 'Get the items, ItemData values and item indexes seperated by the delimiter
                    sSelText = sSelText + IIf(sSelText = "", "", m_Delimiter) & lstListCheckBox.List(lItems(l))
                    sSelItemData = sSelItemData + IIf(sSelItemData = "", "", m_Delimiter) & lstListCheckBox.ItemData(lItems(l))
                    sSelIndex = sSelIndex + IIf(sSelIndex = "", "", m_Delimiter) & lItems(l)
                Case 2 'Unselect selected items
                    lstListCheckBox.Selected(lItems(l)) = False
            End Select
            DoEvents
        Next l
    End If
    
End Sub

'Set scroll bar on the list
Private Sub SetScroll(ByVal lBx As ListBox)

    Dim lReturn As Long
    
    'lReturn = SendMessage(lBx.hWnd, LB_SETHORIZONTALEXTENT, GetLongestTxtInPixels(lBx) + 20, 0&)
    'If lReturn = 0 Then Call ShowScrollBar(lBx.hwnd, SBS_HORZ, 1&)
    lReturn = SendMessage(lBx.hWnd, LB_SETHORIZONTALEXTENT, lLongestTextWidth + 20, 0&)
    
    'We may need to fix the height of the list
    'if horizontal scroll bar is set
    If IsScrollVisible(lBx.hWnd, "HS") Then
        If m_ItemsToDisplay > 0 Then _
        lBx.Height = lBx.Height + _
        ListItemHeight(lBx.hWnd) * Screen.TwipsPerPixelY
    End If
    
End Sub

'Dynamically autosize the width of the list
Private Sub SetAutosize(ByVal lBx As ListBox)

    Dim lListWidth As Long
    
    If IsScrollVisible(lBx.hWnd) Then
        'lListWidth = UserControl.ScaleX(GetLongestTxtInPixels(lBx), vbPixels, vbTwips) + _
        'UserControl.ScaleX(HSBWidth * 2.3, vbPixels, vbTwips)
        lListWidth = UserControl.ScaleX(lLongestTextWidth, vbPixels, vbTwips) + _
        UserControl.ScaleX(HSBWidth * 2.3, vbPixels, vbTwips)
    Else
        'lListWidth = UserControl.ScaleX(GetLongestTxtInPixels(lBx), vbPixels, vbTwips) + _
        'UserControl.ScaleX(HSBWidth * 1.3, vbPixels, vbTwips)
        lListWidth = UserControl.ScaleX(lLongestTextWidth, vbPixels, vbTwips) + _
        UserControl.ScaleX(HSBWidth * 1.3, vbPixels, vbTwips)
    End If
    
    lBx.Width = IIf(lListWidth > cmbComboCheckBox.Width, lListWidth, cmbComboCheckBox.Width)
    'If IsScrollVisible(lBx.hwnd, "HS") Then Call ShowScrollBar(lBx.hwnd, SBS_HORZ, 0&)
    
End Sub

'Get the longest item in the list in Pixel
Private Function GetLongestTxtInPixels(ByVal lBx As ListBox) As Single

    Dim i As Long
    Dim maxTextWidth As Long
    Dim textWidth As Long
    
    maxTextWidth = 0
    textWidth = 0

    For i = 0 To lBx.ListCount - 1 'Finding the longest item
        textWidth = GetTextWidth(lBx.List(i), lBx)
        If maxTextWidth < textWidth Then maxTextWidth = textWidth
        DoEvents
    Next

    GetLongestTxtInPixels = maxTextWidth '/ Screen.TwipsPerPixelX

End Function

'*** Thanks Rde for the following function ***
'----------------------------------------------

'It helped to compute the width of the string on the selected font
Private Function GetTextWidth(ByVal Str As String, ByVal lBx As ListBox) As Long

    Dim USize As SIZE32
    Dim hDC As Long
    Dim lFont As Long
    Dim lOldFont As Long
    Dim lSize As Long
    Dim rc As Long
    
    With lBx
        ' Get a handle to the device context for the control
        hDC = GetDC(.hWnd)

        ' Obtain a handle to the font using the window message WM_GETFONT,
        ' then assign the font to the device context with SelectObject
        lFont = SendMessage(.hWnd, WM_GETFONT, 0&, 0&)

        ' Select the font in to the device context, and retain prior font
        lOldFont = SelectObject(hDC, lFont)

        ' Determine the width of the string
        rc = GetTextExtentPoint32(hDC, StrPtr(Str), Len(Str), USize)

        ' Reset the device context font
        SelectObject hDC, lOldFont

        ' Release the device context handle
        ReleaseDC .hWnd, hDC
    End With

    ' Allow one pixel for each of the left and right borders
    lSize = USize.cx + 2&
    
    'Get the width in Pixels
    GetTextWidth = lSize
   
End Function

'Check for the visibility of scrollbars of the list
Private Function IsScrollVisible(ByVal hWnd As Long, Optional ByVal SBType = "VS") As Boolean

    Dim Style As Long
    Style = GetWindowLong(hWnd, GWL_STYLE)
    
    Select Case SBType
        Case "VS": IsScrollVisible = _
        IIf((Style And WS_VSCROLL) > 0, True, False)
        Case "HS": IsScrollVisible = _
        IIf((Style And WS_HSCROLL) > 0, True, False)
    End Select
 
End Function

'Get the width of the vertical scrollbar
Private Function HSBWidth() As Long
    HSBWidth = GetSystemMetrics(SM_CXHTHUMB)
End Function

'Get item height of the list
Private Function ListItemHeight(ByVal List_hWnd As Long) As Long
    ListItemHeight = SendMessage(List_hWnd, LB_GETITEMHEIGHT, 0&, ByVal 0&)
End Function

'Get the work area boundaries of the monitor as required
Private Function GetMonitorWorkArea(ByVal hw As Long, ByRef rb As eRectBoundary) As Long

    Dim MI As MONITORINFO
    
    With MI
        .cbSize = LenB(MI)
        GetMonitorInfo MonitorFromWindow(hw), MI
        GetMonitorWorkArea = IIf(rb = eRectBoundary.Bottom, .rcWork.Bottom, .rcWork.Right)
    End With
    
End Function

'Get the item index in the list under the mouse pointer
Private Function GetItemIndexByPoint(ByVal lhw As Long) As Long

    Dim ret As Long
    Dim cp As POINTAPI
    
    GetCursorPos cp
    ret = LBItemFromPt(lhw, cp.x, cp.y, False)
    GetItemIndexByPoint = ret
    
End Function

'Cursor is on the list?
Private Function IsonList() As Boolean

    Dim ret As Long
    Dim cp As POINTAPI
    Dim hw As Long
    
    GetCursorPos cp
    hw = WindowFromPoint(cp.x, cp.y)
    
    IsonList = IIf(hw = lhWndListBox, True, False)
    
End Function

'Get the Delimiter Concatenation character
Private Function GetDelimConcatChar() As String

    Select Case m_DelimiterConcatChar
        Case eDelimiterConcatChar.[Chr(28) - File separator]:
        GetDelimConcatChar = Chr(28)
        Case eDelimiterConcatChar.[Chr(29) - Group separator]:
        GetDelimConcatChar = Chr(29)
        Case eDelimiterConcatChar.[Chr(30) - Record separator]:
        GetDelimConcatChar = Chr(30)
        Case eDelimiterConcatChar.[Chr(31) - Unit separator]:
        GetDelimConcatChar = Chr(31)
        Case eDelimiterConcatChar.None
        GetDelimConcatChar = vbNullString
    End Select

End Function

'Binary search implementation on the sorted list to find the insertion point
'when adding an item, extremly fast performance with thousands of items
Private Function SearchIndex(ByVal lBx As ListBox, ByVal Item As String, ByVal opt As eSortOrder) As Long

    If (lBx.ListCount = 0 Or lBx.ListCount = 1) Then
        SearchIndex = 0
        Exit Function
    End If
    
    Dim lowStr As String
    Dim highStr As String
    Dim lowPos As Long
    Dim highPos As Long
    Dim l As Long
    
    With lBx
        If opt = Alphabetical Then 'Searching in the list if sroted alphabetically
            lowStr = .List(0)
            highStr = .List(.ListCount - 1)
            lowPos = 0
            highPos = .ListCount - 1
            
            Do While StrComp(lowStr, highStr, STR_COMPARE_METHOD) = -1 Or _
            StrComp(lowStr, highStr, STR_COMPARE_METHOD) = 0
                l = (lowPos + highPos) / 2
                If Item = .List(l) Then
                    Exit Do
                ElseIf StrComp(Item, .List(l), _
                STR_COMPARE_METHOD) = -1 Then
                    If l = 0 Then Exit Do
                    highPos = l - 1
                    highStr = .List(l - 1)
                ElseIf StrComp(Item, .List(l), _
                STR_COMPARE_METHOD) = 1 Then
                    If l = .ListCount - 1 Then Exit Do
                    lowPos = l + 1
                    lowStr = .List(l + 1)
                End If
                'DoEvents
            Loop
        ElseIf opt = InverseAlphabetical Then 'Searching in the list if sroted inverse-alphabetically
            lowStr = .List(.ListCount - 1)
            highStr = .List(0)
            lowPos = .ListCount - 1
            highPos = 0
        
            Do While StrComp(lowStr, highStr, STR_COMPARE_METHOD) = -1 Or _
            StrComp(lowStr, highStr, STR_COMPARE_METHOD) = 0
                l = (lowPos + highPos) / 2
                If Item = .List(l) Then
                    Exit Do
                ElseIf StrComp(Item, .List(l), _
                STR_COMPARE_METHOD) = -1 Then
                    If l = .ListCount - 1 Then Exit Do
                    highPos = l + 1
                    highStr = .List(l + 1)
                ElseIf StrComp(Item, .List(l), _
                STR_COMPARE_METHOD) = 1 Then
                    If l = 0 Then Exit Do
                    lowPos = l - 1
                    lowStr = .List(l - 1)
                End If
                'DoEvents
            Loop
        End If
    End With
    
    'Return the insertion point or the nearest
    SearchIndex = l
    
End Function

'On demand sorting is done based on the general Quicksort algorithm,
'so this should be efficient for most of the general cases, even with
'thousands of items
Private Sub Sort(ByVal lBx As ListBox, ByVal SortOrder As eSortOrder, Optional ByVal Forced As Boolean = False)

    'If sort order or number of items in the list has changed
    'we should proceed with the sorting
    If (ePreviouSortOrder <> SortOrder) Or _
    (lBx.ListCount > lPreviousListCount) Or Forced Then
        Dim idx As Long
        'Dim lSelcount As Long
        'Dim lItems() As Long
        
        'For iDx = 0 To lstListCheckBox.ListCount - 1
        '    If lstListCheckBox.Selected(iDx) = True Then _
        '    lstListCheckBox.Selected(iDx) = False
        'Next
        
        'Clear any selection
        'If Forced = False Then
        If m_CBCUpdate Then
            m_CBCUpdate = False
            Call SelectedIndexOperation(2)
            CBCUpdate = True
        Else
            Call SelectedIndexOperation(2)
        End If
     
        Dim listDataArray() As listData
        ReDim listDataArray(0 To lBx.ListCount - 1) 'Set array size
    
        'Fill our array of type ListData
        For idx = LBound(listDataArray) To UBound(listDataArray)
            listDataArray(idx).Item = lBx.List(idx)
            listDataArray(idx).ItemData = lBx.ItemData(idx)
            'DoEvents
        Next idx
        
        'Sort the array first using Quicksort
        Quicksort listDataArray, LBound(listDataArray), _
        UBound(listDataArray), SortOrder
    
        'Get the selected indexes if available
        'GetSelIndexes lItems, lSelcount
    
        'Clear the list and add sorted array items and
        'associated ItemData back to our list
        lBx.Clear
        For idx = LBound(listDataArray) To UBound(listDataArray)
            lBx.AddItem listDataArray(idx).Item
            lBx.ItemData(lBx.NewIndex) = listDataArray(idx).ItemData
            'DoEvents
        Next idx
    
        'Restore selected indexes
        'RestoreSelIndexes lItems, lSelcount
    
        'Save status
        ePreviouSortOrder = SortOrder
        lPreviousListCount = lBx.ListCount
        
        'Reset selection
        cmbComboCheckBox.Text = m_PromptText
        lstListCheckBox.ListIndex = 0
    End If
    
End Sub

'Recursive Quicksort algorithm sorting our array in ascending or descending
Private Sub Quicksort(ByRef lstDataArr() As listData, ByVal first As Long, ByVal last As Long, ByVal SortOrder As eSortOrder)

    Dim low As Long
    Dim high As Long
    Dim midValue As String
        
    low = first
    high = last
    midValue = lstDataArr((first + last) \ 2).Item
        
    Do
        Select Case SortOrder
            Case Alphabetical 'For ascending
                While StrComp(lstDataArr(low).Item, midValue, _
                STR_COMPARE_METHOD) = -1
                    low = low + 1
                Wend
                While StrComp(lstDataArr(high).Item, midValue, _
                STR_COMPARE_METHOD) = 1
                    high = high - 1
                Wend
            Case InverseAlphabetical 'For descending
                While StrComp(lstDataArr(low).Item, midValue, _
                STR_COMPARE_METHOD) = 1
                    low = low + 1
                Wend
                While StrComp(lstDataArr(high).Item, midValue, _
                STR_COMPARE_METHOD) = -1
                    high = high - 1
                Wend
        End Select
            
        If low <= high Then 'Swap in the array
            Swap lstDataArr(low).Item, lstDataArr(high).Item, _
            lstDataArr(low).ItemData, lstDataArr(high).ItemData
            low = low + 1
            high = high - 1
        End If
        
    Loop While low <= high
        
    'Recursive calls
    If first < high Then Quicksort lstDataArr, first, high, SortOrder
    If low < last Then Quicksort lstDataArr, low, last, SortOrder
        
    End Sub

'Swap both Item and ItemData
Private Sub Swap(ByRef sItem1 As String, ByRef sItem2 As String, _
ByRef lItemData1 As Long, ByRef lItemData2 As Long)

    Dim sTemp As String
    Dim lTemp As Long
              
    sTemp = sItem1
    sItem1 = sItem2
    sItem2 = sTemp
        
    lTemp = lItemData1
    lItemData1 = lItemData2
    lItemData2 = lTemp
    
End Sub

'Private Sub GetSelIndexes(ByRef aItem() As Long, ByRef sc As Long)
'
'    Dim lCount As Long
'    Dim l As Long
'    Dim lRetVal As Long
'
'    'Number of selected items.
'    lCount = SendMessage(lstListCheckBox.hwnd, LB_GETSELCOUNT, 0&, 0&)
'    sc = lCount
'
'    If lCount > 0 Then
'        ReDim aItem(0 To lCount - 1) As Long
'        lRetVal = SendMessage(lstListCheckBox.hwnd, LB_GETSELITEMS, lCount, aItem(0))
'    End If
'
'End Sub

'Private Sub RestoreSelIndexes(ByRef aItem() As Long, ByVal sc As Long)
'
'    Dim l As Long
'
'    If sc > 0 Then
'        cmbComboCheckBox.Text = m_PromptText
'        For l = 0 To sc - 1
'            lstListCheckBox.Selected(aItem(l)) = True
'        Next l
'    End If
'
'End Sub

'Select text on control
Private Sub SelectOnFocus(ByVal ctrl As Control)
    
    If Not m_OnListSearch Then _
    DoEvents
    
    With ctrl
        .SelStart = 0
        .SelLength = Len(ctrl.Text)
    End With
    
End Sub

'Reset CBS status
Private Sub ResetCBCStatus()

    sSelText = ""
    sSelItemData = ""
    sSelIndex = ""
    lSelCount = 0
    
End Sub

'For generating a mouse leave Windows message
Private Sub TrackMouseLeave(ByVal lng_hWnd As Long)

    Dim ET As tagTRACKMOUSEEVENT
    
    With ET
        .cbSize = Len(ET)
        .hwndTrack = lng_hWnd
        .dwFlags = TME_LEAVE
    End With
    
    TrackMouseEvent ET
    
End Sub

'Set/unset drop-down button effect to show our interaction
Private Sub SetButtonEffect(ByVal cmhw As Long, ByVal status As eEfectStatus)

    If GetWindowTheme(cmhw) > 0 Then
        Dim xc As Long
        Dim yc As Long
        Dim pkd As Long
        Dim wrect As RECT
    
        ' Get the coordinates of the ComboBox
        Call GetWindowRect(cmhw, wrect)
    
        If status = sON Then
            xc = (wrect.Right - wrect.Left) - 8
            yc = (wrect.Bottom - wrect.Top) / 2
            pkd = (yc * &H10000) + xc
        Else
            xc = (wrect.Right - wrect.Left) / 2
            yc = (wrect.Bottom - wrect.Top) / 2
            pkd = (yc * &H10000) + xc
        End If
    
        Call SendMessage(cmhw, WM_MOUSEMOVE, ByVal CLng(0), ByVal pkd)
    End If
                
End Sub

'Initialize Styles
Private Sub InitStyles()

   On Error GoTo ErrInit
   
   Dim iccex As tInitCommonControlsEx
   
   If IsXPorHigher Then
      hShell32 = LoadLibrary(StrPtr("shell32.dll")) 'Prevent crashes on Windows XP
      iccex.dwSize = LenB(iccex)
      iccex.dwICC = ICC_USEREX_CLASSES
      InitCommonControlsEx iccex
   End If
   
ErrInit:

End Sub

'Release shell32 handle
Private Sub TermStyles()

   If hShell32 Then FreeLibrary hShell32
   hShell32 = 0&
   
End Sub

'Running on Windows XP or higher?
Private Function IsXPorHigher() As Boolean

   Dim osvi As OSVERSIONINFO
   Dim bCorrectOS As Boolean
   
   bCorrectOS = False
   
   If osvi.dwOSVersionInfoSize = 0& Then
      osvi.dwOSVersionInfoSize = LenB(osvi)
      If GetVersionEx(osvi) Then bCorrectOS = _
      (osvi.dwMajorVersion + osvi.dwMinorVersion) > 5&
   End If
   
   IsXPorHigher = bCorrectOS
   
End Function

'Check whether the standard ComboBox animation is applied
'Private Function IsCmbAnimationApplied() As Boolean

'    Dim lRet As Long
'    Dim bOut As Boolean

'    lRet = SystemParametersInfo _
'    (SPI_GETCOMBOBOXANIMATION, 0, bOut, 0)
    
'    If lRet = 0 Then _
'    bOut = True
    
'    IsCmbAnimationApplied = bOut
    
'End Function

'Private Sub ExecuteSelect_ASYNC()

'   Dim lTimeProc As Long
    
'    lTimeProc = scb_SetCallbackAddr(4, 3) 'Get the timer callback address
'    SetTimer lhWnd, 2, 0, lTimeProc 'Create a timer
    
'End Sub

'Creates a speciall timer to execute 'HideDropDown' procedure
Private Sub ExecuteHide_ASYNC()

    Dim lTimeProc As Long
    
    lTimeProc = scb_SetCallbackAddr(4, 3) 'Get the timer callback address
    SetTimer lhWnd, 1, 1, lTimeProc 'Create a timer with 1 millisecond
    
End Sub

'Hook to be executed seperately
Private Sub ExecuteHook_ASYNC()

   'Dim lTimeProc As Long
    
   'lTimeProc = scb_SetCallbackAddr(4, 3) 'Get the timer callback address
   'SetTimer lhWnd, 2, 0, lTimeProc 'Create a timer
   'bHookActivated = True
   
   bHookActivated = shk_SetHook(eHookType.WH_MOUSE_LL, True, _
   eMsgWhen.MSG_BEFORE, , 2) 'Set global hook on Mouse events
   
   DoEvents
   
End Sub

'When to apply hook, if a non-client area is hit
Private Sub SetHook_TMR(Optional ByVal opt As Boolean = True)
    
    If opt = True Then
        Dim lTimeProc As Long
        lTimeProc = scb_SetCallbackAddr(4, 3) 'Get the timer callback address
        'Create a timer with 1 millisecond
        If SetTimer(lhWnd, 3, 1, lTimeProc) > 0 Then _
        bHookTmrActivated = True
    Else
        If bHookTmrActivated Then
            KillTimer lhWnd, 3
            bHookTmrActivated = False
        End If
    End If
   
End Sub

'Get Low-level mouse event input data into a structure to be used
Private Property Get xMSLLHOOKSTRUCT(ByVal lParam As Long) As MSLLHOOKSTRUCT
    Call CopyMemory(xMSLLHOOKSTRUCT, ByVal lParam, LenB(xMSLLHOOKSTRUCT))
End Property

'Get mouse event input data into a structure to be used
'Private Property Get xMOUSEHOOKSTRUCT(ByVal lParam As Long) As MOUSEHOOKSTRUCT
'    Call CopyMemory(xMOUSEHOOKSTRUCT, ByVal lParam, LenB(xMOUSEHOOKSTRUCT))
'End Property

'========================================================================================
' Subclass code - The programmer may call any of the following Subclass_??? routines
'========================================================================================

'-------------------------------------------------------------------------------------------------
'========================================================================================================
' TO USE IDE-SAFE CALLBACKS...
'==============================
' 1. Include all common-use items in above "common-use" section
' 2. Include the following routines:  scb_ = self-callback
'     scb_SetCallbackAddr - used the same as AddressOf for class/form/uc/ppg routines
'  -  scb_ReleaseCallback - used to release memory for a specific callback
'  -  scb_TerminateCallbacks - used to terminate all callback addresses (release allocated memory)
'(-) can be removed if not needed. See their comments
' all of above can be made public if so desired
' 3. In your form/uc/class unload/terminate event, include the statement: scb_TerminateCallbacks
'
' Special notes:
'  a. scb_SetCallbackAddr uses function ordinals. Last routine in the class/form/uc/ppg is Ordinal #1, second to last is Ordinal #2, etc
'         IMPORTANT: Routines used for callbacks MUST NOT be Public, can be Private or Friend
'  b. Within scb_SetCallbackAddr, set the number of simultaneous callback addresses you will need
'  c. The callback function in your class/form/uc/ppg must be a Function that returns Long.
'     For example. The callback routine for a timer has no return value per MSDN, but when that timer
'     procedure is coded, the callback function must return a long. The return value is not important in that case
'  d. VB5 users. Search for zFnAddr("vba6", "EbMode") and replace with zFnAddr("vba5", "EbMode")
'  e. Do not terminate application while stopped in the callback procedure
'  f. At a minimum, review scb_SetCallbackAddr, scb_ReleaseCAllback & scb_TerminateCallbacks
'
'-SelfCallback specific declarations----------------------------------------------------------
' none
'-------------------------------------------------------------------------------------------------

'Private Sub Class_Terminate()   ' sample terminate/unload event'

'    ssc_Terminate      '(add this to Unload or Terminate event if you are subclassing)
'    shk_TerminateHooks  '(add this to Unload or Terminate event if you are hooking)
'    scb_TerminateCallbacks '(add this to Unload or Terminate event if you are using callbacks)

'End Sub

'-The following routines are exclusively for the ssc_subclass routines----------------------------

Private Function ssc_Subclass(ByVal lng_hWnd As Long, _
                              Optional ByVal lParamUser As Long = 0, _
                              Optional ByVal nOrdinal As Long = 1, _
                              Optional ByVal oCallback As Object = Nothing, _
                              Optional ByVal bIdeSafety As Boolean = True, _
                              Optional ByVal bUnicode As Boolean = False) As Boolean 'Subclass the specified window handle

'*************************************************************************************************
'* lng_hWnd   - Handle of the window to subclass
'* lParamUser - Optional, user-defined callback parameter
'* nOrdinal   - Optional, ordinal index of the callback procedure. 1 = last private method, 2 = second last private method, etc.
'* oCallback  - Optional, the object that will receive the callback. If undefined, callbacks are sent to this object's instance
'* bIdeSafety - Optional, enable/disable IDE safety measures. NB: you should really only disable IDE safety in a UserControl for design-time subclassing
'* bUnicode - Optional, if True, Unicode API calls will be made to the window vs ANSI calls
'*************************************************************************************************
'* cSelfSub - self-subclassing class template
'* Paul_Caton@hotmail.com
'* Copyright free, use and abuse as you see fit.
'*
'* v1.0 Re-write of the SelfSub/WinSubHook-2 submission to Planet Source Code............ 20060322
'* v1.1 VirtualAlloc memory to prevent Data Execution Prevention faults on Win64......... 20060324
'* v1.2 Thunk redesigned to handle unsubclassing and memory release...................... 20060325
'* v1.3 Data array scrapped in favour of property accessors.............................. 20060405
'* v1.4 Optional IDE protection added
'*      User-defined callback parameter added
'*      All user routines that pass in a hWnd get additional validation
'*      End removed from zError.......................................................... 20060411
'* v1.5 Added nOrdinal parameter to ssc_Subclass
'*      Switched machine-code array from Currency to Long................................ 20060412
'* v1.6 Added an optional callback target object
'*      Added an IsBadCodePtr on the callback address in the thunk prior to callback..... 20060413
'*************************************************************************************************
' Subclassing procedure must be declared identical to the one at the end of this class (Sample at Ordinal #1)

' \\LaVolpe - reworked routine a bit, revised the ASM to allow auto-unsubclass on WM_DESTROY

Dim z_Sc(0 To IDX_UNICODE) As Long                 'Thunk machine-code initialised here
Const CODE_LEN      As Long = 4 * IDX_UNICODE      'Thunk length in bytes

Const MEM_LEN       As Long = CODE_LEN + (8 * (MSG_ENTRIES))  'Bytes to allocate per thunk, data + code + msg tables
Const PAGE_RWX      As Long = &H40&                'Allocate executable memory
Const MEM_COMMIT    As Long = &H1000&              'Commit allocated memory
Const MEM_RELEASE   As Long = &H8000&              'Release allocated memory flag
Const IDX_EBMODE    As Long = 3                    'Thunk data index of the EbMode function address
Const IDX_CWP       As Long = 4                    'Thunk data index of the CallWindowProc function address
Const IDX_SWL       As Long = 5                    'Thunk data index of the SetWindowsLong function address
Const IDX_FREE      As Long = 6                    'Thunk data index of the VirtualFree function address
Const IDX_BADPTR    As Long = 7                    'Thunk data index of the IsBadCodePtr function address
Const IDX_OWNER     As Long = 8                    'Thunk data index of the Owner object's vTable address
Const IDX_CALLBACK  As Long = 10                   'Thunk data index of the callback method address
Const IDX_EBX       As Long = 16                   'Thunk code patch index of the thunk data
Const GWL_WNDPROC   As Long = -4                   'SetWindowsLong WndProc index
Const WNDPROC_OFF   As Long = &H38                 'Thunk offset to the WndProc execution address
Const SUB_NAME      As String = "ssc_Subclass"     'This routine's name

Dim nAddr         As Long
Dim nID           As Long
Dim nMyID         As Long

    If IsWindow(lng_hWnd) = 0 Then                      'Ensure the window handle is valid
        zError SUB_NAME, "Invalid window handle"
        Exit Function
    End If

    nMyID = GetCurrentProcessId                         'Get this process's ID
    GetWindowThreadProcessId lng_hWnd, nID              'Get the process ID associated with the window handle
    If nID <> nMyID Then                                'Ensure that the window handle doesn't belong to another process
        zError SUB_NAME, "Window handle belongs to another process"
        Exit Function
    End If

    If oCallback Is Nothing Then Set oCallback = Me     'If the user hasn't specified the callback owner

    nAddr = zAddressOf(oCallback, nOrdinal)             'Get the address of the specified ordinal method
    If nAddr = 0 Then                                   'Ensure that we've found the ordinal method
        zError SUB_NAME, "Callback method not found"
        Exit Function
    End If

    z_ScMem = VirtualAlloc(0, MEM_LEN, MEM_COMMIT, PAGE_RWX) 'Allocate executable memory

    If z_ScMem <> 0 Then                                  'Ensure the allocation succeeded

        If z_scFunk Is Nothing Then Set z_scFunk = New Collection 'If this is the first time through, do the one-time initialization
        On Error GoTo CatchDoubleSub                              'Catch double subclassing
        z_scFunk.Add z_ScMem, "h" & lng_hWnd                    'Add the hWnd/thunk-address to the collection
        On Error GoTo 0

        ' \\Tai Chi Minh Ralph Eastwood - fixed bug where the MSG_AFTER was not being honored
        ' \\LaVolpe - modified thunks to allow auto-unsubclassing when WM_DESTROY received
        z_Sc(14) = &HD231C031: z_Sc(15) = &HBBE58960: z_Sc(16) = &H12345678: z_Sc(17) = &HF63103FF: z_Sc(18) = &H750C4339: z_Sc(19) = &H7B8B4A38: z_Sc(20) = &H95E82C: z_Sc(21) = &H7D810000: z_Sc(22) = &H228&: z_Sc(23) = &HC70C7500: z_Sc(24) = &H20443: z_Sc(25) = &H5E90000: z_Sc(26) = &H39000000: z_Sc(27) = &HF751475: z_Sc(28) = &H25E8&: z_Sc(29) = &H8BD23100: z_Sc(30) = &H6CE8307B: z_Sc(31) = &HFF000000: z_Sc(32) = &H10C2610B: z_Sc(33) = &HC53FF00: z_Sc(34) = &H13D&: z_Sc(35) = &H85BE7400: z_Sc(36) = &HE82A74C0: z_Sc(37) = &H2&: z_Sc(38) = &H75FFE5EB: z_Sc(39) = &H2C75FF30: z_Sc(40) = &HFF2875FF: z_Sc(41) = &H73FF2475: z_Sc(42) = &H1053FF24: z_Sc(43) = &H811C4589: z_Sc(44) = &H13B&: z_Sc(45) = &H39727500:
        z_Sc(46) = &H6D740473: z_Sc(47) = &H2473FF58: z_Sc(48) = &HFFFFFC68: z_Sc(49) = &H873FFFF: z_Sc(50) = &H891453FF: z_Sc(51) = &H7589285D: z_Sc(52) = &H3045C72C: z_Sc(53) = &H8000&: z_Sc(54) = &H8920458B: z_Sc(55) = &H4589145D: z_Sc(56) = &HC4816124: z_Sc(57) = &H4&: z_Sc(58) = &H8B1862FF: z_Sc(59) = &H853AE30F: z_Sc(60) = &H810D78C9: z_Sc(61) = &H4C7&: z_Sc(62) = &H28458B00: z_Sc(63) = &H2975AFF2: z_Sc(64) = &H2873FF52: z_Sc(65) = &H5A1C53FF: z_Sc(66) = &H438D1F75: z_Sc(67) = &H144D8D34: z_Sc(68) = &H1C458D50: z_Sc(69) = &HFF3075FF: z_Sc(70) = &H75FF2C75: z_Sc(71) = &H873FF28: z_Sc(72) = &HFF525150: z_Sc(73) = &H53FF2073: z_Sc(74) = &HC328C328

        z_Sc(IDX_EBX) = z_ScMem                                                 'Patch the thunk data address
        z_Sc(IDX_INDEX) = lng_hWnd                                               'Store the window handle in the thunk data
        z_Sc(IDX_BTABLE) = z_ScMem + CODE_LEN                                   'Store the address of the before table in the thunk data
        z_Sc(IDX_ATABLE) = z_ScMem + CODE_LEN + ((MSG_ENTRIES + 1) * 4)         'Store the address of the after table in the thunk data
        z_Sc(IDX_OWNER) = ObjPtr(oCallback)                                     'Store the callback owner's object address in the thunk data
        z_Sc(IDX_CALLBACK) = nAddr                                              'Store the callback address in the thunk data
        z_Sc(IDX_PARM_USER) = lParamUser                                        'Store the lParamUser callback parameter in the thunk data

        ' \\LaVolpe - validate unicode request & cache unicode usage
        If bUnicode Then bUnicode = (IsWindowUnicode(lng_hWnd) <> 0&)
        z_Sc(IDX_UNICODE) = bUnicode                                            'Store whether the window is using unicode calls or not

        ' \\LaVolpe - added extra parameter "bUnicode" to the zFnAddr calls
        z_Sc(IDX_FREE) = zFnAddr("kernel32", "VirtualFree", bUnicode)           'Store the VirtualFree function address in the thunk data
        z_Sc(IDX_BADPTR) = zFnAddr("kernel32", "IsBadCodePtr", bUnicode)        'Store the IsBadCodePtr function address in the thunk data

        Debug.Assert zInIDE
        If bIdeSafety = True And z_IDEflag = 1 Then                             'If the user wants IDE protection
            z_Sc(IDX_EBMODE) = zFnAddr("vba6", "EbMode", bUnicode)                'Store the EbMode function address in the thunk data
        End If

        ' \\LaVolpe - use ANSI for non-unicode usage, else use WideChar calls
        If bUnicode Then
            z_Sc(IDX_CWP) = zFnAddr("user32", "CallWindowProcW", bUnicode)          'Store CallWindowProc function address in the thunk data
            z_Sc(IDX_SWL) = zFnAddr("user32", "SetWindowLongW", bUnicode)           'Store the SetWindowLong function address in the thunk data
            z_Sc(IDX_UNICODE) = 1
            RtlMoveMemory z_ScMem, VarPtr(z_Sc(0)), CODE_LEN                        'Copy the thunk code/data to the allocated memory
            nAddr = SetWindowLongW(lng_hWnd, GWL_WNDPROC, z_ScMem + WNDPROC_OFF)    'Set the new WndProc, return the address of the original WndProc
        Else
            z_Sc(IDX_CWP) = zFnAddr("user32", "CallWindowProcA", bUnicode)          'Store CallWindowProc function address in the thunk data
            z_Sc(IDX_SWL) = zFnAddr("user32", "SetWindowLongA", bUnicode)           'Store the SetWindowLong function address in the thunk data
            RtlMoveMemory z_ScMem, VarPtr(z_Sc(0)), CODE_LEN                        'Copy the thunk code/data to the allocated memory
            nAddr = SetWindowLongA(lng_hWnd, GWL_WNDPROC, z_ScMem + WNDPROC_OFF)    'Set the new WndProc, return the address of the original WndProc
        End If
        If nAddr = 0 Then                                                           'Ensure the new WndProc was set correctly
            zError SUB_NAME, "SetWindowLong failed, error #" & Err.LastDllError
            GoTo ReleaseMemory
        End If
        'Store the original WndProc address in the thunk data
        RtlMoveMemory z_ScMem + IDX_WNDPROC * 4, VarPtr(nAddr), 4&              ' z_Sc(IDX_WNDPROC) = nAddr
        ssc_Subclass = True                                                     'Indicate success
    Else
        zError SUB_NAME, "VirtualAlloc failed, error: " & Err.LastDllError
    End If

Exit Function                                                             'Exit ssc_Subclass

CatchDoubleSub:
    zError SUB_NAME, "Window handle is already subclassed"

ReleaseMemory:
    VirtualFree z_ScMem, 0, MEM_RELEASE                                       'ssc_Subclass has failed after memory allocation, so release the memory

End Function

'Terminate all subclassing

Private Sub ssc_Terminate()

' can be made public. Releases all subclassing
' can be removed and zTerminateThunks can be called directly

    zTerminateThunks SubclassThunk

End Sub

'UnSubclass the specified window handle

Private Sub ssc_UnSubclass(ByVal lng_hWnd As Long)

' can be made public. Releases a specific subclass
' can be removed and zUnThunk can be called directly

    zUnThunk lng_hWnd, SubclassThunk

End Sub

'Add the message value to the window handle's specified callback table

Private Sub ssc_AddMsg(ByVal lng_hWnd As Long, ByVal uMsg As Long, Optional ByVal When As eMsgWhen = MSG_AFTER)

' Note: can be removed if not needed and zAddMsg can be called directly

    If IsBadCodePtr(zMap_VFunction(lng_hWnd, SubclassThunk)) = 0 Then                 'Ensure that the thunk hasn't already released its memory
        If When And MSG_BEFORE Then                                             'If the message is to be added to the before original WndProc table...
            zAddMsg uMsg, IDX_BTABLE                                              'Add the message to the before table
        End If
        If When And MSG_AFTER Then                                              'If message is to be added to the after original WndProc table...
            zAddMsg uMsg, IDX_ATABLE                                              'Add the message to the after table
        End If
    End If

End Sub

'Delete the message value from the window handle's specified callback table

Private Sub ssc_DelMsg(ByVal lng_hWnd As Long, ByVal uMsg As Long, Optional ByVal When As eMsgWhen = MSG_AFTER)

' Note: can be removed if not needed and zDelMsg can be called directly

    If IsBadCodePtr(zMap_VFunction(lng_hWnd, SubclassThunk)) = 0 Then                'Ensure that the thunk hasn't already released its memory
        If When And MSG_BEFORE Then                                             'If the message is to be deleted from the before original WndProc table...
            zDelMsg uMsg, IDX_BTABLE                                              'Delete the message from the before table
        End If
        If When And MSG_AFTER Then                                              'If the message is to be deleted from the after original WndProc table...
            zDelMsg uMsg, IDX_ATABLE                                              'Delete the message from the after table
        End If
    End If

End Sub

'Call the original WndProc

Private Function ssc_CallOrigWndProc(ByVal lng_hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

' \\LaVolpe - Use ANSI API calls for non-unicode usage else use WideChar calls
' Note: can be removed if you do not use this function inside of your window procedure

    If IsBadCodePtr(zMap_VFunction(lng_hWnd, SubclassThunk)) = 0 Then            'Ensure that the thunk hasn't already released its memory
        If zData(IDX_UNICODE) Then
            ssc_CallOrigWndProc = CallWindowProcW(zData(IDX_WNDPROC), lng_hWnd, uMsg, wParam, lParam) 'Call the original WndProc of the passed window handle parameter
        Else
            ssc_CallOrigWndProc = CallWindowProcA(zData(IDX_WNDPROC), lng_hWnd, uMsg, wParam, lParam) 'Call the original WndProc of the passed window handle parameter
        End If
    End If

End Function

'Get the subclasser lParamUser callback parameter

Private Function zGet_lParamUser(ByVal hWnd_Hook_ID As Long, vType As eThunkType) As Long

'Note: can be removed if you never need to retrieve/update your user-defined paramter. See ssc_Subclass

    If vType <> CallbackThunk Then
        If IsBadCodePtr(zMap_VFunction(hWnd_Hook_ID, vType)) = 0 Then        'Ensure that the thunk hasn't already released its memory
            zGet_lParamUser = zData(IDX_PARM_USER)                                'Get the lParamUser callback parameter
        End If
    End If

End Function

'Let the subclasser lParamUser callback parameter

Private Sub zSet_lParamUser(ByVal hWnd_Hook_ID As Long, vType As eThunkType, NewValue As Long)

'Note: can be removed if you never need to retrieve/update your user-defined paramter. See ssc_Subclass

    If vType <> CallbackThunk Then
        If IsBadCodePtr(zMap_VFunction(hWnd_Hook_ID, vType)) = 0 Then          'Ensure that the thunk hasn't already released its memory
            zData(IDX_PARM_USER) = NewValue                                         'Set the lParamUser callback parameter
        End If
    End If

End Sub

'Add the message to the specified table of the window handle

Private Sub zAddMsg(ByVal uMsg As Long, ByVal nTable As Long)

Dim nCount As Long                                                        'Table entry count
Dim nBase  As Long                                                        'Remember z_ScMem
Dim i      As Long                                                        'Loop index

    nBase = z_ScMem                                                           'Remember z_ScMem so that we can restore its value on exit
    z_ScMem = zData(nTable)                                                   'Map zData() to the specified table

    If uMsg = ALL_MESSAGES Then                                               'If ALL_MESSAGES are being added to the table...
        nCount = ALL_MESSAGES                                                   'Set the table entry count to ALL_MESSAGES
    Else
        nCount = zData(0)                                                       'Get the current table entry count
        If nCount >= MSG_ENTRIES Then                                           'Check for message table overflow
            zError "zAddMsg", "Message table overflow. Either increase the value of Const MSG_ENTRIES or use ALL_MESSAGES instead of specific message values"
            GoTo Bail
        End If

        For i = 1 To nCount                                                     'Loop through the table entries
            If zData(i) = 0 Then                                                  'If the element is free...
                zData(i) = uMsg                                                     'Use this element
                GoTo Bail                                                           'Bail
            ElseIf zData(i) = uMsg Then                                           'If the message is already in the table...
                GoTo Bail                                                           'Bail
            End If
        Next i                                                                  'Next message table entry

        nCount = i                                                              'On drop through: i = nCount + 1, the new table entry count
        zData(nCount) = uMsg                                                    'Store the message in the appended table entry
    End If

    zData(0) = nCount                                                         'Store the new table entry count
Bail:
    z_ScMem = nBase                                                           'Restore the value of z_ScMem

End Sub

'Delete the message from the specified table of the window handle

Private Sub zDelMsg(ByVal uMsg As Long, ByVal nTable As Long)

Dim nCount As Long                                                        'Table entry count
Dim nBase  As Long                                                        'Remember z_ScMem
Dim i      As Long                                                        'Loop index

    nBase = z_ScMem                                                           'Remember z_ScMem so that we can restore its value on exit
    z_ScMem = zData(nTable)                                                   'Map zData() to the specified table

    If uMsg = ALL_MESSAGES Then                                               'If ALL_MESSAGES are being deleted from the table...
        zData(0) = 0                                                            'Zero the table entry count
    Else
        nCount = zData(0)                                                       'Get the table entry count

        For i = 1 To nCount                                                     'Loop through the table entries
            If zData(i) = uMsg Then                                               'If the message is found...
                zData(i) = 0                                                        'Null the msg value -- also frees the element for re-use
                GoTo Bail                                                           'Bail
            End If
        Next i                                                                  'Next message table entry

        zError "zDelMsg", "Message &H" & Hex$(uMsg) & " not found in table"
    End If

Bail:
    z_ScMem = nBase                                                           'Restore the value of z_ScMem

End Sub

'-SelfHook code------------------------------------------------------------------------------------
'-The following routines are exclusively for the shk_SetHook routines----------------------------

Private Function shk_SetHook(ByVal HookType As eHookType, _
                             Optional ByVal bGlobal As Boolean, _
                             Optional ByVal When As eMsgWhen = MSG_BEFORE, _
                             Optional ByVal lParamUser As Long = 0, _
                             Optional ByVal nOrdinal As Long = 1, _
                             Optional ByVal oCallback As Object = Nothing, _
                             Optional ByVal bIdeSafety As Boolean = True, _
                             Optional ByVal bUnicode As Boolean = False) As Boolean 'Setting specified hook

'*************************************************************************************************
'* HookType - One of the eHookType enumerators
'* bGlobal - If False, then hook applies to app's thread else it applies Globally (only supported by WH_KEYBOARD_LL & WH_MOUSE_LL)
'* When - either MSG_AFTER, MSG_BEFORE or MSG_BEFORE_AFTER
'* lParamUser - Optional, user-defined callback parameter
'* nOrdinal   - Optional, ordinal index of the callback procedure. 1 = last private method, 2 = second last private method, etc.
'* oCallback  - Optional, the object that will receive the callback. If undefined, callbacks are sent to this object's instance
'* bIdeSafety - Optional, enable/disable IDE safety measures. NB: you should really only disable IDE safety in a UserControl for design-time subclassing
'* bUnicode - Optional, if True, Unicode API calls will be made to the window vs ANSI calls
'*************************************************************************************************
' Hook procedure must be declared identical to the one near the end of this class (Sample at Ordinal #2)
' Subclassing procedure must be declared identical to the one at the end of this class (Sample at Ordinal #1)

' \\LaVolpe - The ASM for this procedure rewritten to mirror Paul Caton's SelfSub ASM
'       Therefore, it appears to be crash proof and allows a choice of whether you want
'       hook messages before and/or after the VB gets the message

Dim z_Sc() As Long                          'Thunk machine-code initialised here
Const MEM_LEN      As Long = 4 + 4 * 62     'Thunk length in bytes (last # must be = max zSc() array item)

Const PAGE_RWX      As Long = &H40&         'Allocate executable memory
Const MEM_COMMIT    As Long = &H1000&       'Commit allocated memory
Const MEM_RELEASE   As Long = &H8000&       'Release allocated memory flag
Const IDX_HOOKPROC  As Long = 9             'Thunk data index of the previous hook proc
Const IDX_EBMODE    As Long = 3             'Thunk data index of the EbMode function address
Const IDX_CNH       As Long = 4             'Thunk data index of the CallNextHook function address
Const IDX_UNW       As Long = 5             'Thunk data index of the UnhookWindowsEx function address
Const IDX_FREE      As Long = 6             'Thunk data index of the VirtualFree function address
Const IDX_BADPTR    As Long = 7             'Thunk data index of the IsBadCodePtr function address
Const IDX_OWNER     As Long = 8             'Thunk data index of the Owner object's vTable address
Const IDX_CALLBACK  As Long = 10            'Thunk data index of the callback method address
Const IDX_BTABLE    As Long = 11            'Thunk data index of the Before flag
Const IDX_ATABLE    As Long = 12            'Thunk data index of the After flag
Const IDX_EBX       As Long = 16            'Thunk code patch index of the thunk data
Const PROC_OFF      As Long = &H38          'Thunk offset to the HookProc execution address
Const SUB_NAME      As String = "shk_SetHook" 'This routine's name
Dim nAddr         As Long
Dim nID           As Long
Dim nMyID         As Long

    If oCallback Is Nothing Then Set oCallback = Me 'If the user hasn't specified the callback owner

    nAddr = zAddressOf(oCallback, nOrdinal)         'Get the address of the specified ordinal method
    If nAddr = 0 Then                               'Ensure that we've found the ordinal method
        zError SUB_NAME, "Callback method not found"
        Exit Function
    End If

    If Not bGlobal Then nID = App.ThreadID           ' thread ID to be used if not global hook

    z_ScMem = VirtualAlloc(0, MEM_LEN, MEM_COMMIT, PAGE_RWX)    'Allocate executable memory

    If z_ScMem <> 0 Then                                        'Ensure the allocation succeeded

        If z_hkFunk Is Nothing Then Set z_hkFunk = New Collection   'If this is the first time through, do the one-time initialization
        On Error GoTo CatchDoubleSub                                'Catch double subclassing
        z_hkFunk.Add z_ScMem, "h" & HookType                      'Add the hWnd/thunk-address to the collection
        On Error GoTo 0

        ReDim z_Sc(0 To (MEM_LEN - 4) \ 4)

        '\\LaVolep = complete rewritten hooking procedure
        z_Sc(14) = &HD231C031: z_Sc(15) = &HBBE58960: z_Sc(16) = &H12345678: z_Sc(17) = &HF63103FF: z_Sc(18) = &H750C4339: z_Sc(19) = &H73394A2A: z_Sc(20) = &HE80A742C: z_Sc(21) = &H7A&: z_Sc(22) = &H75147539: z_Sc(23) = &H2AE814: z_Sc(24) = &H73390000: z_Sc(25) = &H310A7430: z_Sc(26) = &H307B8BD2: z_Sc(27) = &H61E8&: z_Sc(28) = &H610BFF00: z_Sc(29) = &HFF0010C2: z_Sc(30) = &H13D0C53: z_Sc(31) = &H74000000: z_Sc(32) = &H74C085CC: z_Sc(33) = &H2E827: z_Sc(34) = &HE5EB0000: z_Sc(35) = &HFF2C75FF: z_Sc(36) = &H75FF2875: z_Sc(37) = &H2473FF24: z_Sc(38) = &H891053FF: z_Sc(39) = &H3B811C45: z_Sc(40) = &H1&: z_Sc(41) = &H73395575: z_Sc(42) = &H58507404: z_Sc(43) = &HFF2473FF: z_Sc(44) = &H5D891453: z_Sc(45) = &H2C758930:
        z_Sc(46) = &H2845C7: z_Sc(47) = &H8B000080: z_Sc(48) = &H5D892045: z_Sc(49) = &H24458914: z_Sc(50) = &H4C48161: z_Sc(51) = &HFF000000: z_Sc(52) = &HFF521862: z_Sc(53) = &H53FF2873: z_Sc(54) = &H1F755A1C: z_Sc(55) = &H8D34438D: z_Sc(56) = &H8D50144D: z_Sc(57) = &H73FF1C45: z_Sc(58) = &H2C75FF08: z_Sc(59) = &HFF2875FF: z_Sc(60) = &H51502475: z_Sc(61) = &H2073FF52: z_Sc(62) = &HC32853FF

        z_Sc(IDX_EBX) = z_ScMem                         'Patch the thunk data address
        z_Sc(IDX_INDEX) = HookType                       'Store the hook type in the thunk data
        z_Sc(IDX_OWNER) = ObjPtr(oCallback)             'Store the callback owner's object address in the thunk data
        z_Sc(IDX_CALLBACK) = nAddr                      'Store the callback address in the thunk data
        z_Sc(IDX_PARM_USER) = lParamUser                'Store the lParamUser callback parameter in the thunk data
        ' \\LaVolpe - validate unicode request & cache unicode usage
        If bUnicode Then bUnicode = (IsWindowUnicode(GetDesktopWindow) <> 0&)

        ' \\LaVolpe - added extra parameter "bUnicode" to the zFnAddr calls
        z_Sc(IDX_FREE) = zFnAddr("kernel32", "VirtualFree", bUnicode)       'Store the VirtualFree function address in the thunk data
        z_Sc(IDX_BADPTR) = zFnAddr("kernel32", "IsBadCodePtr", bUnicode)    'Store the IsBadCodePtr function address in the thunk data
        z_Sc(IDX_CNH) = zFnAddr("user32", "CallNextHookEx", bUnicode)       'Store CallWindowProc function address in the thunk data
        z_Sc(IDX_UNW) = zFnAddr("user32", "UnhookWindowsHookEx", bUnicode)  'Store the SetWindowLong function address in the thunk data

        Debug.Assert zInIDE
        If bIdeSafety = True And z_IDEflag = 1 Then                             'If the user wants IDE protection
            z_Sc(IDX_EBMODE) = zFnAddr("vba6", "EbMode", bUnicode)            'Store the EbMode function address in the thunk data
        End If

        If (When And MSG_BEFORE) = MSG_BEFORE Then z_Sc(IDX_BTABLE) = 1     ' non-zero flag if Before messages desired
        If (When And MSG_AFTER) = MSG_AFTER Then z_Sc(IDX_ATABLE) = 1       ' non-zero flag if After messages desired

        RtlMoveMemory z_ScMem, VarPtr(z_Sc(0)), MEM_LEN                     'Copy the thunk code/data to the allocated memory
        If bUnicode Then
            nAddr = SetWindowsHookExW(HookType, z_ScMem + PROC_OFF, App.hInstance, nID) 'Set the new WndProc, return the address of the original WndProc
        Else
            nAddr = SetWindowsHookExA(HookType, z_ScMem + PROC_OFF, App.hInstance, nID) 'Set the new WndProc, return the address of the original WndProc
        End If
        If nAddr = 0 Then                                                   'Ensure the new WndProc was set correctly
            zError SUB_NAME, "SetWindowLong failed, error #" & Err.LastDllError
            GoTo ReleaseMemory
        End If
        RtlMoveMemory z_ScMem + IDX_HOOKPROC * 4, VarPtr(nAddr), 4&          'Store the callback address

        shk_SetHook = True                                                  'Indicate success
    Else
        zError SUB_NAME, "VirtualAlloc failed, error: " & Err.LastDllError
    End If

Exit Function                                                             'Exit ssc_Subclass

CatchDoubleSub:
    zError SUB_NAME, "Window handle is already subclassed"

ReleaseMemory:
    VirtualFree z_ScMem, 0, MEM_RELEASE                                       'ssc_Subclass has failed after memory allocation, so release the memory

End Function

Private Function shk_UnHook(HookType As eHookType) As Boolean

' can be made public. Releases a specific hook
' can be removed and zUnThunk can be called directly

    zUnThunk HookType, HookThunk

End Function

Private Sub shk_TerminateHooks()

' can be made public. Releases all hooks
' can be removed and zTerminateThunks can be called directly

    zTerminateThunks HookThunk

End Sub

'-SelfCallback code------------------------------------------------------------------------------------
'-The following routines are exclusively for the scb_SetCallbackAddr routines----------------------------

Private Function scb_SetCallbackAddr(ByVal nParamCount As Long, _
                                     Optional ByVal nOrdinal As Long = 1, _
                                     Optional ByVal oCallback As Object = Nothing, _
                                     Optional ByVal bIdeSafety As Boolean = True) As Long   'Return the address of the specified callback thunk

'*************************************************************************************************
'* nParamCount  - The number of parameters that will callback
'* nOrdinal     - Callback ordinal number, the final private method is ordinal 1, the second last is ordinal 2, etc...
'* oCallback    - Optional, the object that will receive the callback. If undefined, callbacks are sent to this object's instance
'* bIdeSafety   - Optional, set to false to disable IDE protection.
'*************************************************************************************************
' Callback procedure must return a Long even if, per MSDN, the callback procedure is a Sub vs Function
' The number of parameters are dependent on the individual callback procedures

Const MEM_LEN     As Long = IDX_CALLBACKORDINAL * 4 + 4     'Memory bytes required for the callback thunk
Const PAGE_RWX    As Long = &H40&                           'Allocate executable memory
Const MEM_COMMIT  As Long = &H1000&                         'Commit allocated memory
Const SUB_NAME      As String = "scb_SetCallbackAddr"       'This routine's name
Const INDX_OWNER    As Long = 0
Const INDX_CALLBACK As Long = 1
Const INDX_EBMODE   As Long = 2
Const INDX_BADPTR   As Long = 3
Const INDX_EBX      As Long = 5
Const INDX_PARAMS   As Long = 12
Const INDX_PARAMLEN As Long = 17

Dim z_Cb()    As Long    'Callback thunk array
Dim nCallback As Long

    If z_cbFunk Is Nothing Then
        Set z_cbFunk = New Collection           'If this is the first time through, do the one-time initialization
    Else
        On Error Resume Next                    'Catch already initialized?
            z_ScMem = z_cbFunk.Item("h" & nOrdinal) 'Test it
            If Err = 0 Then
                scb_SetCallbackAddr = z_ScMem + 16  'we had this one, just reference it
                Exit Function
            End If
        On Error GoTo 0
    End If

    If nParamCount < 0 Then                     ' validate parameters
        zError SUB_NAME, "Invalid Parameter count"
        Exit Function
    End If

    If oCallback Is Nothing Then Set oCallback = Me     'If the user hasn't specified the callback owner
    nCallback = zAddressOf(oCallback, nOrdinal)         'Get the callback address of the specified ordinal
    If nCallback = 0 Then
        zError SUB_NAME, "Callback address not found."
        Exit Function
    End If
    z_ScMem = VirtualAlloc(0, MEM_LEN, MEM_COMMIT, PAGE_RWX) 'Allocate executable memory

    If z_ScMem = 0& Then
        zError SUB_NAME, "VirtualAlloc failed, error: " & Err.LastDllError  ' oops
        Exit Function
    End If
    z_cbFunk.Add z_ScMem, "h" & nOrdinal                  'Add the callback/thunk-address to the collection

    ReDim z_Cb(0 To IDX_CALLBACKORDINAL) As Long          'Allocate for the machine-code array

    ' Create machine-code array
    z_Cb(4) = &HBB60E089: z_Cb(6) = &H73FFC589: z_Cb(7) = &HC53FF04: z_Cb(8) = &H7B831F75: z_Cb(9) = &H20750008: z_Cb(10) = &HE883E889: z_Cb(11) = &HB9905004: z_Cb(13) = &H74FF06E3: z_Cb(14) = &HFAE2008D: z_Cb(15) = &H53FF33FF: z_Cb(16) = &HC2906104: z_Cb(18) = &H830853FF: z_Cb(19) = &HD87401F8: z_Cb(20) = &H4589C031: z_Cb(21) = &HEAEBFC

    z_Cb(INDX_BADPTR) = zFnAddr("kernel32", "IsBadCodePtr", False)
    z_Cb(INDX_OWNER) = ObjPtr(oCallback)                  'Set the Owner
    z_Cb(INDX_CALLBACK) = nCallback                       'Set the callback address
    z_Cb(IDX_CALLBACKORDINAL) = nOrdinal                  'Cache ordinal used for zTerminateThunks

    Debug.Assert zInIDE
    If bIdeSafety = True And z_IDEflag = 1 Then             'If the user wants IDE protection
        z_Cb(INDX_EBMODE) = zFnAddr("vba6", "EbMode", False)  'EbMode Address
    End If

    z_Cb(INDX_PARAMS) = nParamCount                         'Set the parameter count
    z_Cb(INDX_PARAMLEN) = nParamCount * 4                   'Set the number of stck bytes to release on thunk return

    '\\LaVolpe - redirect address to proper location in virtual memory. Was: z_Cb(INDX_EBX) = VarPtr(z_Cb(INDX_OWNER))
    z_Cb(INDX_EBX) = z_ScMem                                'Set the data address relative to virtual memory pointer

    RtlMoveMemory z_ScMem, VarPtr(z_Cb(INDX_OWNER)), MEM_LEN 'Copy thunk code to executable memory
    scb_SetCallbackAddr = z_ScMem + 16                       'Thunk code start address

End Function

Private Sub scb_ReleaseCallback(ByVal nOrdinal As Long)

' can be made public. Releases a specific callback
' can be removed and zUnThunk can be called directly

    zUnThunk nOrdinal, CallbackThunk

End Sub

Private Sub scb_TerminateCallbacks()

' can be made public. Releases all callbacks
' can be removed and zTerminateThunks can be called directly

    zTerminateThunks CallbackThunk

End Sub

'========================================================================
' COMMON USE ROUTINES
'-The following routines are used for each of the three types of thunks
'========================================================================

'Map zData() to the thunk address for the specified window handle

Private Function zMap_VFunction(ByVal vFuncTarget As Long, vType As eThunkType) As Long

'\\LaVolpe - Redone to be shared/used by Hook and Subclass routines

' vFuncTarget is one of the following, depending on vType
'   - Subclassing:  the hWnd of the window subclassed
'   - Hooking:      the hook type created
'   - Callbacks:    the ordinal of the callback

Dim thunkCol As Collection

    If vType = CallbackThunk Then
        Set thunkCol = z_cbFunk
    ElseIf vType = HookThunk Then
        Set thunkCol = z_hkFunk
    ElseIf vType = SubclassThunk Then
        Set thunkCol = z_scFunk
    Else
        zError "zMap_Vfunction", "Invalid thunk type passed"
        Exit Function
    End If

    If thunkCol Is Nothing Then
        zError "zMap_VFunction", "Thunk hasn't been initialized"
    Else
        On Error GoTo Catch
        z_ScMem = thunkCol("h" & vFuncTarget)                    'Get the thunk address
        zMap_VFunction = z_ScMem
    End If

Exit Function                                               'Exit returning the thunk address

Catch:
    zError "zMap_VFunction", "Thunk type for ID of " & vFuncTarget & " does not exist"

End Function

'Error handler

Private Sub zError(ByVal sRoutine As String, ByVal sMsg As String)

' \\LaVolpe -  Note. These two lines can be rem'd out if you so desire. But don't remove the routine

    'App.LogEvent TypeName(Me) & "." & sRoutine & ": " & sMsg, vbLogEventTypeError
    'MsgBox sMsg & ".", vbExclamation + vbApplicationModal, "Error in " & TypeName(Me) & "." & sRoutine

End Sub

'Return the address of the specified DLL/procedure

Private Function zFnAddr(ByVal sDLL As String, ByVal sProc As String, ByVal asUnicode As Boolean) As Long

' \\LaVolpe - Use ANSI calls for non-unicode usage, else use WideChar calls

    If asUnicode Then
        zFnAddr = GetProcAddress(GetModuleHandleW(StrPtr(sDLL)), sProc)         'Get the specified procedure address
    Else
        zFnAddr = GetProcAddress(GetModuleHandleA(sDLL), sProc)                 'Get the specified procedure address
    End If
    Debug.Assert zFnAddr                                                      'In the IDE, validate that the procedure address was located
    ' ^^ FYI VB5 users. Search for zFnAddr("vba6", "EbMode") and replace with zFnAddr("vba5", "EbMode")

End Function

'Return the address of the specified ordinal method on the oCallback object, 1 = last private method, 2 = second last private method, etc

Private Function zAddressOf(ByVal oCallback As Object, ByVal nOrdinal As Long) As Long

' Note: used both in subclassing and hooking routines

Dim bSub  As Byte                                                         'Value we expect to find pointed at by a vTable method entry
Dim bVal  As Byte
Dim nAddr As Long                                                         'Address of the vTable
Dim i     As Long                                                         'Loop index
Dim J     As Long                                                         'Loop limit

    RtlMoveMemory VarPtr(nAddr), ObjPtr(oCallback), 4                         'Get the address of the callback object's instance
    If Not zProbe(nAddr + &H1C, i, bSub) Then                                 'Probe for a Class method
        If Not zProbe(nAddr + &H6F8, i, bSub) Then                              'Probe for a Form method
            ' \\LaVolpe - Added propertypage offset
            If Not zProbe(nAddr + &H710, i, bSub) Then                            'Probe for a PropertyPage method
                If Not zProbe(nAddr + &H7A4, i, bSub) Then                          'Probe for a UserControl method
                    Exit Function                                                   'Bail...
                End If
            End If
        End If
    End If

    i = i + 4                                                                 'Bump to the next entry
    J = i + 1024                                                              'Set a reasonable limit, scan 256 vTable entries
    Do While i < J
        RtlMoveMemory VarPtr(nAddr), i, 4                                       'Get the address stored in this vTable entry

        If IsBadCodePtr(nAddr) Then                                             'Is the entry an invalid code address?
            RtlMoveMemory VarPtr(zAddressOf), i - (nOrdinal * 4), 4               'Return the specified vTable entry address
            Exit Do                                                               'Bad method signature, quit loop
        End If

        RtlMoveMemory VarPtr(bVal), nAddr, 1                                    'Get the byte pointed to by the vTable entry
        If bVal <> bSub Then                                                    'If the byte doesn't match the expected value...
            RtlMoveMemory VarPtr(zAddressOf), i - (nOrdinal * 4), 4               'Return the specified vTable entry address
            Exit Do                                                               'Bad method signature, quit loop
        End If

        i = i + 4                                                               'Next vTable entry
    Loop

End Function

'Probe at the specified start address for a method signature

Private Function zProbe(ByVal nStart As Long, ByRef nMethod As Long, ByRef bSub As Byte) As Boolean

Dim bVal    As Byte
Dim nAddr   As Long
Dim nLimit  As Long
Dim nEntry  As Long

    nAddr = nStart                                                            'Start address
    nLimit = nAddr + 32                                                       'Probe eight entries
    Do While nAddr < nLimit                                                   'While we've not reached our probe depth
        RtlMoveMemory VarPtr(nEntry), nAddr, 4                                  'Get the vTable entry

        If nEntry <> 0 Then                                                     'If not an implemented interface
            RtlMoveMemory VarPtr(bVal), nEntry, 1                                 'Get the value pointed at by the vTable entry
            If bVal = &H33 Or bVal = &HE9 Then                                    'Check for a native or pcode method signature
                nMethod = nAddr                                                     'Store the vTable entry
                bSub = bVal                                                         'Store the found method signature
                zProbe = True                                                       'Indicate success
                Exit Do                                                             'Return
            End If
        End If

        nAddr = nAddr + 4                                                       'Next vTable entry
    Loop

End Function

Private Function zInIDE() As Long

    z_IDEflag = 1
    zInIDE = z_IDEflag

End Function

Private Property Get zData(ByVal nIndex As Long) As Long

    RtlMoveMemory VarPtr(zData), z_ScMem + (nIndex * 4), 4

End Property

Private Property Let zData(ByVal nIndex As Long, ByVal nValue As Long)

    RtlMoveMemory z_ScMem + (nIndex * 4), VarPtr(nValue), 4

End Property

Private Sub zUnThunk(ByVal thunkID As Long, ByVal vType As eThunkType)

' Releases a specific subclass, hook or callback
' thunkID depends on vType:
'   - Subclassing:  the hWnd of the window subclassed
'   - Hooking:      the hook type created
'   - Callbacks:    the ordinal of the callback

Const IDX_SHUTDOWN  As Long = 1
Const MEM_RELEASE As Long = &H8000&                                'Release allocated memory flag

    If zMap_VFunction(thunkID, vType) Then
        Select Case vType
        Case SubclassThunk
            If IsBadCodePtr(z_ScMem) = 0 Then       'Ensure that the thunk hasn't already released its memory
                zData(IDX_SHUTDOWN) = 1             'Set the shutdown indicator
                zDelMsg ALL_MESSAGES, IDX_BTABLE    'Delete all before messages
                zDelMsg ALL_MESSAGES, IDX_ATABLE    'Delete all after messages
                '\\LaVolpe - Force thunks to replace original window procedure handle. Without this, app can crash when a window is subclassed multiple times simultaneously
                If zData(IDX_UNICODE) Then          'Force window procedure handle to be replaced
                    SendMessageW thunkID, 0&, 0&, ByVal 0&
                Else
                    SendMessageA thunkID, 0&, 0&, ByVal 0&
                End If
            End If
            z_scFunk.Remove "h" & thunkID           'Remove the specified thunk from the collection
        Case HookThunk
            If IsBadCodePtr(z_ScMem) = 0 Then       'Ensure that the thunk hasn't already released its memory
                zData(IDX_SHUTDOWN) = 1             'Set the shutdown indicator
                zData(IDX_ATABLE) = 0               ' want no more After messages
                zData(IDX_BTABLE) = 0               ' want no more Before messages
            End If
            z_hkFunk.Remove "h" & thunkID           'Remove the specified thunk from the collection
        Case CallbackThunk
            If IsBadCodePtr(z_ScMem) = 0 Then       'Ensure that the thunk hasn't already released its memory
                VirtualFree z_ScMem, 0, MEM_RELEASE 'Release allocated memory
            End If
            z_cbFunk.Remove "h" & thunkID           'Remove the specified thunk from the collection
        End Select
    End If

End Sub

Private Sub zTerminateThunks(ByVal vType As eThunkType)

' Removes all thunks of a specific type: subclassing, hooking or callbacks

Dim i As Long
Dim thunkCol As Collection

    Select Case vType
    Case SubclassThunk
        Set thunkCol = z_scFunk
    Case HookThunk
        Set thunkCol = z_hkFunk
    Case CallbackThunk
        Set thunkCol = z_cbFunk
    Case Else
        Exit Sub
    End Select

    If Not (thunkCol Is Nothing) Then                 'Ensure that hooking has been started
        With thunkCol
            For i = .Count To 1 Step -1                   'Loop through the collection of hook types in reverse order
                z_ScMem = .Item(i)                          'Get the thunk address
                If IsBadCodePtr(z_ScMem) = 0 Then           'Ensure that the thunk hasn't already released its memory
                    Select Case vType
                    Case SubclassThunk
                        zUnThunk zData(IDX_INDEX), SubclassThunk     'Unsubclass
                    Case HookThunk
                        zUnThunk zData(IDX_INDEX), HookThunk             'Unhook
                    Case CallbackThunk
                        zUnThunk zData(IDX_CALLBACKORDINAL), CallbackThunk ' release callback
                    End Select
                End If
            Next i                                        'Next member of the collection
        End With
        Set thunkCol = Nothing                         'Destroy the hook/thunk-address collection
    End If

End Sub

' ordinal #3 timer callback function

Private Function myTimerProc(ByVal hWnd As Long, _
                             ByVal tMsg As Long, _
                             ByVal TimerID As Long, _
                             ByVal tickCount As Long) As Long
                             
    On Error Resume Next
                             
    If TimerID = 1 Then
        KillTimer lhWnd, 1 'Destroy the timer of ID 1 first
        Call HideDropDown 'Hide our list
        scb_ReleaseCallback 3 'Release callback
    'ElseIf TimerID = 2 Then
    '    KillTimer lhWnd, 2 'Destroy the timer of ID 2 first
    '    bHookActivated = shk_SetHook(eHookType.WH_MOUSE_LL, _
    '    True, eMsgWhen.MSG_BEFORE, , 2) 'Set global hook on Mouse events
    '    scb_ReleaseCallback 3 'Release callback
    ElseIf TimerID = 3 Then
        If bHookActivated = False Then
            If IsonList = False Then
                KillTimer lhWnd, 3
                bHookActivated = shk_SetHook(eHookType.WH_MOUSE_LL, _
                True, eMsgWhen.MSG_BEFORE, , 2) 'Set global hook on Mouse events
                bHookTmrActivated = False
                scb_ReleaseCallback 3 'Release callback
            End If
        End If
        DoEvents
    End If
    
    If Err Then Err.Clear
    
End Function

' ordinal #2 ' Example of a hook procedure used with shk_SetHook

Private Sub myHookProc(ByVal bBefore As Boolean, _
                       ByRef bHandled As Boolean, _
                       ByRef lReturn As Long, _
                       ByVal nCode As Long, _
                       ByVal wParam As Long, _
                       ByVal lParam As Long, _
                       ByVal lHookType As eHookType, _
                       ByRef lParamUser As Long)

'*************************************************************************************************
' http://msdn2.microsoft.com/en-us/library/ms644990.aspx
'* bBefore    - Indicates whether the callback is before or after the next HookProc. Usually
'*              you will know unless the callback for the Msg is specified as
'*              MSG_BEFORE_AFTER (both before and after the next HookProc).
'* bHandled   - In a before next hook in chain callback, setting bHandled to True will prevent the
'*              message being passed to the  next hook in chain. Has no effect for After messages
'* lReturn    - Return value. Set as per the MSDN documentation for the hook type used
'* nCode      - A code the hook procedure uses to determine how to process the message
'* wParam     - Message related data, hook type specific
'* lParam     - Message related data, hook type specific
'* lParamUser - User-defined callback parameter. Change vartype as needed (i.e., Object, UDT, etc)
'*************************************************************************************************

' note. All hook type procedures are identically declared like this one;
'   however, the meaning of nCode, wParam, lParam are specific to the type of hook

    If nCode = 0 Then
        If (wParam = WM_LBUTTONDOWN Or wParam = WM_RBUTTONDOWN) Then
            Dim lPressedhWnd As Long
            
            Dim mouseinfo As MSLLHOOKSTRUCT
            
            mouseinfo = xMSLLHOOKSTRUCT(lParam) 'Get the low-level mouse info at the point
            lPressedhWnd = WindowFromPoint(mouseinfo.pt.x, mouseinfo.pt.y)
            lPressedhWnd = WindowFromPoint(mouseinfo.pt.x, mouseinfo.pt.y)
            
            'Dim mouseinfo As OUSEHOOKSTRUCT
            
            'mouseinfo = xMOUSEHOOKSTRUCT(lParam) 'Get the mouse info at the point
            'lPressedhWnd = mouseinfo.hwnd 'Get the hwnd
            'lPressedhWnd = WindowFromPoint(mouseinfo.pt.X, mouseinfo.pt.Y)
            
            'If the mouse point does not belong to our boundaries
            If (lPressedhWnd <> lhWnd And _
            lPressedhWnd <> lhWndCombo And _
            lPressedhWnd <> lhWndEditBox And _
            lPressedhWnd <> lhWndListBox) Then
                'If Not (cmbComboCheckBox Is ActiveControl) Then _
                'HideDropDown
                HideDropDown 'Hide our list
            End If
         End If
    End If
    
End Sub

'- ordinal #1, example of a subclassing procedure used with ssc_Subclass

Private Sub myWndProc(ByVal bBefore As Boolean, _
                      ByRef bHandled As Boolean, _
                      ByRef lReturn As Long, _
                      ByVal lng_hWnd As Long, _
                      ByVal uMsg As Long, _
                      ByVal wParam As Long, _
                      ByVal lParam As Long, _
                      ByRef lParamUser As Long)

'*************************************************************************************************
'* bBefore    - Indicates whether the callback is before or after the original WndProc. Usually
'*              you will know unless the callback for the uMsg value is specified as
'*              MSG_BEFORE_AFTER (both before and after the original WndProc).
'* bHandled   - In a before original WndProc callback, setting bHandled to True will prevent the
'*              message being passed to the original WndProc. Has no effect for After messages
'* lReturn    - WndProc return value. Set as per the MSDN documentation for the message value,
'*              and/or, in an after the original WndProc callback, act on the return value as set
'*              by the original WndProc.
'* lng_hWnd   - Window handle.
'* uMsg       - Message value.
'* wParam     - Message related data.
'* lParam     - Message related data.
'* lParamUser - User-defined callback parameter. Change vartype as needed (i.e., Object, UDT, etc)
'*************************************************************************************************

    Select Case uMsg
        Case WM_MOUSEMOVE
            Select Case lng_hWnd
                Case lhWndListBox
                    If bHookActivated Then
                        'If bHookTmrActivated Then _
                        SetHook_TMR False
                        shk_UnHook (WH_MOUSE_LL) 'Unset global hook
                        bHookActivated = False
                        Call TrackMouseLeave(lhWndListBox)
                    Else
                        If bHookTmrActivated Then _
                        SetHook_TMR False
                        Call TrackMouseLeave(lhWndListBox)
                    End If
                Case lhWndCombo
                    If bVisibility Then
                        bHandled = True
                    Else
                        Call TrackMouseLeave(lhWndCombo)
                    End If
            End Select
        Case WM_MOUSELEAVE
            Select Case lng_hWnd
                Case lhWndListBox
                    If bHookActivated = False Then _
                    ExecuteHook_ASYNC 'Set global hook
                Case lhWndCombo
                    If bVisibility Then _
                    bHandled = True
            End Select
        Case WM_CTLCOLORLISTBOX 'The most important trick works here
        
            'We interact with the List portion of the standard ComboBox
            'as required
            
            'Reset the position of original List portion
            If (IsWindow(lParam)) Then _
            MoveWindow lParam, 0, 0, 0, 1, 1
        
            If bTrap = False Then
                If bVisibility = False Then
                    'Hide the original List portion
                    ShowWindow lParam, SW_HIDE
                    'Give drop-down button some room to interact if visual
                    'styles are not applied
                    If (GetWindowTheme(lhWndCombo) = 0) Then Sleep 150
        
                    DoEvents
                    ShowDropDown 'Show our list
                    bTrap = True
                   
                Else
                    'Here we should hide the standard list portion of the ComboBox
                    'before closing our list
                    ShowWindow lParam, SW_HIDE
                    'SendMessage lng_hWnd, CB_SHOWDROPDOWN, _
                    ByVal CLng(0), ByVal CLng(0)
                    
                    'When [OnListSearch] property is enabled, hide our list
                    'in asynchronous way, otherwise this procedure does not work as expected
                    If m_OnListSearch Then
                        If Not lstListCheckBox Is ActiveControl Then
                            bTemp = True
                            ExecuteHide_ASYNC
                        End If
                    'Else
                        'When [OnListSearch] property is NOT enabled,
                        'the LostFocus event of our list handes it,
                        'no need to handle it here
                    End If
                    
                    bTrap = True
                End If
            Else
                bTrap = False
            End If
        'Case WM_COMMAND
        '        If lParam = lhWndCombo Then        '
        '            Select Case ((wParam And &HFFFF0000) \ &H10000)
        '                Case CBN_DROPDOWN
        '                    Debug.Print "dropdown"
        '                Case CBN_CLOSEUP
        '                    Debug.Print "closeup"
        '            End Select
        '        End If
        Case WM_ACTIVATEAPP, WM_ACTIVATE
            If wParam = 0 Then Call HideDropDown(1)
        Case WM_MOVING, WM_SIZING, WM_NCLBUTTONDOWN
            HideDropDown
        Case WM_CUT, WM_PASTE
            If m_OnListSearch = False Then _
            bHandled = True
        Case WM_LBUTTONDBLCLK
            If m_OnListSearch Then _
            cmbComboCheckBox.Text = ""
        Case WM_RBUTTONDOWN
            'Select/unselect all items if applied
            If m_SelectAllonRC Then SelAllRC
        Case WM_LBUTTONDOWN
            If bEditBoxFocus = True Then
                'Focus on the list
                SetParent lng_hWnd, hWnd
                lstListCheckBox.Refresh
                lstListCheckBox.SetFocus
                SetParent lng_hWnd, GetDesktopWindow
                DoEvents
            End If
            
            'Get the item index
            Dim idx As Long
            idx = GetItemIndexByPoint(lng_hWnd)
           
            'Select/unselect item quickly and easily
            If (idx > -1 And lstListCheckBox.ListCount > 0) Then
                lstListCheckBox.ListIndex = idx
                bHandled = True
                lstListCheckBox.Selected(idx) = _
                IIf(lstListCheckBox.Selected(idx) = True, False, True)
                DoEvents
            End If
           
        Case WM_SYSCOMMAND
            'Select Case wParam
            Select Case (wParam And &HFFF0)
                Case 61488, 61472, 61728
                'Case SC_MAXIMIZE, SC_MINIMIZE, SC_RESTORE
                    HideDropDown
            End Select
        Case WM_NCHITTEST
            'If horizontal or vertical scroll bar (non-client) is hit
            Select Case lReturn
                Case HTHSCROLL, HTVSCROLL
                'If bHookTmrActivated Then Exit Sub
                shk_UnHook (WH_MOUSE_LL)
                bHookActivated = False
                SetHook_TMR
            End Select
            
        Case WM_MOUSEWHEEL
            'Prevent mousewheel outside the list to eliminate
            'some issues with global hook, when the horizontal
            'scrollbar is visible
            If IsonList = False Then _
            bHandled = True
    End Select

    ' *************************************************************
    ' C A U T I O N   C A U T I O N   C A U T I O N   C A U T I O N
    ' -------------------------------------------------------------
    ' DO NOT ADD ANY OTHER CODE BELOW THE "END SUB" STATEMENT BELOW
    '   add this warning banner to the last routine in your class
    ' *************************************************************

End Sub
