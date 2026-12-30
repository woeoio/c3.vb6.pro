Attribute VB_Name = "ModuleSysTray"
'****************************************************************************
'人人为我，我为人人
'枕善居收藏整理
'发布日期：2007/07/04
'描    述： 超强中文API函数浏览器 Ver 3.5.2
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************
Option Explicit
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (pDest As Any, pSource As Any, ByVal ByteLen As Long)
Public Const GWL_USERDATA = (-21&)
Public Const WM_USER = &H400&
Public Const TRAY_CALLBACK = (WM_USER + 101&)

Public PrevWndProc As Long

'------------------------------------------------------------
Public Function SubWndProc(ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'------------------------------------------------------------
' This is the control subclassed window proc.
'------------------------------------------------------------
    Dim SysTray As MySysTray                         ' SysTray class variable
    Dim ClassAddr As Long                           ' long pointer to class object
'------------------------------------------------------------
    Select Case Msg                                 ' Determine
    Case TRAY_CALLBACK                              ' Callback message received when user clicks on system tray...
        ' Retrieve long pointer to class object, this was saved in the _
          USERDATA of the window struct. after the user control was subclassed...
        ClassAddr = GetWindowLong(hwnd, GWL_USERDATA) ' get pointer to object
        CopyMemory SysTray, ClassAddr, 4            ' Copy an unreferenced pointer to object into variable
        
        SysTray.SendEvent lParam, wParam            ' Send windows message\user event to control
        
        CopyMemory SysTray, 0&, 4                   ' Nullify object pointer
    End Select
   
    ' Forward all messages to previous window procedure...(This must be done)
    SubWndProc = CallWindowProc(PrevWndProc, hwnd, Msg, wParam, lParam)
'------------------------------------------------------------
End Function
'------------------------------------------------------------

