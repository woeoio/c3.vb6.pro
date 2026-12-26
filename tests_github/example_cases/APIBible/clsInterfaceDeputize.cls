VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInterfaceDeputize"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'------------------------------------------------------------------------
'取得操作系统版本
Private Declare Function GetVersionExA Lib "kernel32" (lpVersionInformation As OSVERSIONINFO) As Integer
Private Type OSVERSIONINFO
   dwOSVersionInfoSize As Long
   dwMajorVersion As Long
   dwMinorVersion As Long
   dwBuildNumber As Long
   dwPlatformId As Long
   szCSDVersion As String * 128
End Type

Private Const OS_VERSION95_TEXT = "Windows 95"
Private Const OS_VERSION98_TEXT = "Windows 98"
Private Const OS_VERSIONME_TEXT = "Windows Mellinnium"

Private Const OS_VERSIONNT35_TEXT = "Windows NT 3.51"
Private Const OS_VERSIONNT40_TEXT = "Windows NT 4.0"
Private Const OS_VERSION2000_TEXT = "Windows 2000"
Private Const OS_VERSIONXP_TEXT = "Windows XP"
Private Const OS_VERSION_UNKNOWN_TEXT = "未知"
'------------------------------------------------------------------------
'置顶
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Const SWP_NOSIZE = &H1
Private Const SWP_NOMOVE = &H2
'Private Const HWND_TOPMOST = -1
'Private Const HWND_NOTOPMOST = -2
Private Const SWP_NOACTIVATE = &H10
'窗体透明处理代码
'Private Declare Function SetLayeredWindowAttributes Lib "user32" (ByVal hwnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
'Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
'Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
'Private Const WS_OVERLAPPED = &H0&
'Private Const WS_EX_LAYERED = &H80000
'Private Const GWL_EXSTYLE = (-20)
'Private Const LWA_ALPHA = &H2
'Private Const LWA_COLORKEY = &H1
'
'
'Private Sub HScroll1_Scroll()
'    Dim rtn As Long
'
'    rtn = GetWindowLong(Me.hwnd, GWL_EXSTYLE)    '取的窗口原先的样式
'    rtn = rtn Or WS_EX_LAYERED     '使窗体添加上新的样式WS_EX_LAYERED
'    SetWindowLong Me.hwnd, GWL_EXSTYLE, rtn     '把新的样式赋给窗体
'    SetLayeredWindowAttributes Me.hwnd, 255, HScroll1.value, LWA_ALPHA
'        '把窗体设置成半透明样式,第二个参数表示透明程度
'        '取值范围0--255,为0时就是一个全透明的窗体了
'
'End Sub


'------------------------------------------------------------------------
'*************************************************************************
'**函 数 名：GetVersion
'**输    入：无
'**输    出：(String) - 系统版本
'**功能描述：系统版本
'**全局变量：
'**调用模块：
'**作    者：钱泊东
'**日    期：2003年05月12日
'**修 改 人：
'**日    期：
'**版    本：V1.0
'*************************************************************************
Public Function GetVersion() As String
   Dim osinfo As OSVERSIONINFO
   Dim retValue As Integer

   osinfo.dwOSVersionInfoSize = 148
   osinfo.szCSDVersion = Space$(128)
   retValue = GetVersionExA(osinfo)

   With osinfo
    Select Case .dwPlatformId
        Case 1
            Select Case .dwMinorVersion
                Case 0
                    GetVersion = OS_VERSION95_TEXT
                Case 10
                    GetVersion = OS_VERSION98_TEXT
                Case 90
                    GetVersion = OS_VERSIONME_TEXT
            End Select
        Case 2
            Select Case .dwMajorVersion
                Case 3
                    GetVersion = OS_VERSIONNT35_TEXT
                Case 4
                    GetVersion = OS_VERSIONNT40_TEXT
                Case 5
                    If .dwMinorVersion = 0 Then
                        GetVersion = OS_VERSION2000_TEXT
                    Else
                        GetVersion = OS_VERSIONXP_TEXT
                    End If
            End Select
         Case Else
               GetVersion = OS_VERSION_UNKNOWN_TEXT
    End Select
   End With
End Function
'窗口置顶
Public Function WindowsSetUp(hwnd As Long, TrueFalse As Boolean)
    SetWindowPos hwnd, CInt(Not TrueFalse) - 1, 0, 0, 0, 0, SWP_NOACTIVATE Or SWP_NOMOVE Or SWP_NOSIZE
End Function
''初始化界面
'Public Sub Initialize_GUI()
'
'End Sub
''销毁界面
'Private Sub Terminate_GUI()
'
'End Sub
