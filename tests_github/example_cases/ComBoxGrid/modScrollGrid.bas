Attribute VB_Name = "modScrollGrid"
'****************************************************************************
'人人为我，我为人人
'枕善居汉化收藏整理
'发布日期：07/06/18   更新
'描    述：网格下拉框控件示例 (DGridCombo)
'网    站：http://www.Mndsoft.com/  (VB6源码博客)
'网    站：http://www.VbDnet.com/   (VB.NET源码博客,主要基于.NET2005)
'e-mail  ：Mndsoft@163.com
'e-mail  ：Mndsoft@126.com
'OICQ    ：88382850
'          如果您有新的好的代码别忘记给枕善居哦!
'****************************************************************************

Option Explicit

Public Type POINTL
    x As Long
    y As Long
End Type

Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, _
    ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, _
    ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" _
    (ByVal uAction As Long, ByVal uParam As Long, lpvParam As Any, ByVal fuWinIni As Long) As Long

Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, xyPoint As POINTL) As Long

Public Const GWL_WNDPROC = -4
Public Const SPI_GETWHEELSCROLLLINES = 104
Public Const WM_MOUSEWHEEL = &H20A
Public WHEEL_SCROLL_LINES As Long
Global lpPrevWndProc As Long
Public g_dgScrollGrid   As DataGrid
Dim lnghWnd As Long

Public Sub Hook(ByVal hWnd As Long)
    If lnghWnd <> 0 Then
        UnHook lnghWnd
    End If
    
    lnghWnd = hWnd
    
    lpPrevWndProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc)
    
    '获取"控制面板"中的滚动行数值
    Call SystemParametersInfo(SPI_GETWHEELSCROLLLINES, 0, WHEEL_SCROLL_LINES, 0)
    
    If g_dgScrollGrid Is Nothing Then
        WHEEL_SCROLL_LINES = 0
    Else
        If WHEEL_SCROLL_LINES > g_dgScrollGrid.VisibleRows Then
            WHEEL_SCROLL_LINES = g_dgScrollGrid.VisibleRows
        End If
    End If
End Sub

Public Sub UnHook(ByVal hWnd As Long)
  Dim lngReturnValue As Long
  lngReturnValue = SetWindowLong(hWnd, GWL_WNDPROC, lpPrevWndProc)
  lnghWnd = 0
End Sub

Function WindowProc(ByVal hw As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim pt As POINTL
    Dim wzDelta, wKeys As Integer
    
    Select Case uMsg
        Case WM_MOUSEWHEEL
        
            If g_dgScrollGrid Is Nothing Then
                WindowProc = CallWindowProc(lpPrevWndProc, hw, uMsg, wParam, lParam)
                Exit Function
            End If
            
            wzDelta = HIWORD(wParam)
            wKeys = LOWORD(wParam)
            pt.x = LOWORD(lParam)
            pt.y = HIWORD(lParam)
            
            '将屏幕坐标转换为Form1.窗口坐标
            ScreenToClient lnghWnd, pt
            
            With g_dgScrollGrid
                '判断坐标是否在Form1.grdDataGrid窗口内
                If pt.x > .Left / Screen.TwipsPerPixelX And _
                    pt.x < (.Left + .Width) / Screen.TwipsPerPixelX And _
                    pt.y > .Top / Screen.TwipsPerPixelY And _
                    pt.y < (.Top + .Height) / Screen.TwipsPerPixelY Then
        
                    '滚动明细数据库
                    If wKeys = 16 Then
                        '滚动键按下，水平滚动g_dgScrollGrid
                        If Sgn(wzDelta) = 1 Then
                            g_dgScrollGrid.Scroll -1, 0
                        Else
                            g_dgScrollGrid.Scroll 1, 0
                        End If
                    Else
                        '垂直滚动grdDataGrid
                        If Sgn(wzDelta) = 1 Then
                            g_dgScrollGrid.Scroll 0, 0 - WHEEL_SCROLL_LINES
                        Else
                            g_dgScrollGrid.Scroll 0, WHEEL_SCROLL_LINES
                        End If
                    End If
                End If
            End With
        Case Else
            WindowProc = CallWindowProc(lpPrevWndProc, hw, uMsg, wParam, lParam)
    End Select
End Function

Public Function HIWORD(LongIn As Long) As Integer
  ' 取出32位值的高16位
  HIWORD = (LongIn And &HFFFF0000) \ &H10000
End Function

Public Function LOWORD(LongIn As Long) As Integer
  ' 取出32位值的低16位
  LOWORD = LongIn And &HFFFF&
End Function

