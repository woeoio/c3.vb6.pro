Attribute VB_Name = "ModuleMouseWheel"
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

Private Type POINTL
    X As Long
    Y As Long
End Type

Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hwnd As Long, xyPoint As POINTL) As Long

Private Const GWL_WNDPROC = -4
Private Const WM_MOUSEWHEEL = &H20A

Global lpPrevWndProcA As Long

Public sngX As Single, sngY As Single   '鼠标坐标
Public intShift As Integer              '鼠标按键
Public bWay As Boolean                  '鼠标方向
Public bMouseFlag As Boolean            '鼠标事件激活标志
Public Sub Hook(ByVal hwnd As Long)
    lpPrevWndProcA = SetWindowLong(hwnd, GWL_WNDPROC, AddressOf WindowProc)
End Sub

Public Sub UnHook(ByVal hwnd As Long)
    SetWindowLong hwnd, GWL_WNDPROC, lpPrevWndProcA
End Sub

Private Function WindowProc(ByVal hw As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim pt As POINTL
    Select Case uMsg
    Case WM_MOUSEWHEEL   '滚动
        Dim wzDelta, wKeys As Integer

        'wzDelta传递滚轮滚动的快慢，该值小于零表示滚轮向后滚动（朝用户方向），
        '大于零表示滚轮向前滚动（朝显示器方向）
        wzDelta = HIWORD(wParam)

        'wKeys指出是否有CTRL=8、SHIFT=4、鼠标键(左=2、中=16、右=2、附加)按下，允许复合
        wKeys = LOWORD(wParam)

        'pt鼠标的坐标
        pt.X = LOWORD(lParam)
        pt.Y = HIWORD(lParam)

        '--------------------------------------------------
        If wzDelta < 0 Then  '朝用户方向
            bWay = True
        Else                 '朝显示器方向
            bWay = False
        End If
        '--------------------------------------------------
        '将屏幕坐标转换为Form1.窗口坐标
        ScreenToClient hw, pt
        sngX = pt.X
        sngY = pt.Y
        intShift = wKeys

        bMouseFlag = True  '置滚动标志

    Case Else

        WindowProc = CallWindowProc(lpPrevWndProcA, hw, uMsg, wParam, lParam)

    End Select

End Function

Private Function HIWORD(LongIn As Long) As Integer
     HIWORD = (LongIn And &HFFFF0000) \ &H10000         '取出32位值的高16位
End Function
Private Function LOWORD(LongIn As Long) As Integer
     LOWORD = LongIn And &HFFFF&                        '取出32位值的低16位
End Function
