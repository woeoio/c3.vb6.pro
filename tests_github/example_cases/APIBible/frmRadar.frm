VERSION 5.00
Begin VB.Form frmRadar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "雷达"
   ClientHeight    =   2745
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MousePointer    =   99  'Custom
   ScaleHeight     =   2745
   ScaleWidth      =   6360
   StartUpPosition =   3  '窗口缺省
   Begin API_Bible.MyButton mbnClose 
      Height          =   360
      Left            =   5070
      TabIndex        =   17
      Top             =   2205
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   635
      Icon            =   "frmRadar.frx":0000
      Style           =   8
      Caption         =   " 关闭 "
      iNonThemeStyle  =   0
      Tooltiptitle    =   ""
      ToolTipIcon     =   0
      ToolTipType     =   1
      ttForeColor     =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   0
      RoundedBordersByTheme=   0   'False
   End
   Begin VB.Frame Frame1 
      Caption         =   "探测结果"
      Height          =   2505
      Left            =   135
      TabIndex        =   3
      Top             =   90
      Width           =   4845
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   0
         Left            =   1170
         TabIndex        =   9
         Top             =   300
         Width           =   3410
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   1
         Left            =   1170
         TabIndex        =   8
         Top             =   645
         Width           =   3410
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   2
         Left            =   1170
         TabIndex        =   7
         Top             =   990
         Width           =   3410
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   3
         Left            =   1170
         TabIndex        =   6
         Top             =   1350
         Width           =   3410
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   4
         Left            =   1170
         TabIndex        =   5
         Top             =   1695
         Width           =   3410
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   270
         Index           =   5
         Left            =   1170
         TabIndex        =   4
         Top             =   2040
         Width           =   3410
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "句　　柄:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   0
         Left            =   225
         TabIndex        =   15
         Top             =   345
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "类　　名:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   1
         Left            =   225
         TabIndex        =   14
         Top             =   675
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "文　　本:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   2
         Left            =   225
         TabIndex        =   13
         Top             =   1020
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "父窗句柄:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   3
         Left            =   225
         TabIndex        =   12
         Top             =   1380
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "父窗类名:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   4
         Left            =   225
         TabIndex        =   11
         Top             =   1725
         Width           =   810
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "父窗标题:"
         ForeColor       =   &H00000000&
         Height          =   180
         Index           =   5
         Left            =   225
         TabIndex        =   10
         Top             =   2070
         Width           =   810
      End
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      DragIcon        =   "frmRadar.frx":001C
      Height          =   390
      Left            =   5145
      MouseIcon       =   "frmRadar.frx":016E
      MousePointer    =   99  'Custom
      OLEDragMode     =   1  'Automatic
      OLEDropMode     =   1  'Manual
      Picture         =   "frmRadar.frx":02C0
      ScaleHeight     =   390
      ScaleWidth      =   420
      TabIndex        =   2
      Top             =   720
      Visible         =   0   'False
      Width           =   420
   End
   Begin VB.CheckBox chkTop 
      Caption         =   "窗口置顶"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   5085
      MaskColor       =   &H00FF00FF&
      TabIndex        =   1
      Top             =   1365
      Width           =   1020
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   510
      Left            =   5085
      ScaleHeight     =   450
      ScaleWidth      =   495
      TabIndex        =   0
      Top             =   675
      Width           =   555
   End
   Begin VB.Label Label2 
      Caption         =   "拖拽图标到目标位置:"
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   5055
      TabIndex        =   16
      Top             =   180
      Width           =   1095
   End
End
Attribute VB_Name = "frmRadar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function GetParent Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hwnd As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function SetWindowText Lib "user32" Alias "SetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String) As Long
Private Declare Function SetSystemCursor Lib "user32" (ByVal hcur As Long, ByVal ID As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Declare Function GetCursor Lib "user32" () As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function DrawEdge Lib "user32" (ByVal hDC As Long, qrc As RECT, ByVal edge As Long, ByVal grfFlags As Long) As Long
Private Declare Function SetCapture Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetCapture Lib "user32" () As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex&) As Long
Private Declare Function GetWindowDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function GetStockObject Lib "gdi32" (ByVal nIndex&) As Long
Private Declare Function CreatePen Lib "gdi32" (ByVal nPenStyle&, ByVal nWidth&, ByVal crColor&) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject&) As Long
Private Declare Function SetROP2 Lib "gdi32" (ByVal hDC As Long, ByVal nDrawMode As Long) As Long
Private Declare Function Rectangle Lib "gdi32" (ByVal hDC&, ByVal X1&, ByVal Y1&, ByVal X2&, ByVal Y2&) As Long
Private Declare Sub InvalidateRect Lib "user32" (ByVal hwnd As Long, lpRect As Any, ByVal bErase As Long)
  
Private Declare Function SaveDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function RestoreDC Lib "gdi32" (ByVal hDC As Long, ByVal nSavedDC As Long) As Long
  
Private Const SM_CXBORDER = 5
Private Const NULL_BRUSH = 5
Private Const R2_NOT = 6
Private Const PS_INSIDEFRAME = 6
Private Const IDC_CROSS = 32515&

' 窗口置于顶层参数
Private Const SWP_NOMOVE& = &H2
Private Const SWP_NOSIZE& = &H1
Private Const SW_SCROLLCHILDREN = &H1

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private gStop As Boolean
Private Const OCR_NORMAL = 32512

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Dim mousePT As POINTAPI
Dim prevWindow As Long
Dim Curwindow As Long
Dim X As Long
Dim Y As Long
Dim TempStr As String
Dim Subtemp As String
Dim retValue As Long
Dim parentWnd As Long
Dim strTxt1 As String, strTxt2 As String, strTxt3 As String, strX As String * 255, strY As String * 255


Private Sub HighlightWindow(pl_hWnd As Long)

    '高亮窗口
    Dim ll_hDC          As Long
    Dim ll_Pen          As Long
    Dim ll_OldPen       As Long
    Dim ll_OldBrush     As Long
    Dim lu_RECT         As RECT
        
    '给出窗口矩形
    GetWindowRect pl_hWnd, lu_RECT
    '给出窗口的设备名 DC
    ll_hDC = GetWindowDC(pl_hWnd)
    
    SetROP2 ll_hDC, R2_NOT '设置DC的颜色，备以后移去时使用
                            
    '建立画笔
    ll_Pen = CreatePen(PS_INSIDEFRAME, 3 * GetSystemMetrics(SM_CXBORDER), RGB(0, 0, 0))
   
    '开始增亮窗口边框
    Call SaveDC(ll_hDC)                                     '保存画笔和刷子
    Call SelectObject(ll_hDC, ll_Pen)                       '设置新笔
    Call SelectObject(ll_hDC, GetStockObject(NULL_BRUSH))   '设备空刷子，背景不能修改
    
    '画窗口边框
    Rectangle ll_hDC, 0, 0, lu_RECT.Right - lu_RECT.Left, lu_RECT.Bottom - lu_RECT.Top
    
    '恢复DC设备
    Call RestoreDC(ll_hDC, -1)  '-1时恢复以前的内容
   
    '释放
    ReleaseDC pl_hWnd, ll_hDC
    DeleteObject ll_Pen
    
End Sub
Private Sub chkTop_Click()

    If chkTop.Value Then
        Call SetWindowPos(Me.hwnd, -1, 0, 0, 0, 0, SWP_NOMOVE + SWP_NOSIZE)
    Else
        Call SetWindowPos(Me.hwnd, -2, 0, 0, 0, 0, SWP_NOMOVE + SWP_NOSIZE)
    End If
    WriteOption 44, chkTop.Value
 
End Sub
Private Sub Form_Load()

    chkTop.Value = ReadOption(44)
    
    Picture3.Picture = Picture1.Picture
 
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)

    Dim lu_POINT   As POINTAPI
    Dim Revalue As Long
    Dim PassStr(255) As Byte
    Dim xStr As String
    Dim TempStr As String * 254

    If GetCapture() Then

        '给出当前光标位置
        Call GetCursorPos(lu_POINT)
        '获得光标下的窗口
        Curwindow = WindowFromPoint(lu_POINT.X, lu_POINT.Y)
        '移动到另外一个窗口时
        If prevWindow <> Curwindow Then
            '鼠标当前在新窗口
            If prevWindow Then
                '不高亮最后一个窗口
                HighlightWindow prevWindow
            End If
            '高亮当前窗口
            HighlightWindow Curwindow
            '设置最后一个窗口为当前窗口
            prevWindow = Curwindow
        End If

        If Curwindow Then

            '显示窗口信息
            retValue = GetClassName(Curwindow, TempStr, 255)
            Text1(0).Text = Curwindow
            Text1(1).Text = Trim$(TempStr)
            '文本框时或编辑框时显示密码
            If InStr(1, TempStr, "Edit", vbTextCompare) <> 0 Or InStr(1, TempStr, "TextBox", vbTextCompare) Then
                SendMessage Curwindow, &HD, 255, PassStr(0)
                Dim I As Integer
                xStr = ""
                For I = 0 To 255
                    If PassStr(I) = 0 Then
                        Exit For
                    Else
                        xStr = xStr & Chr$(PassStr(I))
                    End If
                Next I
            Else '非Edit控件时
                retValue = (GetWindowText(Curwindow, TempStr, 255))
                xStr = Trim$(TempStr)
            End If
            Text1(2).Text = xStr  '在文本框2中显示密文

            '给出父窗口名
            parentWnd = Curwindow
            strTxt1 = "": strTxt2 = "": strTxt3 = ""
            parentWnd = GetParent(parentWnd)
            Do Until parentWnd = 0
                If parentWnd = 0 Then Exit Do
                retValue = GetClassName(parentWnd, strX, 254)
                retValue = GetWindowText(parentWnd, strY, 254)
                If Len(strTxt1) = 0 Then
                    strTxt1 = strTxt1 + Trim$(parentWnd)
                Else
                    strTxt1 = strTxt1 + "\" + Trim$(parentWnd)
                End If
                If Len(strTxt2) = 0 Then
                    strTxt2 = strTxt2 + Trim$(strX)
                Else
                    strTxt2 = Left$(Trim$(strTxt2), Len(Trim$(strTxt2)) - 1) + "\" + Trim$(strX)
                End If
                If Len(strTxt3) = 0 Then
                    strTxt3 = strTxt3 + Trim$(strY)
                Else
                    strTxt3 = Left$(Trim$(strTxt3), Len(Trim$(strTxt3)) - 1) + Trim$(strY)
                End If
                parentWnd = GetParent(parentWnd)
                strX = "": strY = ""
            Loop
            Text1(3) = strTxt1
            Text1(4) = strTxt2
            Text1(5) = strTxt3
        End If
    End If

End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    '刷新屏幕,移动矩形框
    InvalidateRect 0, 0, True
    
    '重新设置屏幕
    Curwindow = 0
    prevWindow = 0
    Screen.MousePointer = vbDefault
    '放置图片到图片框
    Picture3.Picture = Picture1.Picture

End Sub

Private Sub Form_Unload(Cancel As Integer)
      
    '设置托盘图像为窗体图标
    Set frmMain.MySysTray1.TrayIcon = frmMain.imgGroup(1).Picture
    frmMain.Visible = True
  
End Sub

Private Sub mbnClose_Click()
    Unload Me
End Sub

Private Sub Picture3_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   
   If SetCapture(hwnd) Then
       Screen.MousePointer = vbCustom
       Screen.MouseIcon = Picture1.Picture
   
      '清除图片框的图片
      Set Picture3.Picture = Nothing
   End If

End Sub
