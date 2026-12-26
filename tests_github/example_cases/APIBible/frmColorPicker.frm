VERSION 5.00
Begin VB.Form frmColorPicker 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "颜色采集"
   ClientHeight    =   2790
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7320
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   MousePointer    =   99  'Custom
   ScaleHeight     =   2790
   ScaleWidth      =   7320
   StartUpPosition =   3  '窗口缺省
   Begin VB.OptionButton oinMaximize 
      Caption         =   "1x"
      Height          =   225
      Index           =   4
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   30
      Width           =   390
   End
   Begin VB.Frame Frame1 
      Caption         =   "颜色采集"
      Height          =   2580
      Left            =   4470
      TabIndex        =   24
      Top             =   90
      Width           =   2685
   End
   Begin API_Bible.MyButton mbnCollect 
      Height          =   375
      Left            =   3435
      TabIndex        =   23
      Top             =   1500
      Visible         =   0   'False
      Width           =   870
      _ExtentX        =   1535
      _ExtentY        =   661
      Icon            =   "frmColorPicker.frx":0000
      Style           =   8
      Caption         =   " 收集>>  "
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
   Begin VB.CheckBox cekAutoCopy 
      Caption         =   "自动复制(&A)"
      Height          =   240
      Left            =   135
      TabIndex        =   22
      Top             =   2415
      Width           =   1350
   End
   Begin VB.OptionButton oinMaximize 
      Caption         =   "8x"
      Height          =   225
      Index           =   2
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   465
      Width           =   390
   End
   Begin VB.OptionButton oinMaximize 
      Caption         =   "16x"
      Height          =   225
      Index           =   1
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   690
      Value           =   -1  'True
      Width           =   390
   End
   Begin VB.OptionButton oinMaximize 
      Caption         =   "32x"
      Height          =   225
      Index           =   0
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   915
      Width           =   390
   End
   Begin VB.ComboBox cmoColorFormat 
      Height          =   300
      ItemData        =   "frmColorPicker.frx":001C
      Left            =   615
      List            =   "frmColorPicker.frx":0032
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1950
      Width           =   1665
   End
   Begin API_Bible.MyButton mbnCopy 
      Height          =   375
      Left            =   2370
      TabIndex        =   12
      Top             =   2340
      Width           =   945
      _ExtentX        =   1667
      _ExtentY        =   661
      Icon            =   "frmColorPicker.frx":007A
      Style           =   8
      Caption         =   " 复制(&C)  "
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
   Begin VB.TextBox txtColorRGB 
      Alignment       =   2  'Center
      Height          =   270
      Left            =   2355
      TabIndex        =   11
      Top             =   1965
      Width           =   1935
   End
   Begin VB.VScrollBar VSColor 
      Height          =   240
      Index           =   2
      Left            =   3090
      Max             =   255
      TabIndex        =   10
      Top             =   735
      Width           =   210
   End
   Begin VB.VScrollBar VSColor 
      Height          =   240
      Index           =   1
      Left            =   3090
      Max             =   255
      TabIndex        =   9
      Top             =   420
      Width           =   210
   End
   Begin VB.VScrollBar VSColor 
      Height          =   240
      Index           =   0
      Left            =   3090
      Max             =   255
      TabIndex        =   8
      Top             =   105
      Width           =   210
   End
   Begin VB.PictureBox Picture4 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1770
      Left            =   75
      ScaleHeight     =   1740
      ScaleWidth      =   1890
      TabIndex        =   6
      Top             =   75
      Width           =   1920
   End
   Begin VB.TextBox txtColorValue 
      Height          =   270
      Index           =   2
      Left            =   2745
      TabIndex        =   5
      Text            =   "0"
      Top             =   720
      Width           =   570
   End
   Begin VB.TextBox txtColorValue 
      Height          =   270
      Index           =   1
      Left            =   2745
      TabIndex        =   4
      Text            =   "0"
      Top             =   405
      Width           =   570
   End
   Begin VB.TextBox txtColorValue 
      Height          =   270
      Index           =   0
      Left            =   2745
      TabIndex        =   3
      Text            =   "0"
      Top             =   90
      Width           =   570
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      DragIcon        =   "frmColorPicker.frx":0096
      Height          =   480
      Left            =   2130
      MouseIcon       =   "frmColorPicker.frx":01E8
      MousePointer    =   99  'Custom
      OLEDragMode     =   1  'Automatic
      OLEDropMode     =   1  'Manual
      Picture         =   "frmColorPicker.frx":033A
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   1
      Top             =   1275
      Visible         =   0   'False
      Width           =   480
   End
   Begin API_Bible.MyButton mbnClose 
      Height          =   390
      Left            =   3390
      TabIndex        =   0
      Top             =   2325
      Width           =   915
      _ExtentX        =   1614
      _ExtentY        =   688
      Icon            =   "frmColorPicker.frx":048C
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
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   2100
      ScaleHeight     =   480
      ScaleWidth      =   495
      TabIndex        =   2
      Top             =   1245
      Width           =   555
   End
   Begin VB.OptionButton oinMaximize 
      Caption         =   "4x"
      Height          =   225
      Index           =   3
      Left            =   2100
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   255
      Width           =   390
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "格式:"
      Height          =   180
      Left            =   120
      TabIndex        =   21
      Top             =   2010
      Width           =   450
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "B"
      Height          =   180
      Left            =   2565
      TabIndex        =   20
      Top             =   765
      Width           =   90
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "G"
      Height          =   180
      Left            =   2565
      TabIndex        =   19
      Top             =   450
      Width           =   90
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "R"
      Height          =   180
      Left            =   2565
      TabIndex        =   18
      Top             =   135
      Width           =   90
   End
   Begin VB.Label lblValue 
      BorderStyle     =   1  'Fixed Single
      Height          =   855
      Left            =   3375
      TabIndex        =   7
      Top             =   105
      Width           =   930
   End
End
Attribute VB_Name = "frmColorPicker"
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

'将鼠标捕获设置到指定的窗口。在鼠标按钮按下的时候，这个窗口会为当前应用程序或整个系统接收所有鼠标输入
Private Declare Function SetCapture Lib "user32" _
                (ByVal hwnd As Long) As Long


'获得一个窗口的句柄，这个窗口位于当前输入线程，且拥有鼠标捕获（鼠标活动由它接收）
Private Declare Function GetCapture Lib "user32" _
                () As Long


'获取整个窗口（包括边框、滚动条、标题栏、菜单等）的设备场景
Private Declare Function GetWindowDC Lib "user32" _
                (ByVal hwnd As Long) As Long


'在指定的设备场景中取得一个像素的RGB值
Private Declare Function GetPixel Lib "gdi32" _
                (ByVal hDC As Long, _
                                  ByVal X As Long, _
                                  ByVal Y As Long) As Long


'将一幅位图从一个设备场景复制到另一个。源和目标DC相互间必须兼容。这个函数会在设备场景中定义一个目标矩形，并在位图中定义一个源图象。源矩形会根据需要进行伸缩，以便与目标矩形的大小相符
Private Declare Function StretchBlt Lib "gdi32" _
                (ByVal hDC As Long, _
                                    ByVal X As Long, _
                                    ByVal Y As Long, _
                                    ByVal nWidth As Long, _
                                    ByVal nHeight As Long, _
                                    ByVal hSrcDC As Long, _
                                    ByVal xSrc As Long, _
                                    ByVal ySrc As Long, _
                                    ByVal nSrcWidth As Long, _
                                    ByVal nSrcHeight As Long, _
                                    ByVal dwRop As Long) As Long


'释放由调用GetDC或GetWindowDC函数获取的指定设备场景。它对类或私有设备场景无效（但这样的调用不会造成损害）
Private Declare Function ReleaseDC Lib "user32" _
                (ByVal hwnd As Long, _
                                   ByVal hDC As Long) As Long


Private Type POINTAPI
    X As Long
    Y As Long
End Type

'获取鼠标指针的当前位置
Private Declare Function GetCursorPos Lib "user32" _
                (lpPoint As POINTAPI) As Long


Private Const SRCCOPY = &HCC0020

Private Const SPREAD_WIDTH = 7350
Private Const TUCK_WIDTH = 4500

'放多大
Private poiMaximize As POINTAPI

'得到鼠标坐标
Dim MousePos As POINTAPI
Dim lngWindc As Long
Dim lngColor As Long
Dim R As Integer, G As Integer, B As Integer

Private Sub cmoColorFormat_Click()
    GetColorValue
End Sub

Private Sub Form_Load()
    
    poiMaximize.X = 4
    poiMaximize.Y = 4
    
    Me.Width = TUCK_WIDTH
    Picture3.Picture = Picture1.Picture
    cmoColorFormat.ListIndex = 0
End Sub
Private Function INT2HEX(Value As Integer) As String
    '10进制转16进制
    INT2HEX = Hex(Value)
    If Len(INT2HEX) = 1 Then
        INT2HEX = "0" & INT2HEX
    End If
End Function
Private Function WebColor(R As Integer, G As Integer, B As Integer) As String
    '将10进制RGB值转为Web颜色值
    WebColor = "#" & INT2HEX(R) & INT2HEX(G) & INT2HEX(B)
End Function

Private Function VBColor(R As Integer, G As Integer, B As Integer) As String
    '将10进制RGB值转为Web颜色值
    VBColor = "&H" & INT2HEX(B) & INT2HEX(G) & INT2HEX(R) & "&"
End Function

Private Function PhotoshopColor(R As Integer, G As Integer, B As Integer) As String
    '将10进制RGB值转为Web颜色值
    PhotoshopColor = INT2HEX(R) & INT2HEX(G) & INT2HEX(B)
End Function
Private Function DelphiColor(R As Integer, G As Integer, B As Integer) As String
    '将10进制RGB值转为Web颜色值
    DelphiColor = "$00" & INT2HEX(B) & INT2HEX(G) & INT2HEX(R)
End Function
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    If GetCapture Then
        
        GetCursorPos MousePos
        MaxPic MousePos
        
    End If
    
End Sub
Private Sub MaxPic(MousePos As POINTAPI)

        '得到当前点颜色------------------------------------------------------

        '获取屏幕的设备场景
        lngWindc = GetWindowDC(0)

        '获取鼠标所指点的颜色
        lngColor = GetPixel(lngWindc, MousePos.X, MousePos.Y)

        '分解RGB颜色值
        R = (lngColor Mod 256)
        B = (Int(lngColor \ 65536))
        G = ((lngColor - (B * 65536) - R) \ 256)

        VSColor(0).Value = R
        VSColor(1).Value = G
        VSColor(2).Value = B

        lblValue.BackColor = RGB(R, G, B)
        
        '根据combo1.listindex设置转换成的颜色值
        GetColorValue
        
        '将以鼠标位置为中心的9*9的屏幕图像放大
        StretchBlt Picture4.hDC, 0, 0, Picture4.Width / Screen.TwipsPerPixelX, _
            Picture4.Height / Screen.TwipsPerPixelY, lngWindc, _
            MousePos.X - poiMaximize.X, MousePos.Y - poiMaximize.Y, _
            poiMaximize.X * 2, poiMaximize.Y * 2, SRCCOPY
        
        '释放dc
        ReleaseDC Me.hwnd, lngWindc

End Sub
Private Sub GetColorValue()
    
    Dim R As Integer, G As Integer, B As Integer
    
    R = CInt(txtColorValue(0).Text)
    G = CInt(txtColorValue(1).Text)
    B = CInt(txtColorValue(2).Text)
    
    Select Case cmoColorFormat.ListIndex
        Case 0 'VB/VC
            txtColorRGB.Text = "RGB(" & R & "," & G & "," & B & ")"
        Case 1 'VB
            txtColorRGB.Text = VBColor(R, G, B)
        Case 2 'Delphi
            txtColorRGB.Text = DelphiColor(R, G, B)
        Case 3 'VJ
        Case 4 '网页/VJ
            txtColorRGB.Text = WebColor(R, G, B)
        Case 5 'Photoshop
            txtColorRGB.Text = PhotoshopColor(R, G, B)
    End Select

End Sub
Private Sub mbnClose_Click()
    Unload Me
End Sub

Private Sub mbnCollect_Click()

    Me.Width = IIf(Me.Width = TUCK_WIDTH, SPREAD_WIDTH, TUCK_WIDTH)
    frmColorPicker.Move Screen.Width - frmColorPicker.Width, Screen.Height _
        - frmColorPicker.Height - (Me.Height - Me.ScaleHeight)

End Sub

Private Sub mbnCopy_Click()
    Clipboard.SetText txtColorRGB.Text, vbCFText
End Sub

Private Sub oinMaximize_Click(Index As Integer)
    Index = Index + 1
    
    poiMaximize.X = Index * 2
    poiMaximize.Y = Index * 2
    
    MaxPic MousePos
    
End Sub

Private Sub Picture3_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   
   If SetCapture(hwnd) Then
      '捕捉所有鼠标
       Screen.MousePointer = vbCustom
       Screen.MouseIcon = Picture1.Picture
      '清除图片框的图片
      Set Picture3.Picture = Nothing
   End If

End Sub
Private Sub Form_Unload(Cancel As Integer)
      
    '设置托盘图像为窗体图标
    Set frmMain.MySysTray1.TrayIcon = frmMain.imgGroup(1).Picture
    frmMain.Visible = True
  
End Sub
Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Screen.MousePointer = vbDefault
    '放置图片到图片框
    Picture3.Picture = Picture1.Picture

    '自动复制选中
    If cekAutoCopy.Value Then
        mbnCopy_Click
    End If
    
End Sub
Private Sub VSColor_Change(Index As Integer)
    txtColorValue(Index).Text = VSColor(Index).Value
    lblValue.BackColor = RGB(CInt(txtColorValue(0).Text), CInt(txtColorValue(1).Text), CInt(txtColorValue(2).Text))
End Sub
