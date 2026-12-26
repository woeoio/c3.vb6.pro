VERSION 5.00
Begin VB.UserControl MyMultiTextBox 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4470
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4200
   LockControls    =   -1  'True
   ScaleHeight     =   7.885
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   7.408
   Begin VB.Timer tmrMouse 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   3615
      Top             =   2640
   End
   Begin VB.VScrollBar VScroll 
      Height          =   2445
      LargeChange     =   60
      Left            =   3600
      Max             =   1
      Min             =   1
      SmallChange     =   60
      TabIndex        =   1
      Top             =   -15
      Value           =   1
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.PictureBox Panel 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   4155
      Left            =   60
      ScaleHeight     =   7.329
      ScaleMode       =   7  'Centimeter
      ScaleWidth      =   6.35
      TabIndex        =   0
      Top             =   105
      Width           =   3600
      Begin VB.ComboBox Combo1 
         Height          =   300
         Left            =   945
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   2175
         Visible         =   0   'False
         Width           =   1425
      End
      Begin API_Bible.MyButton mbnClose 
         Height          =   330
         Index           =   0
         Left            =   3000
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   210
         Visible         =   0   'False
         Width           =   345
         _extentx        =   609
         _extenty        =   582
         icon            =   "MyMultiTextBox.ctx":0000
         style           =   8
         caption         =   " "
         inonthemestyle  =   0
         tooltiptitle    =   ""
         tooltipicon     =   0
         tooltiptype     =   0
         ttforecolor     =   0
         font            =   "MyMultiTextBox.ctx":039C
         maskcolor       =   0
         roundedbordersbytheme=   0   'False
      End
      Begin API_Bible.MyButton mbnCopy 
         Height          =   330
         Index           =   0
         Left            =   2655
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   210
         Visible         =   0   'False
         Width           =   345
         _extentx        =   609
         _extenty        =   582
         icon            =   "MyMultiTextBox.ctx":03C4
         style           =   8
         caption         =   " "
         inonthemestyle  =   0
         tooltiptitle    =   ""
         tooltipicon     =   0
         tooltiptype     =   0
         ttforecolor     =   0
         font            =   "MyMultiTextBox.ctx":0760
         maskcolor       =   0
         roundedbordersbytheme=   0   'False
      End
      Begin VB.TextBox TxtShow 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1440
         Index           =   0
         Left            =   495
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   2
         Top             =   600
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label lblTitle 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   180
         Index           =   0
         Left            =   795
         TabIndex        =   3
         Top             =   300
         Visible         =   0   'False
         Width           =   90
      End
      Begin VB.Image InterfaceImage2 
         Height          =   330
         Index           =   0
         Left            =   570
         Picture         =   "MyMultiTextBox.ctx":0788
         Stretch         =   -1  'True
         Top             =   210
         Visible         =   0   'False
         Width           =   750
      End
      Begin VB.Image InterfaceImage1 
         Height          =   330
         Index           =   0
         Left            =   465
         Picture         =   "MyMultiTextBox.ctx":087A
         Top             =   210
         Visible         =   0   'False
         Width           =   135
      End
      Begin VB.Image InterfaceImage3 
         Height          =   330
         Index           =   0
         Left            =   1320
         Picture         =   "MyMultiTextBox.ctx":0E24
         Top             =   210
         Visible         =   0   'False
         Width           =   60
      End
      Begin VB.Image InterfaceImage4 
         Height          =   30
         Index           =   0
         Left            =   1380
         Picture         =   "MyMultiTextBox.ctx":0F6E
         Stretch         =   -1  'True
         Top             =   510
         Visible         =   0   'False
         Width           =   1950
      End
      Begin VB.Image InterfaceImage5 
         Height          =   120
         Index           =   0
         Left            =   255
         Picture         =   "MyMultiTextBox.ctx":0FC0
         Top             =   630
         Visible         =   0   'False
         Width           =   120
      End
   End
End
Attribute VB_Name = "MyMultiTextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'调用一个窗口的窗口函数，将一条消息发给那个窗口。除非消息处理完毕，
'否则该函数不会返回。SendMessageBynum， SendMessageByString是该函数的“类型安全”声明形式
Private Declare Function SendMessage Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const EM_GETLINECOUNT = &HBA  '行数
Private Const EM_CHARFROMPOS = &HD7  '字符位置

Public Event MouseMove(EditIndex As Integer, X As Single, Y As Single, MoveDownText As String)
Public Event MouseLeaveEdit()
Public Event Change(Index As Integer)
Public Event MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)

Dim blnAutoSpreadTuck           As Boolean '是否自动伸展
Dim blnComboIsVisible           As Boolean '是否显示combo
Dim blnSpreadTuck               As Boolean '是展开还是伸缩
Dim blnShowCloseButton          As Boolean '是否显示关闭按钮
Dim TxtShow0Visible             As Boolean 'TxtShow(0)是否可见
Dim blnIsRaiseTextChangeEvent   As Boolean '是否触发文本框被改变事件

Private Function GetWord(txt As TextBox, pos As Integer) As String
    On Error Resume Next
    
    Dim bArr() As Byte, pos1 As Integer, pos2 As Integer, I As Integer
    
    '转换编码格式
    bArr = StrConv(txt.Text, vbFromUnicode)
    
    pos1 = 0
    pos2 = UBound(bArr)
    
    For I = pos - 1 To 0 Step -1
        If IsDelimiter(bArr(I)) Then
            pos1 = I + 1
            Exit For
        End If
    Next
    
    For I = pos To UBound(bArr)
        If IsDelimiter(bArr(I)) Then
            pos2 = I - 1
            Exit For
        End If
    Next
    
    If pos2 > pos1 Then
        ReDim bArr2(pos2 - pos1) As Byte
        For I = pos1 To pos2
            bArr2(I - pos1) = bArr(I)
        Next
    
        GetWord = StrConv(bArr2, vbUnicode)
    Else
        GetWord = ""
    End If
    
End Function
'是分隔符吗
Private Function IsDelimiter(ByVal Char As Byte) As Boolean
    Dim s As String
    s = Chr$(Char)
    IsDelimiter = False
    Select Case s
        Case " ", ",", vbCr, vbLf, vbCrLf, "(", ")", Chr$(34)
            IsDelimiter = True
    End Select
End Function

Private Sub TxtShow_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    'Debug.Print x, Y
    '得到鼠标光标下的单词
    
    Dim lngPos As Long, lngLc As Long
    Dim intLine As Integer, intCharPos As Integer
    
    lngPos = X / Screen.TwipsPerPixelX + Y / Screen.TwipsPerPixelY * 65536
    lngLc = SendMessage(TxtShow(Index).hwnd, EM_CHARFROMPOS, 0, ByVal lngPos)
    
    intLine = lngLc \ 65536
    intCharPos = lngLc Mod 65536
        
    RaiseEvent MouseMove(Index, _
        TxtShow(Index).Left + X, _
        TxtShow(Index).Top + Y, _
        GetWord(TxtShow(Index), intCharPos))
    
End Sub
'==========================================================================================
'单击每个面板标题进行收缩
Private Sub InterfaceImage1_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTitle_MouseUp Index, Button, Shift, X, Y
End Sub
Private Sub InterfaceImage2_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTitle_MouseUp Index, Button, Shift, X, Y
End Sub
Private Sub InterfaceImage3_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    lblTitle_MouseUp Index, Button, Shift, X, Y
End Sub
Private Sub lblTitle_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    '左键单击才起作用
    If Button = 1 Then
        
        '文本框高度只有一个字符的高度
        If TxtShow(Index).Height = Panel.TextHeight("A") Then
            
            '展开
            Dim I As Long
            
            '如果是自动伸展则缩拢单击标题项前面的文本框
            If blnAutoSpreadTuck Then
                For I = 0 To Index - 1
                    TxtShow(I).Height = Panel.TextHeight("A")
                Next I
            End If
            
            '设置窗口高度，如果已缩拢则展开，如果已展开则缩拢
            SetTextHeight CInt(Index)
            
            '如果是自动伸展则缩拢单击标题项后面的文本框
            If blnAutoSpreadTuck Then
                For I = Index + 1 To TxtShow.UBound
                    TxtShow(I).Height = Panel.TextHeight("A")
                Next I
            End If
            
        Else
            '缩拢为只有一个字符的高度
            TxtShow(Index).Height = Panel.TextHeight("A")
        End If
        
        '其它控件对齐与标题控件根据标题文字宽度对齐
        OtherControlTitleWidth
            
        '控件滚动条适合页面
        AutoVScroll
        
    Else
        '右键单击触发鼠标按钮下事件
        RaiseEvent MouseDown(Index, Button, Shift, X, Y)
    End If
    
End Sub
'==========================================================================================
'复制当前页
Private Sub mbnCopy_Click(Index As Integer)
    Clipboard.Clear
    Clipboard.SetText TxtShow(Index).Text, vbCFText
End Sub
'删除指定文本框
Public Function DeleteText(Index As Integer) As Boolean
    mbnClose_Click (Index - 1)
End Function
'==========================================================================================
'关闭当前页
Private Sub mbnClose_Click(Index As Integer)
    
    Dim I As Long
    
    '触发文本框被改变事件 = false
    blnIsRaiseTextChangeEvent = False
    
    '把关闭页面的处理让大家看不见
    Panel.Visible = False
    
    Select Case Index
    
        Case 0
        
            '关闭是第一组控件并且只有一组控件
            If mbnClose.UBound = 0 Then
                '完全清除
                Clear
            Else
            
                '关闭是第一组控件并且有还有很多组控件
                
                '用后面的标题与文本框内容覆盖前面的
                For I = 1 To mbnClose.UBound
                    TxtShow(I - 1).Text = TxtShow(I).Text
                    lblTitle(I - 1).Caption = lblTitle(I).Caption
                Next I
                
                '删除最后一个
                UnControl mbnClose.UBound
                
            End If
            
        Case mbnClose.UBound
        
            '关闭的是最后一个，直接关闭
            UnControl mbnClose.UBound

        Case Else
        
            '用后面的标题与文本框内容覆盖前面的
            For I = Index To mbnClose.UBound - 1
                TxtShow(I).Text = TxtShow(I + 1).Text
                lblTitle(I).Caption = lblTitle(I + 1).Caption
            Next I
            
            '删除最后一个
            UnControl mbnClose.UBound
        
    End Select
    
    '重新对齐标题宽度
    For I = 0 To mbnClose.UBound
        TitleWidthPos (I)
    Next I
    
    Panel.Visible = True
    
    blnIsRaiseTextChangeEvent = True

End Sub
'移动到除开标题栏与文本框外的面板上
Private Sub Panel_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseLeaveEdit
End Sub
'触发鼠标滚轮事件时控制页面滚动
Private Sub tmrMouse_Timer()
    On Error Resume Next
    If bMouseFlag = True Then
        bMouseFlag = False
        If bWay Then
            If VScroll.Value <= VScroll.Max Then
                If VScroll.Value + 10 > VScroll.Max Then
                    VScroll.Value = VScroll.Max
                Else
                    VScroll.Value = VScroll.Value + 10
                End If
            End If
        Else
            If VScroll.Value >= VScroll.Min Then
                If VScroll.Value < 10 Then
                    VScroll.Value = 1
                Else
                    VScroll.Value = VScroll.Value - 10
                End If
            End If
        End If
    End If
End Sub
'响应鼠标滚轮
Private Sub RespondMouseWheel(hwnd As Long, blnRespond As Boolean)
    If blnRespond Then
        Hook hwnd
    Else
        UnHook hwnd
    End If
    tmrMouse.Enabled = blnRespond
End Sub
Private Sub Combo1_Click()
    '是否触发这个事件
    If blnIsRaiseTextChangeEvent Then
        RaiseEvent Change(1)
    End If
End Sub
Private Sub TxtShow_Change(Index As Integer)

    '是否触发这个事件
    If blnIsRaiseTextChangeEvent Then
        RaiseEvent Change(Index + 1)
    End If
    
    UserControl_Resize
    
End Sub
Private Sub TxtShow_GotFocus(Index As Integer)
    RespondMouseWheel TxtShow(Index).hwnd, True
End Sub
Private Sub TxtShow_LostFocus(Index As Integer)
    RespondMouseWheel TxtShow(Index).hwnd, False
End Sub
Private Sub Panel_GotFocus()
    RespondMouseWheel Panel.hwnd, True
End Sub
Private Sub Panel_LostFocus()
    RespondMouseWheel Panel.hwnd, False
End Sub
Private Sub VScroll_GotFocus()
    RespondMouseWheel VScroll.hwnd, True
End Sub
Private Sub VScroll_LostFocus()
    RespondMouseWheel VScroll.hwnd, False
End Sub
Private Sub VScroll_Change()
    If VScroll.Visible Then
        Panel.Top = (-VScroll.Value * 0.2) + 0.2
    End If
End Sub
Private Sub VScroll_Scroll()
    VScroll_Change
End Sub
Private Sub UserControl_Initialize()
    Panel.Top = 0
    Panel.Height = 0
    UserControl_Resize
End Sub
'隐显控件
Private Sub ShowControls(ControlNum As Long, TrueFalse As Boolean)

    '第一个控件特殊处理
    If ControlNum = 0 Then
         TxtShow0Visible = TrueFalse
    End If

    '如果设置为combo可见则 combo.visible = txtshow(0).visible
    If blnComboIsVisible Then
        Combo1.Visible = TrueFalse
    End If

    TxtShow(ControlNum).Visible = TrueFalse
    InterfaceImage1(ControlNum).Visible = TrueFalse
    InterfaceImage2(ControlNum).Visible = TrueFalse
    InterfaceImage3(ControlNum).Visible = TrueFalse
    InterfaceImage4(ControlNum).Visible = TrueFalse
    InterfaceImage5(ControlNum).Visible = TrueFalse
    lblTitle(ControlNum).Visible = TrueFalse
    mbnCopy(ControlNum).Visible = TrueFalse
    mbnClose(ControlNum).Visible = blnShowCloseButton

End Sub

'卸载控件
Private Sub UnControl(ControlNum As Long)
    
    If ControlNum = 0 Then
        '第一个控件不能卸载,只能隐藏
        ShowControls 0, False
        Exit Sub
    End If
    
    Unload TxtShow(ControlNum)
    Unload InterfaceImage1(ControlNum)
    Unload InterfaceImage2(ControlNum)
    Unload InterfaceImage3(ControlNum)
    Unload InterfaceImage4(ControlNum)
    Unload InterfaceImage5(ControlNum)
    Unload lblTitle(ControlNum)
    Unload mbnCopy(ControlNum)
    Unload mbnClose(ControlNum)

End Sub
Public Sub Clear()
    
    '清除项目
    Panel.Top = 0
    Panel.Height = 0
    UserControl_Resize
    
    Dim I As Long
    Dim ControlNum As Long
    ControlNum = TxtShow.UBound
    
    For I = 0 To ControlNum
        UnControl I
    Next I
    
    'mbnClose(0)隐显是由属性控制,全部清除必需在里隐藏第一个控件
    mbnClose(0).Visible = False
    AutoVScroll
    Panel.Height = 0

End Sub
'设置标题
Public Function GetCaption(Index As Integer) As String
    GetCaption = lblTitle(Index - 1).Caption
End Function
'设置标题
Public Sub SetCaption(Index As Integer, Title As String)
    
    lblTitle(Index - 1).Caption = Title
    
    '标题控件根据标题文字宽度对齐
    TitleWidthPos Index - 1
    
End Sub
'设置内容
Public Function GetText(Index As Integer) As String
    GetText = TxtShow(Index - 1).Text
End Function
'设置内容
Public Sub SetText(Index As Integer, Text As String)
    
    '触发文本框被改变事件 = false
    blnIsRaiseTextChangeEvent = False

    TxtShow(Index - 1).Text = Text
    
    '根据文本行数设置文本框高度
    SetTextHeight Index - 1
    
    '自动控件滚动条
    AutoVScroll
    
    blnIsRaiseTextChangeEvent = True

End Sub
Private Sub UserControl_Resize()
    On Error Resume Next
    
    With Panel
        .Left = 0
        .Width = UserControl.ScaleWidth - VScroll.Width
    End With
    
    With VScroll
        .Left = Panel.ScaleWidth
        .Top = 0
        .Height = UserControl.ScaleHeight
    End With
    
    Dim I As Long
    
    For I = 0 To TxtShow.UBound
    
        '设计文本框宽度
        TxtShow(I).Width = Panel.Width - TxtShow(I).Left - 0.4
        
        '没缩拢则设计文本框高度
        If blnSpreadTuck = False Then

            '根据文本行数设置文本框高度
            SetTextHeight I
            
        End If
        
        '横线宽度
        InterfaceImage4(I).Width = Panel.ScaleWidth - InterfaceImage4(I).Left - 0.5
        
    Next I
        
    '其它控件对齐与标题控件根据标题文字宽度对齐
    OtherControlTitleWidth

    '自动控件滚动条
    AutoVScroll
        
    With TxtShow(0)
        Combo1.Move .Left, .Top, .Width
    End With
    
End Sub
Private Sub AutoVScroll()
    '设置放置控件的图片大小
    Panel.Height = TxtShow(TxtShow.UBound).Top + TxtShow(TxtShow.UBound).Height + 0.5

    '是否显示滚动条
    If Panel.ScaleHeight > UserControl.ScaleHeight Then
        VScroll.Visible = True
        VScroll.Max = (Panel.ScaleHeight - UserControl.ScaleHeight) / 0.2
    Else
        VScroll.Visible = False
        Panel.Top = 0
        VScroll.Value = 1
    End If
End Sub
Private Sub OtherControlTitleWidth()
    Dim I As Long
    For I = 1 To TxtShow.UBound
        '其它控件对齐
        OtherControlPos I
    Next I
    
    For I = 0 To TxtShow.UBound
         '标题控件根据标题文字宽度对齐
        TitleWidthPos I
        ButtonPos I
    Next I
End Sub
Private Sub loadControl(ControlNum As Long)
    
    '添加新控件
    Load TxtShow(ControlNum)
    Load InterfaceImage1(ControlNum)
    Load InterfaceImage2(ControlNum)
    Load InterfaceImage3(ControlNum)
    Load InterfaceImage4(ControlNum)
    Load InterfaceImage5(ControlNum)
    Load lblTitle(ControlNum)
    Load mbnCopy(ControlNum)
    Load mbnClose(ControlNum)
    
    '把载入的控件放到图片框中
    Set TxtShow(ControlNum).Container = Panel
    Set InterfaceImage1(ControlNum).Container = Panel
    Set InterfaceImage2(ControlNum).Container = Panel
    Set InterfaceImage3(ControlNum).Container = Panel
    Set InterfaceImage4(ControlNum).Container = Panel
    Set InterfaceImage5(ControlNum).Container = Panel
    Set lblTitle(ControlNum).Container = Panel
    Set mbnCopy(ControlNum).Container = Panel
    Set mbnClose(ControlNum).Container = Panel

End Sub
'添加面板并设置标题与文本 添加个数个数为数组大小
Public Sub PanelCountAdd(Caption() As String, Text() As String)

    Panel.Visible = False
    
    PanelCount (UBound(Caption) + 1)
    
    '触发文本框被改变事件 = false
    blnIsRaiseTextChangeEvent = False
    
    Dim I As Long
    For I = LBound(Caption) To UBound(Caption)
        lblTitle(I).Caption = Caption(I)
        TxtShow(I).Text = Text(I)
    Next I
    
    blnIsRaiseTextChangeEvent = True
    
    '整理界面控件
    UserControl_Resize

    Combo1.Visible = blnComboIsVisible

    Panel.Visible = True
    
End Sub
'文本框个数
Public Sub PanelCount(Count As Integer)
    
    Dim I As Long
        
    If TxtShow.Count > Count Then
    
        '删除
        For I = Count To TxtShow.UBound
            UnControl I
        Next I
        
    Else
    
        '保存未添加前控件上标
        Dim intUbound As Integer
        intUbound = TxtShow.UBound
        
        '添加控件
        For I = intUbound + 1 To Count - 1
            loadControl I
        Next I
        
        '显示控件
        For I = intUbound To Count - 1
            ShowControls I, True
        Next I
        
    End If
    
End Sub
'添加一个面板并设置标题与文本
Public Sub AddPanel(Title As String, Text As String)
    
    Dim ControlNum As Long
    
    '添加>1的面板,这些面板还没有, 先添加组成面板的控件
    If TxtShow0Visible Then
    
        ControlNum = TxtShow.UBound + 1
        
        '添加控件
        loadControl ControlNum
        
    End If
    
    '设置面板的标题
    lblTitle(ControlNum).Caption = Title
    
    '触发文本框被改变事件 = false
    blnIsRaiseTextChangeEvent = False
        
    '设置文本
    TxtShow(ControlNum).Text = Text
    
    blnIsRaiseTextChangeEvent = True
    
    '根据文本行数设置文本框高度
    SetTextHeight ControlNum
        
    If TxtShow0Visible Then
        '其它控件对齐
        OtherControlPos ControlNum
    End If

    '标题控件根据标题文字宽度对齐
    TitleWidthPos ControlNum
    
    UserControl_Resize
    
     '显示新添加控件
    ShowControls ControlNum, True

End Sub
Private Sub SetTextHeight(ControlNum As Long)

    '得到文本的行数
    Dim intLineCount As Integer
    intLineCount = SendMessage(TxtShow(ControlNum).hwnd, EM_GETLINECOUNT, 0, 0)

    '根据行数设置文本框高度
    TxtShow(ControlNum).Height = (Panel.TextHeight("A") * intLineCount) + 0.194
    
End Sub
'其它控件对齐
Private Sub OtherControlPos(ControlNum As Long)

    '定位控件在图片框中的位置
    InterfaceImage1(ControlNum).Top = TxtShow(ControlNum - 1).Top + _
        TxtShow(ControlNum - 1).Height + 0.1
            
    InterfaceImage2(ControlNum).Top = InterfaceImage1(ControlNum).Top
    InterfaceImage3(ControlNum).Top = InterfaceImage1(ControlNum).Top
    
    InterfaceImage4(ControlNum).Top = InterfaceImage1(ControlNum).Top + _
        InterfaceImage1(ControlNum).Height - InterfaceImage4(ControlNum).Height
    
    '标题标签置顶
    lblTitle(ControlNum).ZOrder 0
    
    TxtShow(ControlNum).Top = InterfaceImage1(ControlNum).Top + _
        InterfaceImage1(ControlNum).Height + TxtShow(0).Top - (InterfaceImage2(0).Top + _
        InterfaceImage2(0).Height)
        
    InterfaceImage5(ControlNum).Top = TxtShow(ControlNum).Top
    
End Sub
'按钮对齐
Private Sub ButtonPos(ControlNum As Long)
    
    If blnShowCloseButton Then
        mbnClose(ControlNum).Left = InterfaceImage4(ControlNum).Left + InterfaceImage4(ControlNum).Width - mbnClose(ControlNum).Width
        mbnCopy(ControlNum).Left = mbnClose(ControlNum).Left - mbnCopy(ControlNum).Width
    Else
        mbnCopy(ControlNum).Left = InterfaceImage4(ControlNum).Left + InterfaceImage4(ControlNum).Width - mbnCopy(ControlNum).Width
    End If

    '复制关闭对齐
    mbnClose(ControlNum).Top = InterfaceImage2(ControlNum).Top
    mbnCopy(ControlNum).Top = InterfaceImage2(ControlNum).Top
    
End Sub

'指定标题对齐
Private Sub TitleWidthPos(ControlNum As Long)

    InterfaceImage2(ControlNum).Width = lblTitle(ControlNum).Width + 0.2
    
    InterfaceImage3(ControlNum).Left = InterfaceImage2(ControlNum).Left + _
        InterfaceImage2(ControlNum).Width
        
    InterfaceImage4(ControlNum).Left = InterfaceImage2(ControlNum).Left

    lblTitle(ControlNum).Top = InterfaceImage2(ControlNum).Top + _
        (InterfaceImage2(ControlNum).Height - lblTitle(ControlNum).Height) / 2
        
    lblTitle(ControlNum).Left = InterfaceImage2(ControlNum).Left + _
        (InterfaceImage2(ControlNum).Width - lblTitle(ControlNum).Width) / 2
    
End Sub


Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Locked = PropBag.ReadProperty("Locked", False)
    AutoSpreadTuck = PropBag.ReadProperty("AutoSpreadTuck", False)
    ShowCloseButton = PropBag.ReadProperty("ShowCloseButton", False)
    ComboIsVisible = PropBag.ReadProperty("ComboIsVisible", False)
    Combo1.ListIndex = PropBag.ReadProperty("ListIndex", -1)

End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    Call PropBag.WriteProperty("Locked", Locked, False)
    Call PropBag.WriteProperty("AutoSpreadTuck", AutoSpreadTuck, False)
    Call PropBag.WriteProperty("ShowCloseButton", ShowCloseButton, False)
    Call PropBag.WriteProperty("ComboIsVisible", ComboIsVisible, False)
    Call PropBag.WriteProperty("ListIndex", Combo1.ListIndex, -1)

End Sub
'是否自动伸展属性
Public Property Get AutoSpreadTuck() As Boolean
    AutoSpreadTuck = blnAutoSpreadTuck
End Property
Public Property Let AutoSpreadTuck(isAutoSpreadTuck As Boolean)
    blnAutoSpreadTuck = isAutoSpreadTuck
End Property

'是否显示关闭按钮
Public Property Get ShowCloseButton() As Boolean
    ShowCloseButton = blnShowCloseButton
End Property
Public Property Let ShowCloseButton(Show As Boolean)
    blnShowCloseButton = Show
End Property

'是否可编辑
Public Property Get Locked() As Boolean
    Locked = TxtShow(0).Locked
End Property
Public Property Let Locked(Enable As Boolean)
    
    '全部展开
    Spread

    Dim I As Long
    For I = 0 To TxtShow.UBound
        TxtShow(I).BorderStyle = IIf(Enable, 0, 1)
        TxtShow(I).Locked = Enable
    Next I
    
End Property
'指定文本框得到焦点
Public Sub SetFocusText(Index As Integer)
    TxtShow(Index - 1).SetFocus
End Sub
Public Function TextCount() As Integer

    '文本框总数
    If TxtShow0Visible Then
        TextCount = TxtShow.Count
    Else
        TextCount = TxtShow.Count - 1
    End If
    
End Function
Public Function Tuck()

    '缩拢
    Dim I As Long
    For I = 0 To TxtShow.UBound
        TxtShow(I).Height = Panel.TextHeight("A")
    Next I

    '其它控件对齐与标题控件根据标题文字宽度对齐
    OtherControlTitleWidth
    
    '自动控件滚动条
    AutoVScroll

    blnSpreadTuck = True
End Function
Public Function Spread()
    
    '展开
    Dim I As Long
    For I = 0 To TxtShow.UBound
        SetTextHeight I
    Next I
    
    '其它控件对齐与标题控件根据标题文字宽度对齐
    OtherControlTitleWidth
    
    '自动控件滚动条
    AutoVScroll
    
    blnSpreadTuck = False
    
End Function

'设置指定文本框背景颜色
Public Function SetBackColor(Index As Integer, ByVal New_BackColor As OLE_COLOR)
    TxtShow(Index - 1).BackColor = New_BackColor
    If Index = 1 And Combo1.Visible Then
        Combo1.BackColor = New_BackColor
    End If
    
End Function
'combo1.additem
Public Sub AddItem(ByVal Item As String)
    Combo1.AddItem Item
    Combo1.ListIndex = 0
End Sub
'combo1.Clear
Public Sub ClearCombo()
    Combo1.Clear
End Sub
'是否显示combo
Public Property Get ComboIsVisible() As Boolean
    ComboIsVisible = blnComboIsVisible
End Property
Public Property Let ComboIsVisible(IsVisible As Boolean)
    blnComboIsVisible = IsVisible
End Property
'combo1.ListIndex
Public Property Get ListIndex() As Integer
    ListIndex = Combo1.ListIndex
End Property

Public Property Let ListIndex(ByVal New_ListIndex As Integer)
    Combo1.ListIndex = New_ListIndex
End Property
