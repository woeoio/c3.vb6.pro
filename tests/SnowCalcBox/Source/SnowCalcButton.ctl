VERSION 5.00
Begin VB.UserControl SnowCalcButton 
   CanGetFocus     =   0   'False
   ClientHeight    =   1665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3720
   EditAtDesignTime=   -1  'True
   ScaleHeight     =   1665
   ScaleWidth      =   3720
   ToolboxBitmap   =   "SnowCalcButton.ctx":0000
   Begin VB.Timer tMrPush 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   3120
      Top             =   600
   End
   Begin VB.Timer TmR 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   3120
      Top             =   120
   End
End
Attribute VB_Name = "SnowCalcButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Declare Function DrawText Lib "user32" Alias "DrawTextA" (ByVal hDC As Long, ByVal lpStr As String, ByVal nCount As Long, lpRect As RECT, ByVal wFormat As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As Long, lpRect As RECT, ByVal hBrush As Long) As Long
Private Declare Function DrawIconEx Lib "user32" (ByVal hDC As Long, ByVal xLeft As Long, ByVal yTop As Long, ByVal hIcon As Long, ByVal cxWidth As Long, ByVal cyWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As Long, ByVal diFlags As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function LineTo Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function MoveToEx Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, lpPoint As POINTAPI) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function GradientFill Lib "msimg32" (ByVal hDC As Long, pVertex As TRIVERTEX, ByVal dwNumVertex As Long, pMesh As GRADIENT_RECT, ByVal dwNumMesh As Long, ByVal dwMode As Long) As Long
Private Declare Function OleTranslateColor Lib "oleaut32.dll" (ByVal lOleColor As Long, ByVal lHPalette As Long, lColorRef As Long) As Long
Private Type TRIVERTEX
    X As Long
    Y As Long
    Red As Integer
    Green As Integer
    Blue As Integer
    Alpha As Integer
End Type
Private Enum GradientFillRectType
    GRADIENT_FILL_RECT_H = 0
    GRADIENT_FILL_RECT_V = 1
End Enum
Private Type GRADIENT_RECT
    UpperLeft As Long
    LowerRight As Long
End Type



Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
Private TheCursorPos As POINTAPI

Private lStatus As Long, lStatMouseDown As Long, lStatClickEvent As Integer
Private lPushStat As Long
Private Const lConstPushStat = 1
'Property Variables:
Dim m_Caption As String
Dim m_PictureMouseOn As Picture
Dim m_PictureDown As Picture
Dim m_Picture As Picture
'Default Property Values:
Const m_def_Caption = "="

Event Click()
Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Event MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Event MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Private blnClickAfterPush As Boolean

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MemberInfo=11,0,0,0
Public Property Get PictureMouseOn() As Picture
Attribute PictureMouseOn.VB_Description = "返回/设置控件的悬停时态图片。"
    Set PictureMouseOn = m_PictureMouseOn
End Property

Public Property Set PictureMouseOn(ByVal New_PictureMouseOn As Picture)
    Set m_PictureMouseOn = New_PictureMouseOn
    PropertyChanged "PictureMouseOn"
    UserControl_Paint
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MemberInfo=11,0,0,0
Public Property Get PictureDown() As Picture
Attribute PictureDown.VB_Description = "返回/设置控件的按下时态图片。"
    Set PictureDown = m_PictureDown
End Property

Public Property Set PictureDown(ByVal New_PictureDown As Picture)
    Set m_PictureDown = New_PictureDown
    PropertyChanged "PictureDown"
    UserControl_Paint
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MemberInfo=11,0,0,0
Public Property Get Picture() As Picture
Attribute Picture.VB_Description = "返回/设置控件的普通时态图片。"
    Set Picture = m_Picture
End Property

Public Property Set Picture(ByVal New_Picture As Picture)
    Set m_Picture = New_Picture
    PropertyChanged "Picture"
    UserControl_Paint
End Property

Private Sub TmR_Timer()
    Dim CursorStatus As Long
    Dim CurrenthWnd As Long

    CursorStatus = GetCursorPos&(TheCursorPos)
    CurrenthWnd = WindowFromPoint(TheCursorPos.X, TheCursorPos.Y)

    If lStatus = 0 Then
        TmR.Enabled = False
        Exit Sub
    ElseIf lStatus = 1 Then
        If CurrenthWnd <> hwnd Then
            TmR.Enabled = False
            lStatus = 0
            UserControl_Paint
        End If
    ElseIf lStatus = 2 Then
        If CurrenthWnd <> hwnd Then
            If lStatMouseDown <> 1 Then
                lStatMouseDown = 1
                UserControl_Paint
            End If
        Else
            If lStatMouseDown <> 2 Then
                lStatMouseDown = 2
                UserControl_Paint
            End If
        End If
    End If

End Sub

Private Sub tMrPush_Timer()
    If lPushStat = lConstPushStat Then
        tMrPush.Enabled = False
        If blnClickAfterPush = True Then RaiseEvent Click
        lPushStat = 0
        blnClickAfterPush = False
        pDraw
    Else
        lPushStat = lPushStat + 1
    End If
End Sub

Private Sub UserControl_Click()
    '    RaiseEvent Click
End Sub

'Initialize Properties for User Control
Private Sub UserControl_InitProperties()
    Set m_PictureMouseOn = Nothing ' LoadPicture("")
    Set m_PictureDown = Nothing 'LoadPicture("")
    Set m_Picture = Nothing 'LoadPicture("")
    m_Caption = m_def_Caption
    Set UserControl.Font = Ambient.Font
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
    If Button = vbLeftButton Then
        If lStatus <> 2 Then
            lStatus = 2
            UserControl_Paint
        End If
    End If
    lStatClickEvent = Button
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
    If TmR.Enabled = False Then TmR.Enabled = True
    'If Button = vbLeftButton Then
    '    If lStatus <> 2 Then
    '        lStatus = 2
    '        UserControl_Paint
    '    End If
    'Else
    If lStatus <> 1 And lStatus <> 2 And Button <> vbRightButton Then
        lStatus = 1
        UserControl_Paint
    End If
    'End If
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If lStatus = 2 Then
        lStatus = 0
        UserControl_Paint
    End If
    If lStatMouseDown <> 0 Then
        lStatMouseDown = 0
        UserControl_Paint
    End If

    Dim CursorStatus As Long
    Dim CurrenthWnd As Long
    CursorStatus = GetCursorPos&(TheCursorPos)
    CurrenthWnd = WindowFromPoint(TheCursorPos.X, TheCursorPos.Y)
    If CurrenthWnd = hwnd Then
        If Button = vbLeftButton Then RaiseEvent Click
        RaiseEvent MouseUp(Button, Shift, X, Y)
    End If
End Sub

Private Sub UserControl_Paint()
    If lStatMouseDown = 1 Then ' MouseDown and MouseOut
        pDrawMouseOn
    ElseIf lStatMouseDown = 2 Then ' Mousedown and MouseOn
        pDrawMouseDown
    Else
        If lStatus = 0 Then ' MouseOut
            pDraw
        ElseIf lStatus = 1 Then ' MouseOn
            pDrawMouseOn
            'ElseIf lStatus = 2 Then ' MouseDown
            '    pDrawMouseDown
        End If
    End If
End Sub

Private Sub pDraw()
    On Error Resume Next
    Dim tR As RECT, lOldForeColor As Long, PaTmp As POINTAPI   ', dPercX As Double, dPercY As Double
    If Not m_Picture Is Nothing Then
        Dim p As StdPicture, tx As Single, ty As Single, pw As Single, ph As Single
        tx = Screen.TwipsPerPixelX
        ty = Screen.TwipsPerPixelY
        Set p = m_Picture
        pw = ScaleX(p.Width, vbHimetric, ScaleMode)
        ph = ScaleY(p.Height, vbHimetric, ScaleMode)
        
        '特殊描绘法，将按钮分为9块进行拉伸。这样画出来的按钮不会看出是被拉伸的。
        UserControl.PaintPicture p, 0, 0, 6 * tx, 6 * ty, 0, 0, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, 0, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, 0, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 0, 6 * tx, 6 * ty, pw - 6 * tx, 0, 6 * tx, 6 * ty
        
        UserControl.PaintPicture p, 0, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * tx, 0, 6 * ty, 6 * tx, ph - 12 * ty
        UserControl.PaintPicture p, 6 * tx, 6 * ty, UserControl.ScaleWidth - 12 * tx, UserControl.ScaleHeight - 12 * ty, 6 * tx, 6 * ty, pw - 12 * tx, ph - 12 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * ty, pw - 6 * tx, 6 * ty, 6 * tx, ph - 12 * ty
        
        UserControl.PaintPicture p, 0, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, 0, ph - 6 * ty, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, UserControl.ScaleHeight - 6 * tx, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, ph - 6 * ty, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, pw - 6 * tx, ph - 6 * ty, 6 * tx, 6 * ty
        'UserControl.PaintPicture m_Picture, 0, 0, ScaleWidth, ScaleHeight
    Else
        lOldForeColor = UserControl.ForeColor
        UserControl.Cls
        UserControl.ForeColor = BlendColor(lOldForeColor, vbWhite, 0)
        MoveToEx hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1, PaTmp
        LineTo hDC, 0, 0
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, 0
        UserControl.ForeColor = BlendColor(lOldForeColor, 0)
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        LineTo hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        UserControl.ForeColor = lOldForeColor
    End If
    tR.Right = ScaleX(ScaleWidth, ScaleMode, vbPixels)
    tR.Bottom = ScaleY(ScaleHeight, ScaleMode, vbPixels)
    DrawText hDC, m_Caption, LenB(StrConv(m_Caption, vbFromUnicode)), tR, 53
End Sub

Private Sub pDrawMouseOn()
    On Error Resume Next
    Dim tR As RECT, lOldForeColor As Long, PaTmp As POINTAPI ', dPercX As Double, dPercY As Double
    If Not m_PictureMouseOn Is Nothing Then
        Dim p As StdPicture, tx As Single, ty As Single, pw As Single, ph As Single
        tx = Screen.TwipsPerPixelX
        ty = Screen.TwipsPerPixelY
        Set p = m_PictureMouseOn
        pw = ScaleX(p.Width, vbHimetric, ScaleMode)
        ph = ScaleY(p.Height, vbHimetric, ScaleMode)
        
        '特殊描绘法，将按钮分为9块进行拉伸。这样画出来的按钮不会看出是被拉伸的。
        UserControl.PaintPicture p, 0, 0, 6 * tx, 6 * ty, 0, 0, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, 0, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, 0, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 0, 6 * tx, 6 * ty, pw - 6 * tx, 0, 6 * tx, 6 * ty
        
        UserControl.PaintPicture p, 0, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * tx, 0, 6 * ty, 6 * tx, ph - 12 * ty
        UserControl.PaintPicture p, 6 * tx, 6 * ty, UserControl.ScaleWidth - 12 * tx, UserControl.ScaleHeight - 12 * ty, 6 * tx, 6 * ty, pw - 12 * tx, ph - 12 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * ty, pw - 6 * tx, 6 * ty, 6 * tx, ph - 12 * ty
        
        UserControl.PaintPicture p, 0, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, 0, ph - 6 * ty, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, UserControl.ScaleHeight - 6 * tx, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, ph - 6 * ty, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, pw - 6 * tx, ph - 6 * ty, 6 * tx, 6 * ty
        'UserControl.PaintPicture m_PictureMouseOn, 0, 0, ScaleWidth, ScaleHeight
    Else
        lOldForeColor = UserControl.ForeColor
        UserControl.Cls
        UserControl.ForeColor = BlendColor(lOldForeColor, vbWhite, 0)
        MoveToEx hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1, PaTmp
        LineTo hDC, 0, 0
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, 0
        UserControl.ForeColor = BlendColor(lOldForeColor, 0)
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        LineTo hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        UserControl.ForeColor = lOldForeColor
    End If
    tR.Right = ScaleX(ScaleWidth, ScaleMode, vbPixels)
    tR.Bottom = ScaleY(ScaleHeight, ScaleMode, vbPixels)
    DrawText hDC, m_Caption, LenB(StrConv(m_Caption, vbFromUnicode)), tR, 53
End Sub
Private Sub pDrawMouseDown()
    On Error Resume Next
    Dim tR As RECT, lOldForeColor As Long, PaTmp As POINTAPI  ', dPercX As Double, dPercY As Double
    If Not m_PictureDown Is Nothing Then
        Dim p As StdPicture, tx As Single, ty As Single, pw As Single, ph As Single
        tx = Screen.TwipsPerPixelX
        ty = Screen.TwipsPerPixelY
        Set p = m_PictureDown
        pw = ScaleX(p.Width, vbHimetric, ScaleMode)
        ph = ScaleY(p.Height, vbHimetric, ScaleMode)
        
        '特殊描绘法，将按钮分为9块进行拉伸。这样画出来的按钮不会看出是被拉伸的。
        UserControl.PaintPicture p, 0, 0, 6 * tx, 6 * ty, 0, 0, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, 0, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, 0, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 0, 6 * tx, 6 * ty, pw - 6 * tx, 0, 6 * tx, 6 * ty
        
        UserControl.PaintPicture p, 0, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * tx, 0, 6 * ty, 6 * tx, ph - 12 * ty
        UserControl.PaintPicture p, 6 * tx, 6 * ty, UserControl.ScaleWidth - 12 * tx, UserControl.ScaleHeight - 12 * ty, 6 * tx, 6 * ty, pw - 12 * tx, ph - 12 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, 6 * ty, 6 * tx, UserControl.ScaleHeight - 12 * ty, pw - 6 * tx, 6 * ty, 6 * tx, ph - 12 * ty
        
        UserControl.PaintPicture p, 0, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, 0, ph - 6 * ty, 6 * tx, 6 * ty
        UserControl.PaintPicture p, 6 * tx, UserControl.ScaleHeight - 6 * tx, UserControl.ScaleWidth - 12 * tx, 6 * ty, 6 * tx, ph - 6 * ty, pw - 12 * tx, 6 * ty
        UserControl.PaintPicture p, UserControl.ScaleWidth - 6 * tx, UserControl.ScaleHeight - 6 * tx, 6 * tx, 6 * ty, pw - 6 * tx, ph - 6 * ty, 6 * tx, 6 * ty

        'UserControl.PaintPicture m_PictureDown, 0, 0, ScaleWidth, ScaleHeight
    Else
        lOldForeColor = UserControl.ForeColor
        UserControl.Cls
        MoveToEx hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1, PaTmp
        UserControl.ForeColor = BlendColor(lOldForeColor, 0)
        LineTo hDC, 0, 0
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, 0
        UserControl.ForeColor = BlendColor(lOldForeColor, vbWhite, 0)
        LineTo hDC, ScaleX(ScaleWidth, ScaleMode, vbPixels) - 1, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        LineTo hDC, 0, ScaleY(ScaleHeight, ScaleMode, vbPixels) - 1
        UserControl.ForeColor = lOldForeColor
    End If
    tR.Right = ScaleX(ScaleWidth, ScaleMode, vbPixels)
    tR.Bottom = ScaleY(ScaleHeight, ScaleMode, vbPixels)
    DrawText hDC, m_Caption, LenB(StrConv(m_Caption, vbFromUnicode)), tR, 53
End Sub

'Load property values from storage
Private Sub UserControl_ReadProperties(PropBag As PropertyBag)

    Set m_PictureMouseOn = PropBag.ReadProperty("PictureMouseOn", Nothing)
    Set m_PictureDown = PropBag.ReadProperty("PictureDown", Nothing)
    Set m_Picture = PropBag.ReadProperty("Picture", Nothing)
    m_Caption = PropBag.ReadProperty("Caption", m_def_Caption)
    Set UserControl.Font = PropBag.ReadProperty("Font", Ambient.Font)
    UserControl.ForeColor = PropBag.ReadProperty("ForeColor", &H80000012)
    UserControl.BackColor = PropBag.ReadProperty("BackColor", &H8000000F)
End Sub

'Write property values to storage
Private Sub UserControl_WriteProperties(PropBag As PropertyBag)

    Call PropBag.WriteProperty("PictureMouseOn", m_PictureMouseOn, Nothing)
    Call PropBag.WriteProperty("PictureDown", m_PictureDown, Nothing)
    Call PropBag.WriteProperty("Picture", m_Picture, Nothing)
    Call PropBag.WriteProperty("Caption", m_Caption, m_def_Caption)
    Call PropBag.WriteProperty("Font", UserControl.Font, Ambient.Font)
    Call PropBag.WriteProperty("ForeColor", UserControl.ForeColor, &H80000012)
    Call PropBag.WriteProperty("BackColor", UserControl.BackColor, &H8000000F)
End Sub

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MemberInfo=13,0,0,
Public Property Get Caption() As String
Attribute Caption.VB_Description = "返回/设置控件的标题。"
    Caption = m_Caption
End Property

Public Property Let Caption(ByVal New_Caption As String)
    m_Caption = New_Caption
    PropertyChanged "Caption"
    UserControl_Paint
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,Font
Public Property Get Font() As Font
Attribute Font.VB_Description = "返回/设置控件的字体样式。"
Attribute Font.VB_UserMemId = -512
    Set Font = UserControl.Font
End Property

Public Property Set Font(ByVal New_Font As Font)
    Set UserControl.Font = New_Font
    PropertyChanged "Font"
    UserControl_Paint
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,ForeColor
Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "返回/设置控件的文本颜色。"
    ForeColor = UserControl.ForeColor
End Property

Public Property Let ForeColor(ByVal New_ForeColor As OLE_COLOR)
    UserControl.ForeColor() = New_ForeColor
    PropertyChanged "ForeColor"
    UserControl_Paint
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,BackColor
Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "返回/设置控件的背景颜色。"
    BackColor = UserControl.BackColor
End Property

Public Property Let BackColor(ByVal New_BackColor As OLE_COLOR)
    UserControl.BackColor() = New_BackColor
    PropertyChanged "BackColor"
    UserControl_Paint
End Property

Public Sub Push(Optional CheckAfterPush As Boolean = False)
Attribute Push.VB_Description = "模拟用户按下按钮。"
    blnClickAfterPush = CheckAfterPush
    lPushStat = 0 'lConstPushStat
    pDrawMouseDown
    If blnClickAfterPush = False Then RaiseEvent Click
    tMrPush.Enabled = True
    'UserControl_Paint
    'pDraw
    'UserControl_Paint
End Sub
Private Property Get BlendColor( _
            ByVal oColorFrom As OLE_COLOR, _
            ByVal oColorTo As OLE_COLOR, _
            Optional ByVal Alpha As Long = 128 _
            ) As Long
    Dim lCFrom As Long
    Dim lCTo As Long
    lCFrom = TranslateColor(oColorFrom)
    lCTo = TranslateColor(oColorTo)
    Dim lSrcR As Long
    Dim lSrcG As Long
    Dim lSrcB As Long
    Dim lDstR As Long
    Dim lDstG As Long
    Dim lDstB As Long
    lSrcR = lCFrom And &HFF
    lSrcG = (lCFrom And &HFF00&) \ &H100&
    lSrcB = (lCFrom And &HFF0000) \ &H10000
    lDstR = lCTo And &HFF
    lDstG = (lCTo And &HFF00&) \ &H100&
    lDstB = (lCTo And &HFF0000) \ &H10000


    BlendColor = RGB( _
            ((lSrcR * Alpha) / 255) + ((lDstR * (255 - Alpha)) / 255), _
            ((lSrcG * Alpha) / 255) + ((lDstG * (255 - Alpha)) / 255), _
            ((lSrcB * Alpha) / 255) + ((lDstB * (255 - Alpha)) / 255) _
            )

End Property

Private Function TranslateColor(ByVal oClr As OLE_COLOR, _
            Optional hPal As Long = 0) As Long
    ' Convert Automation color to Windows color
    If OleTranslateColor(oClr, hPal, TranslateColor) Then
        TranslateColor = -1
    End If
End Function


