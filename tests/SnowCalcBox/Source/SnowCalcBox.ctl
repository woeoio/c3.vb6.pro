VERSION 5.00
Begin VB.UserControl SnowCalcBox 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3255
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   EditAtDesignTime=   -1  'True
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   PropertyPages   =   "SnowCalcBox.ctx":0000
   ScaleHeight     =   3255
   ScaleWidth      =   4800
   ToolboxBitmap   =   "SnowCalcBox.ctx":0023
   Begin VB.TextBox Txt 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   2520
      TabIndex        =   0
      Top             =   0
      Width           =   2175
   End
   Begin pSnowCalcBox.SnowCalcButton cmdDrop 
      Height          =   315
      Left            =   1680
      Top             =   240
      Width           =   330
      _ExtentX        =   582
      _ExtentY        =   556
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   62
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":0335
      Top             =   2160
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   61
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":1AC3
      Top             =   2160
      Visible         =   0   'False
      Width           =   1395
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   60
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":30E5
      Top             =   2160
      Visible         =   0   'False
      Width           =   1410
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   59
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":4873
      Top             =   1920
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   56
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":5F59
      Top             =   1680
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   53
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":763F
      Top             =   1440
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   50
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":8D25
      Top             =   1200
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   58
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":A40B
      Top             =   1920
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   55
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":BAF1
      Top             =   1680
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   52
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":D1D7
      Top             =   1440
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   49
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":E8BD
      Top             =   1200
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   57
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":FFA3
      Top             =   1920
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   54
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":11689
      Top             =   1680
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   51
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":12D6F
      Top             =   1440
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   48
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":14455
      Top             =   1200
      Visible         =   0   'False
      Width           =   1380
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   47
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":15B3B
      Top             =   960
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   46
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":15FDD
      Top             =   960
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   300
      Index           =   45
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":1647F
      Top             =   960
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   44
      Left            =   2760
      Picture         =   "SnowCalcBox.ctx":16921
      Top             =   720
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   43
      Left            =   2520
      Picture         =   "SnowCalcBox.ctx":16C63
      Top             =   720
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   240
      Index           =   42
      Left            =   2280
      Picture         =   "SnowCalcBox.ctx":16FA5
      Top             =   720
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   40
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":172E7
      Top             =   2880
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   41
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":177F9
      Top             =   2880
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   330
      Index           =   39
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":17D0B
      Top             =   2880
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   36
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":1821D
      Top             =   2520
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   38
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":186F7
      Top             =   2520
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   37
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":18BD1
      Top             =   2520
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   33
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":190AB
      Top             =   2160
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   35
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":19585
      Top             =   2160
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   34
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":19A5F
      Top             =   2160
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   31
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":19F39
      Top             =   1800
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   32
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":1A4BB
      Top             =   1800
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   315
      Index           =   30
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":1AA3D
      Top             =   1800
      Visible         =   0   'False
      Width           =   315
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   29
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":1AFBF
      Top             =   1440
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   27
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":1B6C1
      Top             =   1440
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   28
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":1BDC3
      Top             =   1440
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   25
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":1C4C5
      Top             =   1080
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   24
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":1CBC7
      Top             =   1080
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   26
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":1D2C9
      Top             =   1080
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   23
      Left            =   1800
      Picture         =   "SnowCalcBox.ctx":1D9CB
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   22
      Left            =   1440
      Picture         =   "SnowCalcBox.ctx":1E179
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   21
      Left            =   1080
      Picture         =   "SnowCalcBox.ctx":1E927
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   18
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":1F0D5
      Top             =   2880
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   19
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":1F81F
      Top             =   2880
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   20
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":1FF21
      Top             =   2880
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   15
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":2066B
      Top             =   2520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   16
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":20DB5
      Top             =   2520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   17
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":214B7
      Top             =   2520
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   14
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":21C01
      Top             =   2160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   13
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":2234B
      Top             =   2160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   12
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":22A4D
      Top             =   2160
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   9
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":23197
      Top             =   1800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   10
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":238E1
      Top             =   1800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   11
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":23FE3
      Top             =   1800
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   8
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":2472D
      Top             =   1440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   7
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":24E77
      Top             =   1440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   6
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":25579
      Top             =   1440
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   3
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":25CC3
      Top             =   1080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   4
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":2640D
      Top             =   1080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   5
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":26B0F
      Top             =   1080
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   2
      Left            =   720
      Picture         =   "SnowCalcBox.ctx":27259
      Top             =   720
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   360
      Index           =   1
      Left            =   360
      Picture         =   "SnowCalcBox.ctx":279A3
      Top             =   720
      Visible         =   0   'False
      Width           =   345
   End
   Begin VB.Image imgButton 
      Height          =   375
      Index           =   0
      Left            =   0
      Picture         =   "SnowCalcBox.ctx":280A5
      Top             =   720
      Visible         =   0   'False
      Width           =   345
   End
End
Attribute VB_Name = "SnowCalcBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Type POINTAPI
    X As Long
    Y As Long
End Type
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private WithEvents wCalc As frmCalculator
Attribute wCalc.VB_VarHelpID = -1

Event Change()
Event Click()
Event DblClick()
Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Event MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Event MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
Event KeyDown(KeyCode As Integer, Shift As Integer)
Event KeyPress(KeyAscii As Integer)
Event KeyUp(KeyCode As Integer, Shift As Integer)
'缺省属性值:
Const m_def_CalcWindowCanMove = True
Const m_def_Style = enumSnowCalcBoxStyle.scbBlue
'属性变量:
Dim m_CalcWindowCanMove As Boolean
Dim m_Style As enumSnowCalcBoxStyle



'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=Txt,Txt,-1,BackColor
Public Property Get BackColor() As OLE_COLOR
Attribute BackColor.VB_Description = "返回/设置控件的背景颜色。"
    BackColor = Txt.BackColor
End Property

Public Property Let BackColor(ByVal New_BackColor As OLE_COLOR)
    Txt.BackColor() = New_BackColor
    PropertyChanged "BackColor"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=Txt,Txt,-1,ForeColor
Public Property Get ForeColor() As OLE_COLOR
Attribute ForeColor.VB_Description = "返回/设置控件的文本颜色。"
    ForeColor = Txt.ForeColor
End Property

Public Property Let ForeColor(ByVal New_ForeColor As OLE_COLOR)
    Txt.ForeColor() = New_ForeColor
    PropertyChanged "ForeColor"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,Enabled
Public Property Get Enabled() As Boolean
Attribute Enabled.VB_Description = "返回/设置控件是否可以接受用户响应。"
    Enabled = UserControl.Enabled
End Property

Public Property Let Enabled(ByVal New_Enabled As Boolean)
    UserControl.Enabled() = New_Enabled
    PropertyChanged "Enabled"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=Txt,Txt,-1,Font
Public Property Get Font() As Font
Attribute Font.VB_Description = "返回/设置控件的字体设置。"
Attribute Font.VB_UserMemId = -512
    Set Font = Txt.Font
End Property

Public Property Set Font(ByVal New_Font As Font)
    Set Txt.Font = New_Font
    Set UserControl.Font = New_Font
    Set cmdDrop.Font = New_Font
    PropertyChanged "Font"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,BorderStyle
Public Property Get BorderStyle() As EnBorderStyleConstants
Attribute BorderStyle.VB_Description = "返回/设置控件的边框样式。"
    BorderStyle = UserControl.BorderStyle
End Property

Public Property Let BorderStyle(ByVal New_BorderStyle As EnBorderStyleConstants)
    UserControl.BorderStyle() = New_BorderStyle
    PropertyChanged "BorderStyle"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=Txt,Txt,-1,Text
Public Property Get Value() As String
Attribute Value.VB_Description = "返回/设置控件的文本内容(数字)。"
    Value = Txt.Text
End Property

Public Property Let Value(ByVal New_Value As String)
    Txt.Text() = New_Value
    PropertyChanged "Value"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=Txt,Txt,-1,Alignment
Public Property Get Alignment() As EnAlignmentConstants
Attribute Alignment.VB_Description = "返回/设置控件的文本对齐方式。"
    Alignment = Txt.Alignment
End Property

Public Property Let Alignment(ByVal New_Alignment As EnAlignmentConstants)
    Txt.Alignment() = New_Alignment
    PropertyChanged "Alignment"
End Property

'WARNING! DO NOT REMOVE OR MODIFY THE FOLLOWING COMMENTED LINES!
'MappingInfo=UserControl,UserControl,-1,Appearance
Public Property Get Appearance() As EnAppearanceConstants
Attribute Appearance.VB_Description = "返回/设置控件的是否含有 3D 样式。"
    Appearance = UserControl.Appearance
End Property

Public Property Let Appearance(ByVal New_Appearance As EnAppearanceConstants)
    UserControl.Appearance() = New_Appearance
    PropertyChanged "Appearance"
End Property

Private Sub cmdDrop_Click()
    ShowCalculator
End Sub

Private Sub cmdDrop_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Txt.SetFocus
End Sub

Private Sub Txt_Change()
    RaiseEvent Change
End Sub

Private Sub Txt_Click()
    RaiseEvent Click
End Sub

Private Sub Txt_DblClick()
    RaiseEvent DblClick
End Sub

Private Sub Txt_KeyDown(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
    If (Shift = 4 And (KeyCode = 40 Or KeyCode = 38)) Or _
            (Shift = 0 And KeyCode = 115) Then
        ShowCalculator
    End If
End Sub

Private Sub Txt_KeyPress(KeyAscii As Integer)
    RaiseEvent KeyPress(KeyAscii)
    Dim strChar As String
    strChar = Chr(KeyAscii)

    If (Not IsNumeric(strChar)) Then
        If (strChar = "-") And (Txt.SelStart = 0) And (InStr(1, Txt.Text, "-") = 0) Then
            Exit Sub
        ElseIf (strChar = ".") And (InStr(1, Txt.Text, ".") = 0) Then
            Exit Sub
        ElseIf (strChar = ",") Then
            Exit Sub
        ElseIf (KeyAscii = vbKeyBack) Then
            Exit Sub
        End If
        KeyAscii = 0
    End If
End Sub


Private Sub Txt_KeyUp(KeyCode As Integer, Shift As Integer)
    RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Private Sub Txt_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

Private Sub Txt_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseMove(Button, Shift, X, Y)
End Sub

Private Sub Txt_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RaiseEvent MouseUp(Button, Shift, X, Y)
End Sub

'Load property values from storage
Private Sub UserControl_ReadProperties(PropBag As PropertyBag)

    Txt.BackColor = PropBag.ReadProperty("BackColor", &H80000005)
    Txt.ForeColor = PropBag.ReadProperty("ForeColor", &H80000008)
    UserControl.Enabled = PropBag.ReadProperty("Enabled", True)
    'Set Txt.Font = PropBag.ReadProperty("Font", Ambient.Font)
    Set Me.Font = PropBag.ReadProperty("Font", Ambient.Font)
    UserControl.BorderStyle = PropBag.ReadProperty("BorderStyle", 0)
    Txt.Text = PropBag.ReadProperty("Value", "")
    Txt.Alignment = PropBag.ReadProperty("Alignment", 0)
    UserControl.Appearance = PropBag.ReadProperty("Appearance", 1)
    'm_Style = PropBag.ReadProperty("Style", m_def_Style)
    Me.Style = PropBag.ReadProperty("Style", m_def_Style)
    cmdDrop.Caption = PropBag.ReadProperty("ButtonCaption", "＝")
    cmdDrop.ToolTipText = PropBag.ReadProperty("ButtonToolTip", "")
    m_CalcWindowCanMove = PropBag.ReadProperty("CalcWindowCanMove", m_def_CalcWindowCanMove)
End Sub

Private Sub UserControl_Resize()
    Dim sinWidth As Single
    sinWidth = TextWidth(Me.ButtonCaption)
    sinWidth = sinWidth + Screen.TwipsPerPixelX * 5
    If sinWidth < 225 Then sinWidth = 225
    Txt.Move 0, 0, ScaleWidth - sinWidth, ScaleHeight
    cmdDrop.Move ScaleWidth - sinWidth, 0, sinWidth, ScaleHeight
End Sub

Private Sub UserControl_Terminate()
    Set wCalc = Nothing
End Sub

'Write property values to storage
Private Sub UserControl_WriteProperties(PropBag As PropertyBag)

    Call PropBag.WriteProperty("BackColor", Txt.BackColor, &H80000005)
    Call PropBag.WriteProperty("ForeColor", Txt.ForeColor, &H80000008)
    Call PropBag.WriteProperty("Enabled", UserControl.Enabled, True)
    Call PropBag.WriteProperty("Font", Txt.Font, Ambient.Font)
    Call PropBag.WriteProperty("BorderStyle", UserControl.BorderStyle, 0)
    Call PropBag.WriteProperty("Value", Txt.Text, "")
    Call PropBag.WriteProperty("Alignment", Txt.Alignment, 0)
    Call PropBag.WriteProperty("Appearance", UserControl.Appearance, 1)
    Call PropBag.WriteProperty("Style", m_Style, m_def_Style)
    Call PropBag.WriteProperty("ButtonCaption", cmdDrop.Caption, "＝")
    Call PropBag.WriteProperty("ButtonToolTip", cmdDrop.ToolTipText, "")
    Call PropBag.WriteProperty("CalcWindowCanMove", m_CalcWindowCanMove, m_def_CalcWindowCanMove)
End Sub


Public Sub ShowCalculator()
    On Error GoTo h
    Dim tR As RECT, lTwPixX As Long, lTwPixY As Long
    GetWindowRect hwnd, tR
    lTwPixX = Screen.TwipsPerPixelX
    lTwPixY = Screen.TwipsPerPixelY
    Set wCalc = New frmCalculator
    With wCalc
        .Style = Me.Style
        .CanMove = m_CalcWindowCanMove
        Set .Font = Me.Font
        .Top = (tR.Bottom * lTwPixY)
        .Left = (tR.Right * lTwPixX) - .Width
        If (.Top + .Height) > Screen.Height Then .Top = (tR.Top * lTwPixY) - .Height
        If Val(Txt.Text) <> 0 Then .pLoadForm Val(Txt.Text)
        .Show , Me
    End With
    Exit Sub
h:
    If wCalc Is Nothing Then Else Unload wCalc
    If Err.Number = 6 Then MsgBox "数字太大！超过最大范围！", vbCritical, "错误"
End Sub

Private Sub wCalc_pCancel()
    Unload wCalc
End Sub

Private Sub wCalc_pOk()
    On Error GoTo h
    Txt.Text = Val(wCalc.lbL.Caption)
    Unload wCalc
h:
    Select Case Err.Number
        Case 6
            MsgBox "数字太大！超过最大范围！", vbCritical, "错误"
    End Select
End Sub
'注意！不要删除或修改下列被注释的行！
'MemberInfo=14,0,0,0
Public Property Get Style() As enumSnowCalcBoxStyle
Attribute Style.VB_Description = "返回/设置控件的按钮样式。"
    Style = m_Style
End Property

Public Property Let Style(ByVal New_Style As enumSnowCalcBoxStyle)
    m_Style = New_Style
    PropertyChanged "Style"
    
    If m_Style = scbClassic Then
        Set UserControl.cmdDrop.Picture = Nothing
        Set UserControl.cmdDrop.PictureDown = Nothing
        Set UserControl.cmdDrop.PictureMouseOn = Nothing
        UserControl.cmdDrop.ForeColor = vbWindowText
    ElseIf m_Style = scbBlue Then
        Set UserControl.cmdDrop.Picture = imgButton(0)
        Set UserControl.cmdDrop.PictureDown = imgButton(1)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(2)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbRed Then
        Set UserControl.cmdDrop.Picture = imgButton(3)
        Set UserControl.cmdDrop.PictureDown = imgButton(4)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(5)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbGreen Then
        Set UserControl.cmdDrop.Picture = imgButton(6)
        Set UserControl.cmdDrop.PictureDown = imgButton(7)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(8)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbYellow Then
        Set UserControl.cmdDrop.Picture = imgButton(9)
        Set UserControl.cmdDrop.PictureDown = imgButton(10)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(11)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbOrange Then
        Set UserControl.cmdDrop.Picture = imgButton(12)
        Set UserControl.cmdDrop.PictureDown = imgButton(13)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(14)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbWhite Then
        Set UserControl.cmdDrop.Picture = imgButton(15)
        Set UserControl.cmdDrop.PictureDown = imgButton(16)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(17)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbBlack Then
        Set UserControl.cmdDrop.Picture = imgButton(18)
        Set UserControl.cmdDrop.PictureDown = imgButton(19)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(20)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbXPToolbar Then
        Set UserControl.cmdDrop.Picture = imgButton(21)
        Set UserControl.cmdDrop.PictureDown = imgButton(22)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(23)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbXPBlue Then
        Set UserControl.cmdDrop.Picture = imgButton(24)
        Set UserControl.cmdDrop.PictureDown = imgButton(25)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(26)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbXPMDICaption Then
        Set UserControl.cmdDrop.Picture = imgButton(27)
        Set UserControl.cmdDrop.PictureDown = imgButton(28)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(29)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbXPCaption Then
        Set UserControl.cmdDrop.Picture = imgButton(30)
        Set UserControl.cmdDrop.PictureDown = imgButton(31)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(32)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbXPGreen Then
        Set UserControl.cmdDrop.Picture = imgButton(33)
        Set UserControl.cmdDrop.PictureDown = imgButton(34)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(35)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbXPGray Then
        Set UserControl.cmdDrop.Picture = imgButton(36)
        Set UserControl.cmdDrop.PictureDown = imgButton(37)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(38)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbRav2006 Then
        Set UserControl.cmdDrop.Picture = imgButton(39)
        Set UserControl.cmdDrop.PictureDown = imgButton(40)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(41)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbOfficeXP Then
        Set UserControl.cmdDrop.Picture = imgButton(42)
        Set UserControl.cmdDrop.PictureDown = imgButton(43)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(44)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbAnole Then
        Set UserControl.cmdDrop.Picture = imgButton(45)
        Set UserControl.cmdDrop.PictureDown = imgButton(46)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(47)
        UserControl.cmdDrop.ForeColor = vbBlack
    ElseIf m_Style = scbVistaBlack Then
        Set UserControl.cmdDrop.Picture = imgButton(48)
        Set UserControl.cmdDrop.PictureDown = imgButton(49)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(50)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbVistaBlue Then
        Set UserControl.cmdDrop.Picture = imgButton(51)
        Set UserControl.cmdDrop.PictureDown = imgButton(52)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(53)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbVistaOrange Then
        Set UserControl.cmdDrop.Picture = imgButton(54)
        Set UserControl.cmdDrop.PictureDown = imgButton(55)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(56)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbVistaGreen Then
        Set UserControl.cmdDrop.Picture = imgButton(57)
        Set UserControl.cmdDrop.PictureDown = imgButton(58)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(59)
        UserControl.cmdDrop.ForeColor = vbWhite
    ElseIf m_Style = scbReflection Then
        Set UserControl.cmdDrop.Picture = imgButton(60)
        Set UserControl.cmdDrop.PictureDown = imgButton(61)
        Set UserControl.cmdDrop.PictureMouseOn = imgButton(62)
        UserControl.cmdDrop.ForeColor = vbBlack
    End If
End Property

'为用户控件初始化属性
Private Sub UserControl_InitProperties()
    m_Style = m_def_Style
    m_CalcWindowCanMove = m_def_CalcWindowCanMove
End Sub

'注意！不要删除或修改下列被注释的行！
'MappingInfo=cmdDrop,cmdDrop,-1,Caption
Public Property Get ButtonCaption() As String
Attribute ButtonCaption.VB_Description = "返回/设置控件的下拉按钮文本。"
    ButtonCaption = cmdDrop.Caption
End Property

Public Property Let ButtonCaption(ByVal New_ButtonCaption As String)
    cmdDrop.Caption() = New_ButtonCaption
    PropertyChanged "ButtonCaption"
    UserControl_Resize
End Property

Public Function About() As Variant
Attribute About.VB_Description = "打开关于对话框。"
Attribute About.VB_UserMemId = -552
    frmSnowCalcButtonAbout.Show 1
End Function

Public Property Get ButtonToolTip() As String
Attribute ButtonToolTip.VB_Description = "返回/设置控件的下拉按钮提示文本。"
    ButtonToolTip = cmdDrop.ToolTipText
End Property

Public Property Let ButtonToolTip(ByVal New_ButtonToolTip As String)
    cmdDrop.ToolTipText = New_ButtonToolTip
    PropertyChanged "ButtonToolTip"
End Property

'注意！不要删除或修改下列被注释的行！
'MemberInfo=0,0,0,True
Public Property Get CalcWindowCanMove() As Boolean
    CalcWindowCanMove = m_CalcWindowCanMove
End Property

Public Property Let CalcWindowCanMove(ByVal New_CalcWindowCanMove As Boolean)
    m_CalcWindowCanMove = New_CalcWindowCanMove
    PropertyChanged "CalcWindowCanMove"
End Property

